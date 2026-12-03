package com.itgaircon.kakaobridge;

import android.content.ComponentName;
import android.content.Context;
import android.content.Intent;
import android.content.IntentFilter;
import android.content.SharedPreferences;
import android.net.ConnectivityManager;
import android.net.NetworkCapabilities;
import android.os.BatteryManager;
import android.provider.Settings;
import android.util.Log;

import org.json.JSONObject;

import java.io.File;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.text.SimpleDateFormat;
import java.util.Date;
import java.util.Locale;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

/**
 * 줄에 쌓인 글을 서버로 하나씩 보낸다(한 줄로만 — 순서 지키고 겹치지 않게).
 * 응답 약속: 200 이면 지움, 413 이면 사진을 빼고 다시, 그 밖은 남겨 두고 나중에 다시.
 */
final class Sender {
    private static final String TAG = "KakaoBridge";
    private static final ExecutorService EXEC = Executors.newSingleThreadExecutor();

    private Sender() {}

    static void kick(Context c) {
        Context app = c.getApplicationContext();
        EXEC.execute(() -> drain(app));
    }

    /** 조사 화면 기록 — 보내기 작업 줄을 막지 않게 이쪽 줄에서. */
    static void probeAsync(Context c, JSONObject body) {
        Context app = c.getApplicationContext();
        EXEC.execute(() -> {
            try {
                post(app, "/kakao/probe/screen", body);
            } catch (Exception ignored) {
            }
        });
    }

    static void heartbeatAsync(Context c, boolean fromListener) {
        Context app = c.getApplicationContext();
        EXEC.execute(() -> heartbeat(app, fromListener));
    }

    private static void drain(Context c) {
        for (File f : Outbox.list(c)) {
            JSONObject item;
            try {
                item = Outbox.read(f);
            } catch (Exception e) {
                // 파일이 깨졌으면 다시 읽어도 같다 — 따로 옮겨 두고(지우지 않음) 다음 글로
                File bad = new File(f.getPath() + ".bad");
                f.renameTo(bad);
                status(c, "깨진 줄 파일 옮김: " + f.getName());
                continue;
            }
            // 방 읽기(답장 원래 글)를 기다리는 글 — 아직이면 여기서 멈춘다(뒤 글이 앞지르지 않게 순서 유지)
            if (item.optBoolean("hold")) {
                long created;
                try {
                    created = Long.parseLong(f.getName().split("_")[0]);
                } catch (Exception e) {
                    created = 0;
                }
                String how = RoomReader.releaseState(c, item.optString("room"), created);
                if (how == null) return;
                JSONObject q = RoomReader.enrichment(c, item.optString("ikey"));
                try {
                    if (q != null) item.put("reply_to", q);
                    item.put("reply_lookup", how);   // ok / failed / timeout — 서버가 연달아 실패하면 경고
                } catch (Exception ignored) {
                }
            }
            int code;
            try {
                item.put("token", BuildConfig.TOKEN);
                code = post(c, "/kakao/inbound", item);
            } catch (Exception e) {
                status(c, "보내기 실패(연결): " + e.getClass().getSimpleName());
                return;                       // 연결이 안 되면 뒤 글도 안 된다 — 다음 번에
            }
            if (code == 200) {
                RoomReader.rememberSent(c, item.optString("room"), item.optString("sender"), item.optString("text"));
                f.delete();
                status(c, "보냄 " + code);
            } else if (code == 413 && item.has("image_b64")) {
                item.remove("image_b64");
                item.remove("token");
                try {
                    item.put("text", item.optString("text") + "\n(사진이 너무 커서 빼고 보냄)");
                    Outbox.write(f, item);
                } catch (Exception e) {
                    status(c, "사진 빼고 다시 쓰기 실패");
                    return;
                }
                status(c, "사진이 커서 빼고 다시 보냄");
                drain(c);
                return;
            } else {
                status(c, "서버 응답 " + code + " — 나중에 다시");
                return;
            }
        }
    }

    private static void heartbeat(Context c, boolean fromListener) {
        try {
            JSONObject hb = new JSONObject();
            hb.put("token", BuildConfig.TOKEN);
            Intent b = c.registerReceiver(null, new IntentFilter(Intent.ACTION_BATTERY_CHANGED));
            if (b != null) {
                int level = b.getIntExtra(BatteryManager.EXTRA_LEVEL, -1);
                int scale = b.getIntExtra(BatteryManager.EXTRA_SCALE, 100);
                int plugged = b.getIntExtra(BatteryManager.EXTRA_PLUGGED, 0);
                if (level >= 0) hb.put("battery", level * 100 / Math.max(scale, 1));
                hb.put("charging", plugged != 0 ? "true" : "false");
            }
            hb.put("network", network(c));
            hb.put("listener", fromListener || listenerEnabled(c) ? "true" : "false");
            hb.put("clicker", KakaoClicker.enabled() ? "true" : "false");
            hb.put("queue", Outbox.count(c));
            long oldest = Outbox.oldestMs(c);
            if (oldest > 0) hb.put("oldest_queued", oldest);
            hb.put("app_version", BuildConfig.VERSION_NAME);
            int code = post(c, "/kakao/heartbeat", hb);
            prefs(c).edit().putString("last_hb", now() + " 신호 " + code).apply();
        } catch (Exception e) {
            prefs(c).edit().putString("last_hb", now() + " 신호 실패: " + e.getClass().getSimpleName()).apply();
        }
    }

    static String network(Context c) {
        ConnectivityManager cm = (ConnectivityManager) c.getSystemService(Context.CONNECTIVITY_SERVICE);
        NetworkCapabilities nc = cm == null ? null : cm.getNetworkCapabilities(cm.getActiveNetwork());
        if (nc == null) return "none";
        if (nc.hasTransport(NetworkCapabilities.TRANSPORT_WIFI)) return "wifi";
        if (nc.hasTransport(NetworkCapabilities.TRANSPORT_CELLULAR)) return "cellular";
        return "other";
    }

    static boolean listenerEnabled(Context c) {
        String flat = Settings.Secure.getString(c.getContentResolver(), "enabled_notification_listeners");
        return flat != null && flat.contains(new ComponentName(c, KakaoListener.class).flattenToString());
    }

    private static int post(Context c, String path, JSONObject body) throws Exception {
        HttpURLConnection con = (HttpURLConnection) new URL(BuildConfig.SERVER_URL + path).openConnection();
        try {
            con.setRequestMethod("POST");
            con.setConnectTimeout(15000);
            con.setReadTimeout(60000);
            con.setDoOutput(true);
            con.setRequestProperty("Content-Type", "application/json; charset=utf-8");
            byte[] data = body.toString().getBytes(StandardCharsets.UTF_8);
            con.setFixedLengthStreamingMode(data.length);
            try (OutputStream out = con.getOutputStream()) {
                out.write(data);
            }
            int code = con.getResponseCode();
            InputStream in = code >= 400 ? con.getErrorStream() : con.getInputStream();
            if (in != null) in.close();
            return code;
        } finally {
            con.disconnect();
        }
    }

    static SharedPreferences prefs(Context c) {
        return c.getSharedPreferences("status", Context.MODE_PRIVATE);
    }

    static void status(Context c, String s) {
        Log.i(TAG, s);
        prefs(c).edit().putString("last_send", now() + " " + s).apply();
    }

    static String now() {
        return new SimpleDateFormat("MM-dd HH:mm:ss", Locale.KOREA).format(new Date());
    }
}
