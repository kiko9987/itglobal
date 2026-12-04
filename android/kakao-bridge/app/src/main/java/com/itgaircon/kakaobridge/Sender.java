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
import java.util.ArrayList;
import java.util.Date;
import java.util.List;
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
                String how = RoomReader.releaseState(c, item.optString("room"), created,
                        RoomReader.isMedia(item.optString("text")));
                if (how == null) return;
                JSONObject q = RoomReader.enrichment(c, item.optString("ikey"));
                try {
                    if (q != null) item.put("reply_to", q);
                    item.put("reply_lookup", how);   // ok / failed / timeout — 서버가 연달아 실패하면 경고
                } catch (Exception ignored) {
                }
            }
            // 방을 열어 [공유]로 꺼낸 사진 묶음·파일 — 나눠 보내고, 다 가면 받은 파일을 지운다
            JSONObject media = RoomReader.enrichmentMedia(c, item.optString("ikey"));
            if (media != null) {
                // 같은 사람이 1분 안에 연달아 보낸 파일은 슬랙 한 글로 묶는다(12-04 부장님)
                List<File> mf = new ArrayList<>();
                List<JSONObject> mi = new ArrayList<>();
                JSONObject send = mergeFiles(c, f, item, media, mf, mi);
                if (!sendWithFiles(c, f, item, send)) return;
                // 줄 글을 먼저 지운다 — 그 사이 앱이 죽어도 두 번 올라가지 않게.
                // 묶인 글부터 지우고 맨 앞 글은 나중에: 중간에 죽으면 맨 앞 글만 남는데, 그 글은 조각을 다 보낸 기록이 있어 다시 올라가지 않는다.
                for (int k = 0; k < mf.size(); k++) {
                    JSONObject o = mi.get(k);
                    RoomReader.rememberSent(c, o.optString("room"), o.optString("sender"), o.optString("text"));
                    mf.get(k).delete();
                }
                RoomReader.rememberSent(c, item.optString("room"), item.optString("sender"), item.optString("text"));
                f.delete();
                dropFallback(item);
                for (JSONObject o : mi) dropFallback(o);
                RoomReader.dropMedia(c, item.optString("ikey"));
                for (JSONObject o : mi) RoomReader.dropMedia(c, o.optString("ikey"));
                status(c, "보냄(사진·파일" + (mf.isEmpty() ? "" : " " + (mf.size() + 1) + "건 묶음") + ")");
                if (!mf.isEmpty()) {   // 묶어 보낸 뒤 줄이 바뀌었으니 처음부터 다시 훑는다
                    kick(c);
                    return;
                }
                continue;
            }
            // 사진 한 장 원본을 못 꺼냈으면 알림의 작은 그림이라도 올린다(서버가 '흐린 사진' 안내를 붙임)
            if (item.has("fallback_img") && !item.has("image_b64")) {
                String fb = readFallback(item);
                try {
                    if (fb != null) {
                        item.put("image_b64", fb);
                        item.put("image_mime", item.optString("fallback_mime", "image/jpeg"));
                        item.put("low_res", true);
                    }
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
                dropFallback(item);
                status(c, "보냄 " + code);
            } else if (code == 413 && item.has("image_b64")) {
                item.remove("image_b64");
                item.remove("low_res");
                dropFallback(item);
                item.remove("fallback_img");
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

    static final long PART_MAX = 5L * 1024 * 1024;   // 한 번에 보내는 합계(서버 본문 8MB 안쪽, base64 1.33배)
    static final int PART_FILES = 10;                // 슬랙 한 글에 붙는 파일 수
    static final long SHRINK_OVER = 2L * 1024 * 1024; // 이보다 큰 사진은 긴 변 2560px 로 줄여 보낸다
    private static final int SHRINK_SIDE = 2560;

    /**
     * 큰 사진을 긴 변 2560px·JPEG 85 로 줄인 새 파일(같은 폴더). 사진 방향(EXIF)은 돌려서 맞춘다.
     * 못 줄이거나 오히려 커지면 null — 그때는 원본 그대로 보낸다.
     */
    private static File shrinkPhoto(File src) {
        File out = new File(src.getParentFile(), "small_" + src.getName().replaceAll("\\.[A-Za-z0-9]{1,5}$", "") + ".jpg");
        // 다시 보낼 때도 같은 파일을 쓰게(조각 나누기가 시도마다 달라지지 않게)
        if (out.length() > 0 && out.length() < src.length()) return out;
        try {
            android.graphics.BitmapFactory.Options o = new android.graphics.BitmapFactory.Options();
            o.inJustDecodeBounds = true;
            android.graphics.BitmapFactory.decodeFile(src.getPath(), o);
            if (o.outWidth <= 0 || o.outHeight <= 0) return null;
            int sample = 1;
            while (Math.max(o.outWidth, o.outHeight) / (sample * 2) >= SHRINK_SIDE) sample *= 2;
            o = new android.graphics.BitmapFactory.Options();
            o.inSampleSize = sample;
            android.graphics.Bitmap bm = android.graphics.BitmapFactory.decodeFile(src.getPath(), o);
            if (bm == null) return null;
            float scale = (float) SHRINK_SIDE / Math.max(bm.getWidth(), bm.getHeight());
            int deg = 0;
            try {
                int ori = new android.media.ExifInterface(src.getPath()).getAttributeInt(
                        android.media.ExifInterface.TAG_ORIENTATION, android.media.ExifInterface.ORIENTATION_NORMAL);
                deg = ori == android.media.ExifInterface.ORIENTATION_ROTATE_90 ? 90
                        : ori == android.media.ExifInterface.ORIENTATION_ROTATE_180 ? 180
                        : ori == android.media.ExifInterface.ORIENTATION_ROTATE_270 ? 270 : 0;
            } catch (Exception ignored) {
            }
            if (scale < 1f || deg != 0) {
                android.graphics.Matrix m = new android.graphics.Matrix();
                if (scale < 1f) m.postScale(scale, scale);
                if (deg != 0) m.postRotate(deg);
                android.graphics.Bitmap b2 = android.graphics.Bitmap.createBitmap(bm, 0, 0, bm.getWidth(), bm.getHeight(), m, true);
                if (b2 != bm) bm.recycle();
                bm = b2;
            }
            File tmp = new File(out.getPath() + ".tmp");   // 다 쓴 뒤에만 이름을 바꿔 반쯤 쓴 파일을 다시 쓰지 않게
            boolean ok;
            try (java.io.FileOutputStream fo = new java.io.FileOutputStream(tmp)) {
                ok = bm.compress(android.graphics.Bitmap.CompressFormat.JPEG, 85, fo);
            } finally {
                bm.recycle();
            }
            if (!ok || tmp.length() <= 0 || tmp.length() >= src.length() || !tmp.renameTo(out)) {
                tmp.delete();
                return null;
            }
            return out;
        } catch (Throwable e) {   // OutOfMemoryError 포함 — 원본 그대로
            return null;
        }
    }

    static final long MERGE_GAP_MS = 60_000;

    private static String readFallback(JSONObject it) {
        try {
            File fb = new File(it.optString("fallback_img"));
            if (!fb.isFile()) return null;
            return new String(java.nio.file.Files.readAllBytes(fb.toPath()), java.nio.charset.StandardCharsets.US_ASCII);
        } catch (Exception e) {
            return null;
        }
    }

    private static void dropFallback(JSONObject it) {
        String p = it.optString("fallback_img");
        if (!p.isEmpty()) new File(p).delete();
    }

    private static boolean isFileItem(JSONObject it) {
        return RoomReader.isMedia(it.optString("text")) && it.optString("text").trim().startsWith("파일:");
    }

    private static boolean hasFiles(JSONObject media) {
        org.json.JSONArray a = media == null ? null : media.optJSONArray("files");
        return a != null && a.length() > 0;
    }

    /**
     * 이 파일 글 뒤로, 같은 방·같은 사람이 앞 글과 1분 안에 이어 보낸 파일 글(꺼내기 끝남)을 모아
     * 파일 목록을 합친 기록을 돌려준다. 묶은 글의 줄 파일·내용은 mf·mi 에 담는다(다 보낸 뒤 지우게).
     * 처음 묶을 때 고른 글(ikey)을 이 글에 적어 두고 다시 보낼 때 그대로 쓴다 — 나눠 보내던 중 끊겨도 조각이 어긋나지 않게.
     * 같은 방의 다른 글(글·사진 묶음·실패한 파일)이 끼면 거기서 멈춘다(순서를 지키게).
     */
    private static JSONObject mergeFiles(Context c, File f, JSONObject item, JSONObject media,
                                         List<File> mf, List<JSONObject> mi) {
        if (!isFileItem(item) || !hasFiles(media)) return media;
        String room = item.optString("room"), sender = item.optString("sender");
        org.json.JSONArray fixed = item.optJSONArray("merge_keys");
        List<String> keys = new ArrayList<>();
        File[] all = Outbox.list(c);
        boolean after = false;
        long prevAt = item.optLong("sent_at");
        for (File g : all) {
            if (!after) {
                after = g.getName().equals(f.getName());
                continue;
            }
            JSONObject it;
            try {
                it = Outbox.read(g);
            } catch (Exception e) {
                break;
            }
            if (!room.equals(it.optString("room"))) continue;   // 다른 방 글은 순서와 상관없음
            String ik = it.optString("ikey");
            if (fixed != null) {   // 다시 보낼 때 — 처음 고른 글만
                boolean pick = false;
                for (int i = 0; i < fixed.length(); i++) if (ik.equals(fixed.optString(i))) pick = true;
                if (!pick) continue;
            } else {
                long at = it.optLong("sent_at");
                if (!sender.equals(it.optString("sender")) || !isFileItem(it) || at - prevAt > MERGE_GAP_MS
                        || at < prevAt - 5_000 || !hasFiles(RoomReader.enrichmentMedia(c, ik))) break;
                prevAt = at;
            }
            JSONObject m = RoomReader.enrichmentMedia(c, ik);
            if (!hasFiles(m)) continue;
            keys.add(ik);
            mf.add(g);
            mi.add(it);
            if (fixed == null && mf.size() >= PART_FILES - 1) break;   // 한 글에 10개까지
        }
        if (mf.isEmpty()) return media;
        try {
            if (fixed == null) {
                item.put("merge_keys", new org.json.JSONArray(keys));
                JSONObject keep = new JSONObject(item.toString());
                keep.remove("token");
                Outbox.write(f, keep);
            }
            JSONObject out = new JSONObject(media.toString());
            org.json.JSONArray files = out.getJSONArray("files");
            StringBuilder why = new StringBuilder(media.optString("why"));
            for (String k : keys) {
                JSONObject m = RoomReader.enrichmentMedia(c, k);
                org.json.JSONArray a = m.optJSONArray("files");
                for (int i = 0; a != null && i < a.length(); i++) files.put(a.get(i));
                if (!m.optString("why").isEmpty()) why.append(why.length() > 0 ? "; " : "").append(m.optString("why"));
            }
            out.put("why", why.toString());
            return out;
        } catch (Exception e) {   // 묶기 실패 — 따로 보낸다
            mf.clear();
            mi.clear();
            return media;
        }
    }

    /**
     * 꺼낸 사진·파일을 서버로. 많으면 5MB·10개씩 나눠 보내고(part '2/3'), 보낸 조각 수를 줄 파일에 적어
     * 중간에 끊겨도 앞 조각을 다시 보내지 않는다. 다 가면 true. 5MB 넘는 파일 하나는 빼고 까닭을 붙인다.
     */
    private static boolean sendWithFiles(Context c, File f, JSONObject item, JSONObject media) {
        org.json.JSONArray fl = media.optJSONArray("files");
        StringBuilder note = new StringBuilder(media.optString("why"));
        java.util.List<java.util.List<JSONObject>> parts = new java.util.ArrayList<>();
        java.util.List<JSONObject> cur = new java.util.ArrayList<>();
        long sz = 0;
        int photo = 0;
        for (int i = 0; fl != null && i < fl.length(); i++) {
            JSONObject x = fl.optJSONObject(i);
            if (x == null) continue;
            long n = x.optLong("size");
            String name = x.optString("name");
            String mime = x.optString("mime");
            if (mime.startsWith("image/") && name.startsWith("temp_")) {   // 묶음 사진은 이름이 temp_… 라 바꾼다
                try {
                    x.put("name", "사진_" + (++photo) + (mime.endsWith("png") ? ".png" : ".jpg"));
                } catch (Exception ignored) {
                }
            }
            if (mime.startsWith("image/") && n > SHRINK_OVER) {   // 원본 사진(5MB 안팎)은 줄여서 한 글에 같이 가게
                File small = shrinkPhoto(new File(x.optString("path")));
                if (small != null) {
                    try {
                        x.put("path", small.getPath());
                        x.put("mime", "image/jpeg");
                        x.put("size", small.length());
                        if (!x.optString("name").toLowerCase(Locale.ROOT).endsWith(".jpg"))
                            x.put("name", x.optString("name").replaceAll("\\.[A-Za-z0-9]{1,5}$", "") + ".jpg");
                        n = small.length();
                    } catch (Exception ignored) {
                    }
                }
            }
            if (n > PART_MAX) {
                note.append(note.length() > 0 ? "; " : "").append("파일이 커서 옮기지 못함: ").append(name)
                        .append(String.format(Locale.KOREA, "(%.1fMB)", n / 1048576.0));
                continue;
            }
            if (!cur.isEmpty() && (cur.size() >= PART_FILES || sz + n > PART_MAX)) {
                parts.add(cur);
                cur = new java.util.ArrayList<>();
                sz = 0;
            }
            cur.add(x);
            sz += n;
        }
        if (!cur.isEmpty()) parts.add(cur);
        int total = Math.max(parts.size(), 1);
        for (int p = item.optInt("parts_done", 0); p < total; p++) {
            JSONObject body;
            try {
                body = new JSONObject(item.toString());
                body.remove("parts_done");
                body.remove("merge_keys");
                if (p > 0) {
                    body.put("text", "");
                    body.remove("reply_to");
                }
                if (total > 1) body.put("part", (p + 1) + "/" + total);
                if (p == 0 && note.length() > 0) body.put("media_note", note.toString());
                if (p < parts.size()) {
                    org.json.JSONArray arr = new org.json.JSONArray();
                    StringBuilder unread = new StringBuilder();
                    for (JSONObject x : parts.get(p)) {
                        byte[] data;
                        try {
                            data = java.nio.file.Files.readAllBytes(new File(x.optString("path")).toPath());
                        } catch (Exception e) {
                            unread.append(unread.length() > 0 ? ", " : "").append(x.optString("name"));
                            continue;   // 지워졌거나 못 읽음 — 이름을 media_note 로 알린다
                        }
                        JSONObject o = new JSONObject();
                        o.put("name", x.optString("name"));
                        o.put("mime", x.optString("mime"));
                        o.put("b64", android.util.Base64.encodeToString(data, android.util.Base64.NO_WRAP));
                        arr.put(o);
                    }
                    if (arr.length() > 0) body.put("files", arr);
                    if (unread.length() > 0) {
                        String prev = body.optString("media_note");
                        body.put("media_note", (prev.isEmpty() ? "" : prev + "; ") + "봇 폰에 받은 파일을 읽지 못함: " + unread);
                    }
                }
                body.put("token", BuildConfig.TOKEN);
            } catch (Exception e) {
                status(c, "사진·파일 보내기 준비 실패: " + e.getClass().getSimpleName());
                return false;
            }
            int code;
            try {
                code = post(c, "/kakao/inbound", body);
                if (code == 413) {   // 그래도 크면 파일 없이 까닭만
                    body.remove("files");
                    body.put("media_note", "사진·파일이 너무 커서 옮기지 못함");
                    code = post(c, "/kakao/inbound", body);
                }
            } catch (Exception e) {
                status(c, "보내기 실패(연결): " + e.getClass().getSimpleName());
                return false;
            }
            if (code != 200) {
                status(c, "서버 응답 " + code + " — 나중에 다시(사진·파일 " + (p + 1) + "/" + total + ")");
                return false;
            }
            try {
                item.put("parts_done", p + 1);
                Outbox.write(f, item);
            } catch (Exception e) {
                status(c, "보낸 조각 기록 실패 — 다시 보내면 겹칠 수 있음");
            }
        }
        return true;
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
