package com.itgaircon.kakaobridge;

import android.app.Notification;
import android.app.Person;
import android.content.ComponentName;
import android.content.pm.ShortcutInfo;
import android.graphics.Bitmap;
import android.graphics.drawable.Icon;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.os.Parcelable;
import android.service.notification.NotificationListenerService;
import android.service.notification.StatusBarNotification;
import android.util.Base64;

import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.File;

/**
 * 카톡 알림을 읽어 줄(Outbox)에 넣고 서버로 보낸다. 1분마다 줄을 다시 보내 보고, 5분마다 살아 있음 신호.
 * 알림에 여러 글이 묶여 오면(android.messages) 한 줄씩 꺼내고, 이미 본 글은 건너뛴다.
 */
public class KakaoListener extends NotificationListenerService {
    static final String KAKAO = "com.kakao.talk";
    private static final long TICK_MS = 60_000;
    private static final long POLL_MS = 5_000;    // 슬랙 → 카톡 보낼 작업 묻기
    private static final int HB_EVERY_TICKS = 5;
    private static final int MAX_SIDE = 1600;

    private final Handler handler = new Handler(Looper.getMainLooper());
    private int ticks = 0;
    private boolean running = false;

    private final Runnable poll = new Runnable() {
        @Override
        public void run() {
            OutSender.poll(KakaoListener.this);
            String g = KakaoClicker.guardIdleRoom();   // 카톡 방이 열린 채 남으면 알림이 안 와 글이 빠진다
            if (g != null) Sender.status(KakaoListener.this, g);
            // 방 읽기를 기다리는 글이 있으면 자주 깨운다 — 대기 시간이 지난 글은 원래 글 없이라도 나가게
            if (RoomReader.holdPending()) Sender.kick(KakaoListener.this);
            handler.postDelayed(this, POLL_MS);
        }
    };

    private final Runnable tick = new Runnable() {
        @Override
        public void run() {
            Sender.kick(KakaoListener.this);
            if (++ticks % HB_EVERY_TICKS == 0) Sender.heartbeatAsync(KakaoListener.this, true);
            handler.postDelayed(this, TICK_MS);
        }
    };

    @Override
    public void onListenerConnected() {
        RoomReader.onStart(this);
        if (!running) {
            running = true;
            handler.postDelayed(tick, TICK_MS);
            handler.postDelayed(poll, POLL_MS);
        }
        Sender.heartbeatAsync(this, true);
        Sender.kick(this);
    }

    @Override
    public void onListenerDisconnected() {
        running = false;
        handler.removeCallbacks(tick);
        handler.removeCallbacks(poll);
        requestRebind(new ComponentName(this, KakaoListener.class));
    }

    @Override
    public void onNotificationPosted(StatusBarNotification sbn) {
        if (!KAKAO.equals(sbn.getPackageName())) return;
        Notification n = sbn.getNotification();
        if ((n.flags & Notification.FLAG_GROUP_SUMMARY) != 0) return;
        try {
            handle(sbn, n);
        } catch (Exception e) {
            Sender.status(this, "알림 읽기 실패: " + e.getClass().getSimpleName() + " " + e.getMessage());
        }
    }

    private void handle(StatusBarNotification sbn, Notification n) throws Exception {
        Bundle ex = n.extras;
        String title = str(ex.getCharSequence(Notification.EXTRA_TITLE));
        String text = str(ex.getCharSequence(Notification.EXTRA_TEXT));
        String sub = str(ex.getCharSequence(Notification.EXTRA_SUB_TEXT));
        String conv = str(ex.getCharSequence(Notification.EXTRA_CONVERSATION_TITLE));
        String summary = str(ex.getCharSequence(Notification.EXTRA_SUMMARY_TEXT));
        String hidden = str(ex.getCharSequence("android.hiddenConversationTitle"));
        boolean group = ex.getBoolean(Notification.EXTRA_IS_GROUP_CONVERSATION,
                !sub.isEmpty() || !conv.isEmpty() || !summary.isEmpty() || !hidden.isEmpty());
        // 요즘 카톡은 알림에 방 이름을 싣지 않고 '대화 바로가기'(shortcut) 이름으로만 둔다 — 알림 읽기 앱은 그걸 볼 수 있다
        String label = shortcutLabel(sbn);
        // 카톡 버전·안드로이드 버전마다 방 이름이 들어가는 칸이 다르다 — 있는 칸부터 차례로
        String room = firstNonEmpty(conv, label, hidden, summary, sub);
        if (room.isEmpty()) room = title;   // 1:1 대화는 상대 이름이 곧 방 이름

        JSONObject hint = new JSONObject();
        hint.put("title", title);
        hint.put("sub", sub);
        hint.put("conv", conv);
        hint.put("summary", summary);
        hint.put("hidden", hidden);
        hint.put("shortcut", n.getShortcutId() == null ? "" : n.getShortcutId());
        hint.put("label", label);
        hint.put("keys", textExtras(ex));
        // (0.7 알림 속 조사는 끝 — 12-04 결과: 사진 1장만 uri, 묶음·파일·답장 원래 글은 없음. 거래처 글을 서버에 쌓지 않게 껐다)

        Bitmap picture = null;
        Object pic = ex.get(Notification.EXTRA_PICTURE);
        if (pic instanceof Bitmap) picture = (Bitmap) pic;
        else if (pic instanceof Icon) picture = null;   // 아이콘 형태는 1단계에서 다루지 않음(글자만)

        Parcelable[] msgs = ex.getParcelableArray(Notification.EXTRA_MESSAGES);
        boolean queued = false;
        if (msgs != null && msgs.length > 0) {
            for (int i = 0; i < msgs.length; i++) {
                if (!(msgs[i] instanceof Bundle)) continue;
                Bundle m = (Bundle) msgs[i];
                String mt = str(m.getCharSequence("text"));
                long time = m.getLong("time", sbn.getPostTime());
                String sender = senderOf(m, title);
                boolean last = i == msgs.length - 1;
                // 카톡은 사진 알림의 메시지 묶음에 원본 주소(uri, type=image/…)를 싣는다 — 이 앱이 열 수 있음(12-04 0.7 조사)
                Object u = m.get("uri");
                String ut = str(m.getCharSequence("type"));
                android.net.Uri uri = (u instanceof android.net.Uri && ut.startsWith("image")) ? (android.net.Uri) u : null;
                queued |= enqueue(room, sender, mt, time, group, last ? picture : null, uri, hint, n.contentIntent != null);
            }
        } else {
            queued = enqueue(room, title, text, n.when > 0 ? n.when : sbn.getPostTime(), group, picture, null, hint,
                    n.contentIntent != null);
        }
        if (queued) {
            if (RoomReader.willRead(group)) RoomReader.request(room, n.contentIntent, text);
            Sender.kick(this);
        }
    }

    private boolean enqueue(String room, String sender, String text, long time, boolean group,
                            Bitmap picture, android.net.Uri uri, JSONObject hint, boolean canOpen) throws Exception {
        String key = room + "\u001f" + sender + "\u001f" + time + "\u001f" + text.hashCode() + "\u001f"
                + (picture != null || uri != null);
        if (Outbox.seen(this, key)) return false;
        // 봇이 방을 열어 둔 사이에 와서 화면에서 먼저 복구해 넣은 글 — 뒤늦은 알림으로 두 번 넣지 않게
        if (group && RoomReader.recentlyRecovered(this, room, sender, text)) {
            Outbox.markSeen(this, key);
            return false;
        }
        JSONObject item = new JSONObject();
        item.put("room", room);
        item.put("sender", sender);
        item.put("text", text);
        item.put("sent_at", time);
        item.put("is_group", group);
        item.put("hint", hint);
        item.put("ikey", key);
        // 단체방 글은 봇 폰이 방을 읽어 답장 원래 글을 붙일 때까지(최대 45초) 잠시 대기
        if (RoomReader.willRead(group) && canOpen) item.put("hold", true);
        String[] fromUri = uri == null ? null : imageFromUri(uri);   // {base64, mime} 또는 null
        String[] img = fromUri != null ? fromUri
                : picture != null ? new String[]{jpegBase64(picture), "image/jpeg"} : null;
        // 사진 한 장: 알림 그림은 작은 미리보기라 글자가 안 읽힌다(12-04 견적서) → 방에서 원본을 꺼내고,
        // 알림 그림은 따로 두었다가 꺼내기에 실패할 때만 쓴다
        boolean original = img != null && item.optBoolean("hold") && RoomReader.isOnePhoto(text);
        if (original && saveFallback(item, key, time, img)) {
            item.put("want_original", true);
        } else if (img != null) {
            item.put("image_b64", img[0]);
            item.put("image_mime", img[1]);
        } else if (uri != null) {
            hint.put("image_read_fail", true);   // 열지 못함 — 서버는 '준비 중' 안내로 글만 올림
        }
        Outbox.add(this, item);
        Outbox.markSeen(this, key);   // 줄에 넣은 뒤에만 '본 글'로 — 넣다 실패하면 다음 알림 때 다시
        return true;
    }

    private static String senderOf(Bundle m, String fallback) {
        Object p = m.get("sender_person");
        if (p instanceof Person) {
            CharSequence name = ((Person) p).getName();
            if (name != null && name.length() > 0) return name.toString();
        }
        CharSequence s = m.getCharSequence("sender");
        return s != null && s.length() > 0 ? s.toString() : fallback;
    }

    /** 알림 그림을 따로 파일로(줄 파일을 작게 두어야 방 읽기 대상 고르기에서 빠지지 않는다). */
    private boolean saveFallback(JSONObject item, String key, long time, String[] img) {
        try {
            File d = new File(getFilesDir(), "fallback");
            if (!d.isDirectory() && !d.mkdirs()) return false;
            File f = new File(d, time + "_" + Integer.toHexString(key.hashCode()) + ".b64");
            try (java.io.FileOutputStream out = new java.io.FileOutputStream(f)) {
                out.write(img[0].getBytes(java.nio.charset.StandardCharsets.US_ASCII));
            }
            item.put("fallback_img", f.getAbsolutePath());
            item.put("fallback_mime", img[1]);
            return true;
        } catch (Exception e) {
            return false;
        }
    }

    private static final int RAW_KEEP_BYTES = 3 * 1024 * 1024;   // 이보다 작으면 원본 그대로(서버 한도 4MB)

    /** 카톡 사진 주소를 읽어 {base64, mime}. 작으면 원본 그대로, 크면 1600px JPEG 로 줄임. 못 읽으면 null. */
    private String[] imageFromUri(android.net.Uri uri) {
        byte[] data;
        try (java.io.InputStream in = getContentResolver().openInputStream(uri)) {
            if (in == null) return null;
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            byte[] buf = new byte[65536];
            int r;
            while ((r = in.read(buf)) > 0) {
                out.write(buf, 0, r);
                if (out.size() > 40_000_000) return null;   // 사진이 이렇게 클 리 없음 — 이상한 파일
            }
            data = out.toByteArray();
        } catch (Exception e) {
            Sender.status(this, "카톡 사진 읽기 실패: " + e.getClass().getSimpleName());
            return null;
        }
        if (data.length == 0) return null;
        String mime = sniff(data);
        if (mime != null && data.length <= RAW_KEEP_BYTES)
            return new String[]{Base64.encodeToString(data, Base64.NO_WRAP), mime};
        Bitmap b = android.graphics.BitmapFactory.decodeByteArray(data, 0, data.length);
        if (b == null) return null;
        return new String[]{jpegBase64(b), "image/jpeg"};
    }

    private static String sniff(byte[] d) {
        if (d.length > 3 && (d[0] & 0xff) == 0xFF && (d[1] & 0xff) == 0xD8) return "image/jpeg";
        if (d.length > 8 && (d[0] & 0xff) == 0x89 && d[1] == 'P' && d[2] == 'N' && d[3] == 'G') return "image/png";
        if (d.length > 6 && d[0] == 'G' && d[1] == 'I' && d[2] == 'F') return "image/gif";
        if (d.length > 12 && d[0] == 'R' && d[1] == 'I' && d[2] == 'F' && d[3] == 'F'
                && d[8] == 'W' && d[9] == 'E' && d[10] == 'B' && d[11] == 'P') return "image/webp";
        return null;
    }

    private static String jpegBase64(Bitmap b) {
        int w = b.getWidth(), h = b.getHeight();
        int max = Math.max(w, h);
        Bitmap use = b;
        if (max > MAX_SIDE) {
            float k = MAX_SIDE / (float) max;
            use = Bitmap.createScaledBitmap(b, Math.round(w * k), Math.round(h * k), true);
        }
        ByteArrayOutputStream out = new ByteArrayOutputStream();
        use.compress(Bitmap.CompressFormat.JPEG, 85, out);
        return Base64.encodeToString(out.toByteArray(), Base64.NO_WRAP);
    }

    /** 이 알림에 붙은 대화 바로가기의 이름(긴 이름 먼저). 못 읽으면 빈 글자. */
    private String shortcutLabel(StatusBarNotification sbn) {
        try {
            if (android.os.Build.VERSION.SDK_INT < 30) return "";
            RankingMap rm = getCurrentRanking();
            Ranking rk = new Ranking();
            if (rm == null || !rm.getRanking(sbn.getKey(), rk)) return "";
            ShortcutInfo si = rk.getConversationShortcutInfo();
            if (si == null) return "";
            CharSequence l = si.getLongLabel();
            if (l == null || l.length() == 0) l = si.getShortLabel();
            return l == null ? "" : l.toString();
        } catch (Exception e) {
            return "";
        }
    }

    private static String firstNonEmpty(String... xs) {
        for (String x : xs) if (x != null && !x.isEmpty()) return x;
        return "";
    }

    /** 알림에 실린 글자 칸 목록(방 이름 칸을 못 찾을 때 서버 보관함에서 보려고) — 칸마다 60자까지. */
    private static JSONObject textExtras(Bundle ex) {
        JSONObject o = new JSONObject();
        for (String k : ex.keySet()) {
            try {
                Object v = ex.get(k);
                if (v instanceof CharSequence) {
                    String s = v.toString();
                    o.put(k, s.length() > 60 ? s.substring(0, 60) : s);
                } else if (v instanceof Boolean) {
                    o.put(k, v);
                }
            } catch (Exception ignored) {
            }
        }
        return o;
    }


    /** 알림 칸 전부(값의 종류) + 메시지 묶음 칸 + uri 를 실제로 열어 본 결과. 조사용, 60자씩만. */
    private JSONObject probe(Bundle ex) {
        JSONObject o = new JSONObject();
        try {
            JSONObject all = new JSONObject();
            for (String k : ex.keySet()) {
                Object v = ex.get(k);
                all.put(k, describe(v));
            }
            o.put("extras", all);
            org.json.JSONArray ms = new org.json.JSONArray();
            Parcelable[] msgs = ex.getParcelableArray(Notification.EXTRA_MESSAGES);
            if (msgs != null) {
                for (Parcelable p : msgs) {
                    if (!(p instanceof Bundle)) continue;
                    Bundle m = (Bundle) p;
                    JSONObject mo = new JSONObject();
                    for (String k : m.keySet()) mo.put(k, describe(m.get(k)));
                    Object u = m.get("uri");
                    if (u instanceof android.net.Uri) mo.put("open", tryOpen((android.net.Uri) u));
                    ms.put(mo);
                }
            }
            o.put("messages", ms);
        } catch (Exception e) {
            try {
                o.put("error", e.getClass().getSimpleName() + " " + e.getMessage());
            } catch (Exception ignored) {
            }
        }
        return o;
    }

    private static String describe(Object v) {
        if (v == null) return "null";
        String cls = v.getClass().getSimpleName();
        String s;
        if (v instanceof Bitmap) s = ((Bitmap) v).getWidth() + "x" + ((Bitmap) v).getHeight();
        else if (v instanceof Object[]) s = "len " + ((Object[]) v).length;
        else s = String.valueOf(v);
        if (s.length() > 60) s = s.substring(0, 60);
        return cls + ":" + s;
    }

    /** uri 를 열어 몇 바이트 읽히는지(최대 20MB까지 세기만). 실패하면 오류 종류. */
    private String tryOpen(android.net.Uri u) {
        try (java.io.InputStream in = getContentResolver().openInputStream(u)) {
            if (in == null) return "null stream";
            byte[] buf = new byte[65536];
            long n = 0;
            int r;
            while ((r = in.read(buf)) > 0 && n < 20_000_000) n += r;
            return "ok " + n + " bytes, type=" + getContentResolver().getType(u);
        } catch (Exception e) {
            return "fail " + e.getClass().getSimpleName() + " " + e.getMessage();
        }
    }

    private static String str(CharSequence cs) {
        return cs == null ? "" : cs.toString();
    }
}
