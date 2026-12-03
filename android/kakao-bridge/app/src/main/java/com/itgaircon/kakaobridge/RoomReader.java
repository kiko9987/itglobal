package com.itgaircon.kakaobridge;

import android.app.PendingIntent;
import android.content.Context;
import android.content.SharedPreferences;

import org.json.JSONObject;

import java.io.File;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.HashSet;
import java.util.Iterator;
import java.util.List;
import java.util.Map;
import java.util.Set;

/**
 * 카톡 알림에는 '누구에게 단 답장인지·원래 글'이 없다(12-04 조사) → 단체방 글이 오면 잠깐 뒤 봇 폰이 그 방을 열어
 * 답장 말풍선의 원래 글을 읽고, 서버로 보낼 글에 붙인다(부장님 결정: 글이 올 때마다 열어도 됨 — 거래처엔 바로 읽음).
 *
 * 순서: 알림 → 글을 줄(Outbox)에 '잠시 대기(hold)'로 넣음 → 3초 모았다가 방 읽기(보내기와 같은 작업 줄) →
 * 답장이면 원래 글을 기록(enrich) → 대기 풀기 → 서버로. 방을 못 읽어도 45초 뒤엔 원래 글 없이 그대로 보낸다.
 */
final class RoomReader {
    static final String TEST_ROOM = "슬랙 연동 개발 테스트";
    static final long SETTLE_MS = 3_000;
    static final long HOLD_MS = 45_000;
    private static final int ENRICH_MAX = 200;
    private static final String REPLY_PREFIX = "답장 메시지 ";
    private static final String PROFILE_SUFFIX = " 님의 프로필 보기";

    private static final Map<String, PendingIntent> opens = new HashMap<>();
    private static final Map<String, Long> due = new HashMap<>();
    private static final Map<String, String> tapFile = new HashMap<>();
    private static final Set<String> tapBundle = new HashSet<>();
    private static volatile long lastHoldAt = 0;

    private RoomReader() {}

    /** 이 글을 방 읽기까지 잠시 붙잡아 둘지 — 단체방이고 접근성이 켜져 있을 때만. */
    static boolean willRead(boolean group) {
        return group && KakaoClicker.enabled();
    }

    static synchronized void request(String room, PendingIntent open, String text) {
        if (open == null) return;
        opens.put(room, open);
        due.put(room, System.currentTimeMillis() + SETTLE_MS);
        lastHoldAt = System.currentTimeMillis();
        if (TEST_ROOM.equals(room)) {   // 시험방만: 파일·묶음 말풍선을 눌러 본 화면 조사(저장 기능 만들기 전)
            if (text.startsWith("파일:")) tapFile.put(room, text.substring(3).trim());
            if (text.matches("^사진\\s*\\d+\\s*장.*")) tapBundle.add(room);
        }
    }

    /** 대기 중인 글이 있는 동안 5초마다 보내기를 깨운다(대기 시간이 지난 글이 나가게). */
    static boolean holdPending() {
        return System.currentTimeMillis() - lastHoldAt < HOLD_MS + 15_000;
    }

    /** 보내기 작업 줄(OutSender)에서 부른다 — 화면을 쓰는 일이 겹치지 않게. */
    static void runPending(Context c) {
        for (int i = 0; i < 3; i++) {
            String room;
            PendingIntent pi;
            String file;
            boolean bundle;
            synchronized (RoomReader.class) {
                room = null;
                long now = System.currentTimeMillis();
                for (Map.Entry<String, Long> e : due.entrySet()) {
                    if (e.getValue() <= now) {
                        room = e.getKey();
                        break;
                    }
                }
                if (room == null) return;
                due.remove(room);
                pi = opens.remove(room);
                file = tapFile.remove(room);
                bundle = tapBundle.remove(room);
            }
            readOne(c, room, pi, file, bundle);
        }
    }

    private static void readOne(Context c, String room, PendingIntent pi, String file, boolean bundle) {
        long started = System.currentTimeMillis();
        KakaoClicker.Read rd = KakaoClicker.readRoomNodes(c, pi, room, file, bundle);
        int quoted = 0;
        if (rd.ok) {
            try {
                quoted = enrichHeld(c, room, parse(rd.nodes));
            } catch (Exception e) {
                OutSender.status(c, "답장 찾기 오류: " + e.getClass().getSimpleName());
            }
            OutSender.status(c, "방 읽음: " + room + (quoted > 0 ? " (답장 " + quoted + ")" : ""));
        } else {
            OutSender.status(c, "방 읽기 실패: " + rd.error);
        }
        release(c, room, started);
        Sender.kick(c);
        if (TEST_ROOM.equals(room) || !rd.ok) {   // 시험방 화면·실패 화면은 서버에 남겨 원인을 본다
            try {
                JSONObject body = new JSONObject();
                body.put("token", BuildConfig.TOKEN);
                body.put("room", room);
                body.put("why", (rd.ok ? "읽음, 답장 " + quoted : "실패: " + rd.error));
                StringBuilder sc = new StringBuilder(rd.dump);
                for (String t : rd.tapDumps) sc.append('\n').append(t);
                body.put("screen", sc.toString());
                OutSender.postJsonPublic("/kakao/probe/screen", body);
            } catch (Exception ignored) {
            }
        }
    }

    /** 방 화면 칸 → 말풍선 목록 {보낸 사람, 글, 답장 대상 이름, 원래 글}. 위에서 아래(오래된 → 새) 순. */
    static List<String[]> parse(List<String[]> nodes) {
        List<String[]> out = new ArrayList<>();
        String cur = "", qn = null, qt = null;
        for (String[] n : nodes) {
            String id = n[1], t = n[2], d = n[3];
            switch (id) {
                case "profile":
                    if (d.endsWith(PROFILE_SUFFIX)) cur = d.substring(0, d.length() - PROFILE_SUFFIX.length());
                    break;
                case "nickname":
                    if (!t.isEmpty()) cur = t;
                    break;
                case "source_nickname":
                    qn = t.isEmpty() ? d : t;
                    break;
                case "source_message":
                    qt = t.isEmpty() ? d : t;
                    break;
                case "message": {
                    String m = t.isEmpty() ? d : t;
                    if (m.startsWith(REPLY_PREFIX)) m = m.substring(REPLY_PREFIX.length());
                    out.add(new String[]{cur, m, qn, qt});
                    qn = null;
                    qt = null;
                    break;
                }
                default:
                    break;
            }
        }
        return out;
    }

    static String norm(String s) {
        return s == null ? "" : s.replaceAll("\\s+", " ").trim();
    }

    static boolean same(String a, String b) {
        String x = norm(a), y = norm(b);
        if (x.isEmpty() || y.isEmpty()) return false;
        if (x.equals(y)) return true;
        // 긴 글은 말풍선에서 잘려 보일 수 있다 — 앞 15자 이상이 같으면 같은 글로
        return (y.length() >= 15 && x.startsWith(y)) || (x.length() >= 15 && y.startsWith(x));
    }

    /** 이 방에서 대기 중인 글마다 같은 말풍선을 찾아, 답장이면 원래 글을 기록. 찾은 답장 수. */
    private static int enrichHeld(Context c, String room, List<String[]> bubbles) throws Exception {
        boolean[] used = new boolean[bubbles.size()];
        File[] fs = Outbox.list(c);
        int found = 0;
        for (int k = fs.length - 1; k >= 0; k--) {          // 새 글부터 — 아래 말풍선부터 짝짓기
            JSONObject it;
            try {
                it = Outbox.read(fs[k]);
            } catch (Exception e) {
                continue;
            }
            if (!it.optBoolean("hold") || !room.equals(it.optString("room"))) continue;
            String sender = it.optString("sender"), text = it.optString("text");
            for (int b = bubbles.size() - 1; b >= 0; b--) {
                String[] bb = bubbles.get(b);
                if (used[b] || !sender.equals(bb[0]) || !same(text, bb[1])) continue;
                used[b] = true;
                if (bb[3] != null && !bb[3].isEmpty()) {
                    JSONObject q = new JSONObject();
                    q.put("nick", bb[2] == null ? "" : bb[2]);
                    q.put("text", bb[3]);
                    putEnrich(c, it.optString("ikey"), q);
                    found++;
                }
                break;
            }
        }
        return found;
    }

    private static SharedPreferences prefs(Context c) {
        return c.getSharedPreferences("room_reader", Context.MODE_PRIVATE);
    }

    private static synchronized void putEnrich(Context c, String ikey, JSONObject q) throws Exception {
        if (ikey == null || ikey.isEmpty()) return;
        JSONObject all = new JSONObject(prefs(c).getString("enrich", "{}"));
        all.put(ikey, q);
        while (all.length() > ENRICH_MAX) {
            Iterator<String> ks = all.keys();
            all.remove(ks.next());
        }
        prefs(c).edit().putString("enrich", all.toString()).apply();
    }

    static synchronized JSONObject enrichment(Context c, String ikey) {
        try {
            return new JSONObject(prefs(c).getString("enrich", "{}")).optJSONObject(ikey);
        } catch (Exception e) {
            return null;
        }
    }

    private static synchronized void release(Context c, String room, long startedMs) {
        try {
            JSONObject done = new JSONObject(prefs(c).getString("read_done", "{}"));
            done.put(room, startedMs);
            prefs(c).edit().putString("read_done", done.toString()).commit();
        } catch (Exception ignored) {
        }
    }

    /** 대기 중인 글을 이제 보내도 되는지 — 그 글이 온 뒤 방을 한 번 읽었거나(성공·실패 모두) 45초가 지났으면. */
    static synchronized boolean releasable(Context c, String room, long createdMs) {
        if (System.currentTimeMillis() - createdMs >= HOLD_MS) return true;
        try {
            long done = new JSONObject(prefs(c).getString("read_done", "{}")).optLong(room, 0);
            return done >= createdMs;
        } catch (Exception e) {
            return true;
        }
    }
}
