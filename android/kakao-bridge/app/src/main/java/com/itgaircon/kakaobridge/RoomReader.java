package com.itgaircon.kakaobridge;

import android.app.PendingIntent;
import android.content.Context;
import android.content.SharedPreferences;
import android.os.SystemClock;

import org.json.JSONArray;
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
 * 순서: 알림 → 글을 줄(Outbox)에 '잠시 대기(hold)'로 넣음 → 3초 뒤 방 읽기(보내기와 같은 작업 줄) →
 * 답장이면 원래 글을 기록(enrich) → 대기 풀기 → 서버로. 방을 못 읽어도 45초 뒤엔 원래 글 없이 그대로 보낸다.
 *
 * 카톡은 화면에 열려 있는 방의 새 글엔 알림을 띄우지 않는다 → 방을 연 사이에 온 글은 화면에서 읽어 '복구 글'로 넣는다.
 */
final class RoomReader {
    static final String TEST_ROOM = "카카오톡-슬랙 연동 테스트";   // 내부 직원만 있는 시험방(12-04 새로) — 화면 기록은 이 방만
    static final long SETTLE_MS = 3_000;
    static final long HOLD_MS = 45_000;
    static final long MEDIA_HOLD_MS = 180_000;            // 사진 묶음·파일은 [공유]로 꺼내느라 오래 걸린다(하나에 20~30초)
    private static final int ENRICH_MAX = 200;
    private static final int RECENT_MAX = 150;
    private static final long RECOVER_DEDUP_MS = 5 * 60_000;
    private static final int QUOTE_MAX_GAP_PX = 1200;   // 인용 칸과 답장 글 칸의 세로 거리 — 이보다 멀면 다른 말풍선
    private static final long BIG_FILE = 300_000;        // 사진이 든 줄 파일 — 답장 짝짓기에서 건너뜀
    private static final String REPLY_PREFIX = "답장 메시지 ";
    private static final String PROFILE_SUFFIX = " 님의 프로필 보기";
    private static final String SOURCE_PREFIX = "원본 메시지 ";

    private static final Map<String, PendingIntent> opens = new HashMap<>();
    private static final Map<String, Long> due = new HashMap<>();        // elapsedRealtime 기준(벽시계 바뀌어도 안전)
    private static volatile long lastHoldAt = 0;                          // elapsedRealtime

    private RoomReader() {}

    /** 이 글을 방 읽기까지 잠시 붙잡아 둘지 — 단체방이고 접근성이 켜져 있을 때만. */
    static boolean willRead(boolean group) {
        return group && KakaoClicker.enabled();
    }

    /** 방마다 마지막으로 받은 알림의 '방 열기' — 슬랙 이모지를 카톡 공감으로 남길 때 방을 연다(앱이 다시 켜지면 비어 있음). */
    private static final Map<String, PendingIntent> lastOpen = new HashMap<>();

    static synchronized PendingIntent openFor(String room) {
        return lastOpen.get(room);
    }

    static synchronized void request(String room, PendingIntent open, String text) {
        if (open == null) return;
        long now = SystemClock.elapsedRealtime();
        opens.put(room, open);
        lastOpen.put(room, open);
        // 처음 예약한 시각을 지킨다 — 글이 3초보다 촘촘히 이어져도 읽기가 끝없이 밀리지 않게
        if (!due.containsKey(room)) {
            due.put(room, now + SETTLE_MS);
            firstAt.put(room, now);
            quiet.remove(room);
        }
        // 사진 묶음·파일이 끼면 방이 10초 조용해질 때까지(첫 글부터 최대 40초) 기다렸다 한 번에 꺼낸다 —
        // 팀장님들처럼 글·묶음·묶음을 잇달아 올릴 때, 꺼내는 사이 새 묶음이 와서 앞 묶음을 놓치지 않게
        if (isMedia(text)) quiet.add(room);
        if (quiet.contains(room)) {
            long cap = firstAt.get(room) + MEDIA_SETTLE_MAX_MS;
            due.put(room, Math.min(cap, Math.max(due.get(room), now + MEDIA_QUIET_MS)));
        }
        lastHoldAt = now;
    }

    static final long MEDIA_QUIET_MS = 10_000;
    static final long MEDIA_SETTLE_MAX_MS = 40_000;   // 글 대기(45초)보다 짧게 — 같이 온 글이 '시간 지남'으로 먼저 나가지 않게
    private static final Map<String, Long> firstAt = new HashMap<>();
    private static final Set<String> quiet = new HashSet<>();

    /** 앱이 다시 떴을 때 — 줄에 대기 글이 남아 있을 수 있으니 5초 깨우기를 다시 켠다. */
    static void onStart(Context c) {
        lastHoldAt = SystemClock.elapsedRealtime();
        // 꺼낸 뒤 못 지운 사진·파일(서버로 보내기 전에 앱이 지워졌던 것 등) — 2일 지난 것은 지운다
        try {
            // 아직 보내지 못한 글이 쓰는 폴더는 남긴다(서버가 오래 멈췄다 살아나도 사진이 빠지지 않게)
            Set<String> keep = new HashSet<>();
            JSONObject all = new JSONObject(prefs(c).getString("media", "{}"));
            for (Iterator<String> it = all.keys(); it.hasNext(); ) {
                JSONArray fs = all.getJSONObject(it.next()).optJSONArray("files");
                for (int i = 0; fs != null && i < fs.length(); i++) {
                    File p = new File(fs.getJSONObject(i).optString("path")).getParentFile();
                    if (p != null) keep.add(p.getAbsolutePath());
                }
            }
            File[] ds = new File(c.getFilesDir(), "sharein").listFiles();
            long cut = System.currentTimeMillis() - 2 * 86_400_000L;
            if (ds != null) for (File d : ds) {
                if (d.lastModified() >= cut || keep.contains(d.getAbsolutePath())) continue;
                File[] fs = d.listFiles();
                if (fs != null) for (File f : fs) f.delete();
                d.delete();
            }
        } catch (Exception ignored) {
        }
    }

    /** 대기 중인 글이 있는 동안 5초마다 보내기를 깨운다(대기 시간이 지난 글이 나가게). */
    static boolean holdPending() {
        return SystemClock.elapsedRealtime() - lastHoldAt < MEDIA_HOLD_MS + 15_000;
    }

    /** 보내기 작업 줄(OutSender)에서 부른다 — 화면을 쓰는 일이 겹치지 않게. 한 번에 한 방만(보내기 작업을 오래 막지 않게). */
    static void runPending(Context c) {
        String room;
        PendingIntent pi;
        synchronized (RoomReader.class) {
            room = null;
            long now = SystemClock.elapsedRealtime();
            for (Map.Entry<String, Long> e : due.entrySet()) {
                if (e.getValue() <= now) {
                    room = e.getKey();
                    break;
                }
            }
            if (room == null) return;
            due.remove(room);
            pi = opens.remove(room);
        }
        readOne(c, room, pi);
    }

    /** 알림 글자만 온 사진 묶음·파일인지('사진 3장을 보냈습니다.', '파일: 견적서.pdf'). 사람이 친 '사진 2장 보내드려요'는 아님. */
    static boolean isMedia(String text) {
        String t = norm(text);
        return t.matches("^사진 ?\\d+ ?장을 보냈습니다\\.?$") || t.matches("^파일: ?\\S.*\\.[A-Za-z0-9]{1,8}$")
                || isOnePhoto(t);
    }

    /** 사진 한 장 알림('사진을 보냈습니다.'). 알림 그림은 392px 같은 작은 미리보기라(12-04 실측) 방에서 원본을 꺼낸다. */
    static boolean isOnePhoto(String text) {
        return norm(text).matches("^사진을 보냈습니다\\.?$");
    }

    private static int photoCount(String text) {
        java.util.regex.Matcher m = java.util.regex.Pattern.compile("(\\d+)").matcher(norm(text));
        try {
            return m.find() ? Integer.parseInt(m.group(1)) : 0;
        } catch (Exception e) {
            return 0;
        }
    }

    /**
     * 이 방에서 대기 중인 사진 묶음·파일 글. 같은 사람·같은 종류(파일은 같은 이름) 말풍선 중 아래에서 몇 번째인지를
     * 새 글부터 0, 1, 2…로 매기고, 꺼내는 순서는 오래된 글부터(줄 맨 앞 글이 먼저 끝나게).
     */
    private static List<KakaoClicker.Target> mediaTargets(Context c, String room) {
        List<JSONObject> held = new ArrayList<>();
        for (File f : Outbox.list(c)) {
            if (f.length() > BIG_FILE) continue;
            try {
                JSONObject it = Outbox.read(f);
                if (it.optBoolean("hold") && room.equals(it.optString("room")) && isMedia(it.optString("text"))
                        && !it.has("image_b64") && !it.has("parts_done")
                        && enrichmentMedia(c, it.optString("ikey")) == null) held.add(it);
            } catch (Exception ignored) {
            }
        }
        List<KakaoClicker.Target> out = new ArrayList<>();
        Map<String, Integer> nth = new HashMap<>();
        for (int i = held.size() - 1; i >= 0; i--) {     // 새 글부터 번호 매기기
            JSONObject it = held.get(i);
            String t = norm(it.optString("text"));
            String sender = it.optString("sender");
            boolean file = t.startsWith("파일:");
            boolean one = !file && isOnePhoto(t);
            String name = file ? t.substring(3).trim() : null;
            String k = sender + "\u001f" + (file ? "f\u001f" + name : one ? "p" : "b");
            int n = nth.containsKey(k) ? nth.get(k) : 0;
            nth.put(k, n + 1);
            out.add(0, new KakaoClicker.Target(it.optString("ikey"), file ? "file" : one ? "photo" : "bundle", name,
                    sender, n, file ? 0 : one ? 1 : photoCount(t)));
        }
        return out;
    }

    /** 방마다 '지금 읽는 중'(시작 시각) — 읽는 동안엔 그 방 대기 글을 내보내지 않는다(꺼낸 파일이 버려지지 않게). */
    private static final Map<String, Long> reading = new HashMap<>();
    private static final long READ_MAX_MS = 10 * 60_000;

    private static synchronized void setReading(String room, boolean on) {
        if (on) reading.put(room, System.currentTimeMillis());
        else reading.remove(room);
    }

    private static void readOne(Context c, String room, PendingIntent pi) {
        long started = System.currentTimeMillis();
        KakaoClicker.Read rd = null;
        int[] counts = {0, 0};   // {답장, 복구}
        setReading(room, true);
        List<KakaoClicker.Target> targets = mediaTargets(c, room);
        try {
            rd = KakaoClicker.readRoomNodes(c, pi, room, targets);
            if (rd.ok) {
                counts = enrichHeld(c, room, parse(rd.nodes));
                if (!rd.nodesAfter.isEmpty()) {
                    List<String[]> after = parse(rd.nodesAfter);
                    counts[1] += enrichHeld(c, room, after)[1];
                    counts[1] += recoverNew(c, room, parse(rd.nodes), after);
                }
                OutSender.status(c, "방 읽음: " + room + " (답장 " + counts[0] + ", 복구 " + counts[1]
                        + ", 꺼냄 " + rd.media.size() + "/" + targets.size() + ")");
            } else {
                OutSender.status(c, "방 읽기 실패: " + rd.error);
            }
        } catch (Throwable t) {
            OutSender.status(c, "방 읽기 오류: " + t.getClass().getSimpleName());
        } finally {
            for (KakaoClicker.Target t : targets) {   // 못 읽었어도 까닭을 남겨 서버가 '카톡 방에서 확인' 안내를 붙이게
                List<String[]> got = rd == null ? null : rd.media.get(t.ikey);
                String why = rd == null ? "방 읽기 오류" : !rd.ok ? "방을 열지 못함(" + rd.error + ")" : rd.mediaWhy.get(t.ikey);
                putMedia(c, t.ikey, got, why);
            }
            release(c, room, started, rd != null && rd.ok);
            setReading(room, false);
            Sender.kick(c);
        }
        try {
            JSONObject body = new JSONObject();
            body.put("token", BuildConfig.TOKEN);
            body.put("room", room);
            if (rd != null && rd.ok) body.put("why", "읽음, 답장 " + counts[0] + ", 복구 " + counts[1]
                    + (targets.isEmpty() ? "" : ", 꺼냄 " + rd.media.size() + "/" + targets.size()));
            else body.put("why", "실패: " + (rd == null ? "오류" : rd.error));
            // 화면 글자(대화 내용)는 시험방만 남긴다 — 거래처 대화는 서버에 쌓지 않음
            if (TEST_ROOM.equals(room) && rd != null) {
                StringBuilder sc = new StringBuilder(rd.dump);
                for (String t : rd.tapDumps) sc.append('\n').append(t);
                body.put("screen", sc.toString());
            }
            boolean mediaFail = rd != null && !rd.mediaWhy.isEmpty();
            if (mediaFail) body.put("media_fail", new JSONObject(rd.mediaWhy).toString());
            if (TEST_ROOM.equals(room) || rd == null || !rd.ok || counts[1] > 0 || mediaFail) Sender.probeAsync(c, body);
        } catch (Exception ignored) {
        }
    }

    /** 말풍선 {보낸 사람, 글, 답장 대상 이름, 원래 글}. 위에서 아래(오래된 → 새) 순. */
    static List<String[]> parse(List<String[]> nodes) {
        List<String[]> out = new ArrayList<>();
        String cur = "", qn = null, qt = null, qFull = null;
        int qTop = -1;
        for (String[] n : nodes) {
            String id = n[1], t = n[2], d = n[3];
            int top;
            try {
                top = Integer.parseInt(n[0]);
            } catch (Exception e) {
                top = 0;
            }
            switch (id) {
                case "profile":
                    if (d.endsWith(PROFILE_SUFFIX)) {
                        String who = d.substring(0, d.length() - PROFILE_SUFFIX.length());
                        if (!who.equals(cur)) {   // 다른 사람 말풍선이 시작됨 — 앞에서 읽은 인용은 버린다
                            qn = null;
                            qt = null;
                            qFull = null;
                        }
                        cur = who;
                    }
                    break;
                case "nickname":
                    if (!t.isEmpty()) cur = t;
                    break;
                case "source_layout":
                    // 설명 칸에 원래 글 전체가 있다('원본 메시지 {이름} {글}') — source_message 칸은 첫 줄만 보이고 '…'로 잘림
                    if (d.startsWith(SOURCE_PREFIX)) qFull = d.substring(SOURCE_PREFIX.length());
                    qTop = top;
                    break;
                case "source_nickname":
                    qn = t.isEmpty() ? d : t;
                    if (qTop < 0) qTop = top;
                    break;
                case "source_message":
                    qt = t.isEmpty() ? d : t;
                    if (qTop < 0) qTop = top;
                    break;
                case "image":            // 사진 말풍선(사진으로 단 답장 등) — 인용이 다음 글에 잘못 붙지 않게 여기서 끊는다
                    qn = null;
                    qt = null;
                    qFull = null;
                    qTop = -1;
                    break;
                case "message": {
                    String m = t.isEmpty() ? d : t;
                    if (m.startsWith(REPLY_PREFIX)) m = m.substring(REPLY_PREFIX.length());
                    if (qFull != null && qn != null && qFull.startsWith(qn + " ")) qt = qFull.substring(qn.length() + 1);
                    boolean near = qt != null && qTop >= 0 && top >= qTop && top - qTop <= QUOTE_MAX_GAP_PX;
                    out.add(new String[]{cur, m, near ? qn : null, near ? qt : null});
                    qn = null;
                    qt = null;
                    qFull = null;
                    qTop = -1;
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

    /** 비교용 — 파일 알림은 '파일: 이름', 말풍선은 '이름'만이라 앞머리를 뗀다. */
    private static String core(String s) {
        return norm(s).replaceFirst("^파일:\\s*", "");
    }

    static boolean same(String a, String b) {
        String x = core(a), y = core(b);
        if (x.isEmpty() || y.isEmpty()) return false;
        if (x.equals(y)) return true;
        // 긴 글은 말풍선에서 잘려 보일 수 있다 — 앞 15자 이상이 같으면 같은 글로
        return (y.length() >= 15 && x.startsWith(y)) || (x.length() >= 15 && y.startsWith(x));
    }

    /** 우리 봇이 보낸 글('[이름] …')인지 — 봇 말풍선엔 이름 칸이 없어 앞 사람 글로 읽히므로 걸러낸다. */
    static boolean looksOurs(String text) {
        return norm(text).matches("^\\[[^\\]]{1,20}\\].*");
    }

    /**
     * 이 방에서 대기 중인 글마다 같은 말풍선을 찾아 답장이면 원래 글을 기록한다.
     * 그리고 짝지은 가장 아래 말풍선보다 더 아래에 있는데 받은 적 없는 글(방을 연 사이에 와서 알림이 안 뜬 글)은 복구 글로 줄에 넣는다.
     * 돌려주는 값 {답장 수, 복구 수}.
     */
    private static int[] enrichHeld(Context c, String room, List<String[]> bubbles) throws Exception {
        boolean[] used = new boolean[bubbles.size()];
        File[] fs = Outbox.list(c);
        int found = 0, lowest = -1;
        for (int k = fs.length - 1; k >= 0; k--) {          // 새 글부터 — 아래 말풍선부터 짝짓기
            if (fs[k].length() > BIG_FILE) continue;
            JSONObject it;
            try {
                it = Outbox.read(fs[k]);
            } catch (Exception e) {
                continue;
            }
            if (!it.optBoolean("hold") || !room.equals(it.optString("room"))) continue;
            String sender = it.optString("sender"), text = it.optString("text");
            int hit = -1, same = 0;
            for (int b = bubbles.size() - 1; b >= 0; b--) {
                String[] bb = bubbles.get(b);
                if (!sender.equals(bb[0]) || !same(text, bb[1])) continue;
                same++;
                if (hit < 0 && !used[b]) hit = b;
            }
            if (hit < 0) continue;
            used[hit] = true;
            lowest = Math.max(lowest, hit);
            String[] bb = bubbles.get(hit);
            // 같은 사람이 같은 글을 화면에 둘 이상 남겼으면(예: '네') 어느 답장인지 확실하지 않다 — 인용을 붙이지 않는다
            if (same == 1 && bb[3] != null && !bb[3].isEmpty()) {
                JSONObject q = new JSONObject();
                q.put("nick", bb[2] == null ? "" : bb[2]);
                q.put("text", bb[3]);
                putEnrich(c, it.optString("ikey"), q);
                found++;
            }
        }
        int recovered = 0;
        if (lowest >= 0) {
            for (int b = lowest + 1; b < bubbles.size(); b++) {
                String[] bb = bubbles.get(b);
                if (used[b] || bb[0].isEmpty() || norm(bb[1]).isEmpty() || looksOurs(bb[1])) continue;
                if (wasSent(c, room, bb[0], bb[1]) || inOutbox(c, room, bb[0], bb[1])) continue;
                JSONObject item = new JSONObject();
                item.put("room", room);
                item.put("sender", bb[0]);
                item.put("text", bb[1]);
                item.put("sent_at", System.currentTimeMillis());
                item.put("is_group", true);
                JSONObject hint = new JSONObject();
                hint.put("recovered", true);   // 알림 없이 방 화면에서 읽은 글
                item.put("hint", hint);
                if (bb[3] != null && !bb[3].isEmpty()) {
                    JSONObject q = new JSONObject();
                    q.put("nick", bb[2] == null ? "" : bb[2]);
                    q.put("text", bb[3]);
                    item.put("reply_to", q);
                }
                Outbox.add(c, item);
                rememberRecovered(c, room, bb[0], bb[1]);
                recovered++;
            }
        }
        return new int[]{found, recovered};
    }

    /**
     * 사진 묶음·파일을 꺼내는 사이(방이 열려 있어 알림이 안 뜨는 동안) 새로 온 글을 살린다.
     * 꺼내기 전 화면의 마지막 글 말풍선(끝 두 개가 이어진 자리)을 꺼낸 뒤 화면에서 찾아, 그보다 아래 글만 복구 글로 넣는다.
     * 대기 글과 짝지어 기준을 잡는 enrichHeld 는 사진 묶음만 기다리던 경우(글 말풍선 짝이 없음) 기준이 없어 놓쳤다.
     * 기준을 못 찾으면(새 글이 많아 화면 밖으로 밀림 등) 아무것도 넣지 않는다 — 옛 글을 새 글로 잘못 올리지 않게.
     */
    private static int recoverNew(Context c, String room, List<String[]> before, List<String[]> after) throws Exception {
        if (before.isEmpty() || after.isEmpty()) return 0;
        int k = Math.min(2, before.size());
        int anchor = -1;
        for (int a = after.size() - 1; a >= k - 1 && anchor < 0; a--) {
            boolean ok = true;
            for (int j = 0; j < k && ok; j++) {
                String[] x = before.get(before.size() - 1 - j), y = after.get(a - j);
                ok = x[0].equals(y[0]) && same(x[1], y[1]);
            }
            if (ok) anchor = a;
        }
        if (anchor < 0) return 0;
        int n = 0;
        for (int b = anchor + 1; b < after.size(); b++) {
            String[] bb = after.get(b);
            if (bb[0].isEmpty() || norm(bb[1]).isEmpty() || looksOurs(bb[1])) continue;
            if (wasSent(c, room, bb[0], bb[1]) || inOutbox(c, room, bb[0], bb[1])) continue;
            JSONObject item = new JSONObject();
            item.put("room", room);
            item.put("sender", bb[0]);
            item.put("text", bb[1]);
            item.put("sent_at", System.currentTimeMillis());
            item.put("is_group", true);
            JSONObject hint = new JSONObject();
            hint.put("recovered", true);
            item.put("hint", hint);
            if (bb[3] != null && !bb[3].isEmpty()) {
                JSONObject q = new JSONObject();
                q.put("nick", bb[2] == null ? "" : bb[2]);
                q.put("text", bb[3]);
                item.put("reply_to", q);
            }
            Outbox.add(c, item);
            rememberRecovered(c, room, bb[0], bb[1]);
            n++;
        }
        return n;
    }

    private static boolean inOutbox(Context c, String room, String sender, String text) {
        for (File f : Outbox.list(c)) {
            if (f.length() > BIG_FILE) continue;
            try {
                JSONObject it = Outbox.read(f);
                if (room.equals(it.optString("room")) && sender.equals(it.optString("sender"))
                        && same(text, it.optString("text"))) return true;
            } catch (Exception ignored) {
            }
        }
        return false;
    }

    private static SharedPreferences prefs(Context c) {
        return c.getSharedPreferences("room_reader", Context.MODE_PRIVATE);
    }

    private static String sig(String room, String sender, String text) {
        return room + "\u001f" + sender + "\u001f" + norm(text);
    }

    /** 서버로 보낸 글 기억(최근 150건) — 복구할 때 이미 보낸 글을 다시 넣지 않게. */
    static synchronized void rememberSent(Context c, String room, String sender, String text) {
        pushRecent(c, "sent", sig(room, sender, text));
    }

    private static synchronized void rememberRecovered(Context c, String room, String sender, String text) {
        pushRecent(c, "recovered", System.currentTimeMillis() + "\u001e" + sig(room, sender, text));
        pushRecent(c, "sent", sig(room, sender, text));
    }

    private static void pushRecent(Context c, String key, String v) {
        try {
            JSONArray arr = new JSONArray(prefs(c).getString(key, "[]"));
            arr.put(v);
            JSONArray keep = new JSONArray();
            for (int i = Math.max(0, arr.length() - RECENT_MAX); i < arr.length(); i++) keep.put(arr.get(i));
            prefs(c).edit().putString(key, keep.toString()).apply();
        } catch (Exception ignored) {
        }
    }

    private static synchronized boolean wasSent(Context c, String room, String sender, String text) {
        try {
            String s = sig(room, sender, text);
            JSONArray arr = new JSONArray(prefs(c).getString("sent", "[]"));
            for (int i = 0; i < arr.length(); i++) {
                String[] p = arr.getString(i).split("\u001f", 3);
                if (p.length == 3 && p[0].equals(room) && p[1].equals(sender) && same(p[2], text)) return true;
                if (arr.getString(i).equals(s)) return true;
            }
        } catch (Exception ignored) {
        }
        return false;
    }

    /** 방 화면에서 복구해 넣은 글에 뒤늦게 알림이 와도 두 번 넣지 않게(5분 안). */
    static synchronized boolean recentlyRecovered(Context c, String room, String sender, String text) {
        try {
            long now = System.currentTimeMillis();
            JSONArray arr = new JSONArray(prefs(c).getString("recovered", "[]"));
            for (int i = 0; i < arr.length(); i++) {
                String[] p = arr.getString(i).split("\u001e", 2);
                if (p.length < 2) continue;
                long at = Long.parseLong(p[0]);
                if (Math.abs(now - at) > RECOVER_DEDUP_MS) continue;
                String[] q = p[1].split("\u001f", 3);
                if (q.length == 3 && q[0].equals(room) && q[1].equals(sender) && same(q[2], text)) return true;
            }
        } catch (Exception ignored) {
        }
        return false;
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

    /** 꺼낸 사진·파일 기록 {files:[{path,name,mime,size}], why}. 최대 ENRICH_MAX 건. */
    private static synchronized void putMedia(Context c, String ikey, List<String[]> got, String why) {
        if (ikey == null || ikey.isEmpty()) return;
        try {
            JSONObject m = new JSONObject();
            JSONArray fs = new JSONArray();
            if (got != null) for (String[] g : got) {
                JSONObject f = new JSONObject();
                f.put("path", g[0]);
                f.put("name", g[1]);
                f.put("mime", g[2]);
                f.put("size", Long.parseLong(g[3]));
                fs.put(f);
            }
            m.put("files", fs);
            if (why != null && !why.isEmpty()) m.put("why", why);   // 일부만 꺼낸 경우도 까닭을 함께
            // 줄에 그 글이 이미 없으면(먼저 나감) 받은 파일은 쓸 데가 없다 — 남기지 않고 지운다
            if (!outboxHas(c, ikey)) {
                deleteFiles(fs);
                OutSender.status(c, "꺼낸 사진·파일을 붙일 글이 이미 나감 — 지움");
                return;
            }
            JSONObject all = new JSONObject(prefs(c).getString("media", "{}"));
            all.put(ikey, m);
            while (all.length() > ENRICH_MAX) {
                Iterator<String> ks = all.keys();
                String old = ks.next();
                JSONObject om = all.optJSONObject(old);
                if (om != null) deleteFiles(om.optJSONArray("files"));
                all.remove(old);
            }
            prefs(c).edit().putString("media", all.toString()).commit();
        } catch (Exception ignored) {
        }
    }

    private static boolean outboxHas(Context c, String ikey) {
        for (File f : Outbox.list(c)) {
            if (f.length() > BIG_FILE) continue;
            try {
                if (ikey.equals(Outbox.read(f).optString("ikey"))) return true;
            } catch (Exception ignored) {
            }
        }
        return false;
    }

    private static void deleteFiles(JSONArray fs) {
        if (fs == null) return;
        File dir = null;
        for (int i = 0; i < fs.length(); i++) {
            JSONObject x = fs.optJSONObject(i);
            if (x == null) continue;
            File f = new File(x.optString("path"));
            dir = f.getParentFile();
            f.delete();
        }
        if (dir != null) {
            String[] left = dir.list();
            if (left == null || left.length == 0) dir.delete();
        }
    }

    static synchronized JSONObject enrichmentMedia(Context c, String ikey) {
        try {
            return new JSONObject(prefs(c).getString("media", "{}")).optJSONObject(ikey);
        } catch (Exception e) {
            return null;
        }
    }

    /** 서버로 다 보낸 뒤 — 기록과 받은 파일을 지운다. */
    static synchronized void dropMedia(Context c, String ikey) {
        try {
            JSONObject all = new JSONObject(prefs(c).getString("media", "{}"));
            JSONObject m = all.optJSONObject(ikey);
            JSONArray fs = m == null ? null : m.optJSONArray("files");
            File dir = null;
            if (fs != null) for (int i = 0; i < fs.length(); i++) {
                File f = new File(fs.getJSONObject(i).optString("path"));
                dir = f.getParentFile();
                f.delete();
            }
            if (dir != null) {
                String[] left = dir.list();
                if (left == null || left.length == 0) dir.delete();
            }
            all.remove(ikey);
            prefs(c).edit().putString("media", all.toString()).commit();
        } catch (Exception ignored) {
        }
    }

    static synchronized JSONObject enrichment(Context c, String ikey) {
        try {
            return new JSONObject(prefs(c).getString("enrich", "{}")).optJSONObject(ikey);
        } catch (Exception e) {
            return null;
        }
    }

    private static synchronized void release(Context c, String room, long startedMs, boolean ok) {
        try {
            JSONObject done = new JSONObject(prefs(c).getString("read_done", "{}"));
            done.put(room, startedMs);
            JSONObject oks = new JSONObject(prefs(c).getString("read_ok", "{}"));
            oks.put(room, ok);
            prefs(c).edit().putString("read_done", done.toString()).putString("read_ok", oks.toString()).apply();
        } catch (Exception ignored) {
        }
    }

    /**
     * 대기 중인 글을 이제 보내도 되는지. null = 아직 기다림, "ok"/"failed" = 그 글이 온 뒤 방을 읽음(성공/실패),
     * "timeout" = 45초 지남. 폰 시계가 뒤로 가 파일 시각이 미래가 되면 바로 보낸다(줄이 막히지 않게).
     */
    static synchronized String releaseState(Context c, String room, long createdMs, boolean media) {
        long now = System.currentTimeMillis();
        if (createdMs > now + 60_000) return "timeout";
        // 이 방을 읽는(사진·파일 꺼내는) 중이면 기다린다 — 끝나기 전에 '못 꺼냄'으로 먼저 나가 꺼낸 파일이 버려지지 않게(최대 10분)
        Long r0 = reading.get(room);
        if (r0 != null && now - r0 < READ_MAX_MS) return null;
        try {
            long done = new JSONObject(prefs(c).getString("read_done", "{}")).optLong(room, 0);
            if (done >= createdMs)
                return new JSONObject(prefs(c).getString("read_ok", "{}")).optBoolean(room, false) ? "ok" : "failed";
        } catch (Exception e) {
            return "failed";
        }
        return now - createdMs >= (media ? MEDIA_HOLD_MS : HOLD_MS) ? "timeout" : null;
    }
}
