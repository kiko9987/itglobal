package com.itgaircon.kakaobridge;

import android.accessibilityservice.AccessibilityService;
import android.app.KeyguardManager;
import android.content.Context;
import android.content.Intent;
import android.os.Bundle;
import android.os.PowerManager;
import android.view.accessibility.AccessibilityEvent;
import android.view.accessibility.AccessibilityNodeInfo;

import java.util.ArrayList;
import java.util.List;

/**
 * 카톡 '공유하기' 화면에서 방을 골라 보내기를 누르는 접근성 서비스.
 * 버튼 이름은 카톡 버전마다 다를 수 있어, 실패하면 화면 글자 목록(screens)을 서버로 보내 원인을 본다.
 *
 * 같은 글이 두 번 가지 않게: 보내기(확인·전송)를 한 번이라도 눌렀으면 pressedSend=true —
 * 그 뒤 실패는 서버가 저절로 다시 보내지 않고 사람에게 묻는다.
 */
public class KakaoClicker extends AccessibilityService {
    private static volatile KakaoClicker instance;
    private static final String[] CONFIRM = {"확인", "전송", "보내기"};

    static final class Result {
        boolean ok, pressedSend;
        String error = "";
        final StringBuilder screens = new StringBuilder();
    }

    static boolean enabled() {
        return instance != null;
    }

    /** 앱이 화면을 쓰는 중(방 읽기·카톡 보내기)인 동안은 지킴이가 손대지 않는다. 끝나면 0. */
    private static volatile long busyUntil = 0;
    private static long roomOpenSince = 0;
    private static volatile long workEnd = 0;
    static final long ROOM_OPEN_MAX_MS = 60_000;

    /**
     * 방 지킴이(5초마다, 알림 받는 쪽에서 부름). 카톡은 화면에 열려 있는 방의 새 글엔 알림을 띄우지 않는다 —
     * 방이 늦게 열려 그대로 남으면 그 뒤 글이 전부 빠진다(12-04 실측: 방 열기 실패 뒤 방이 열린 채 멈춤).
     * 앱이 화면을 쓰지 않는데 카톡 방이 1분 넘게 앞에 떠 있으면 홈으로 나간다. 봇 폰 전용이라 사람이 볼 일은 드묾.
     */
    static String guardIdleRoom() {
        KakaoClicker s = instance;
        long now = System.currentTimeMillis();
        if (s == null || now < busyUntil) {
            roomOpenSince = 0;
            return null;
        }
        boolean open = false;
        try {
            AccessibilityNodeInfo r = s.kakaoRoot();
            open = r != null && !r.findAccessibilityNodeInfosByViewId(
                    KakaoListener.KAKAO + ":id/chat_log_recycler_list").isEmpty();
        } catch (Exception ignored) {
        }
        if (!open) {
            roomOpenSince = 0;
            return null;
        }
        // 앱 작업이 막 끝났는데 방이 떠 있으면 작업이 남긴 것(늦게 열린 방) — 기다리지 않고 바로 나간다
        if (now - workEnd < 30_000) {
            roomOpenSince = 0;
            s.performGlobalAction(GLOBAL_ACTION_HOME);
            return "작업 뒤 늦게 열린 카톡 방을 닫음(열려 있으면 알림이 안 옴)";
        }
        if (roomOpenSince == 0) {
            roomOpenSince = now;
            return null;
        }
        if (now - roomOpenSince < ROOM_OPEN_MAX_MS) return null;
        roomOpenSince = 0;
        s.performGlobalAction(GLOBAL_ACTION_HOME);
        return "카톡 방이 1분 넘게 열려 있어 홈으로 나감(열려 있으면 알림이 안 옴)";
    }

    @Override
    protected void onServiceConnected() {
        instance = this;
    }

    @Override
    public boolean onUnbind(Intent intent) {
        instance = null;
        return super.onUnbind(intent);
    }

    @Override
    public void onDestroy() {
        instance = null;
        super.onDestroy();
    }

    @Override
    public void onAccessibilityEvent(AccessibilityEvent event) {
        // 이벤트로 움직이지 않고, 보낼 때만 화면을 읽는다(OutSender 작업 줄에서)
    }

    @Override
    public void onInterrupt() {
    }

    /** 공유 인텐트를 열고 방을 골라 보낸다. 작업 줄(배경 스레드)에서 부른다. */
    static Result share(Context c, Intent share, String room) {
        Result res = new Result();
        KakaoClicker s = instance;
        if (s == null) {
            res.error = "접근성(카톡 연결)이 꺼져 있음";
            return res;
        }
        PowerManager pm = (PowerManager) c.getSystemService(Context.POWER_SERVICE);
        @SuppressWarnings("deprecation")
        PowerManager.WakeLock wl = pm.newWakeLock(PowerManager.SCREEN_BRIGHT_WAKE_LOCK
                | PowerManager.ACQUIRE_CAUSES_WAKEUP, "kakaobridge:send");
        wl.acquire(90_000);
        busyUntil = Long.MAX_VALUE;
        try {
            sleep(800);
            KeyguardManager km = (KeyguardManager) c.getSystemService(Context.KEYGUARD_SERVICE);
            if (km != null && km.isKeyguardLocked()) {
                res.error = "화면 잠금이 걸려 있음(봇 폰 화면 잠금을 '없음'으로)";
                return res;
            }
            s.performGlobalAction(GLOBAL_ACTION_HOME);
            sleep(1000);
            share.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_CLEAR_TASK);
            s.startActivity(share);

            // 1) 방 고르기 — 보이면 바로, 3초 안에 안 보이면 검색 칸에 방 이름
            AccessibilityNodeInfo hit = null;
            boolean searched = false;
            long start = System.currentTimeMillis();
            while (System.currentTimeMillis() - start < 20_000) {
                sleep(500);
                AccessibilityNodeInfo root = s.kakaoRoot();
                if (root == null) continue;
                hit = findExact(root, room);
                if (hit != null) break;
                if (!searched && System.currentTimeMillis() - start > 3000) {
                    AccessibilityNodeInfo edit = findEdit(root);
                    if (edit != null) {
                        edit.performAction(AccessibilityNodeInfo.ACTION_CLICK);
                        Bundle b = new Bundle();
                        b.putCharSequence(AccessibilityNodeInfo.ACTION_ARGUMENT_SET_TEXT_CHARSEQUENCE, room);
                        edit.performAction(AccessibilityNodeInfo.ACTION_SET_TEXT, b);
                        searched = true;
                        sleep(1200);
                    }
                }
            }
            if (hit == null) {
                res.error = "공유 화면에서 방 '" + room + "'을 찾지 못함";
                dump(s.kakaoRoot(), "방 찾기 실패", res.screens);
                return res;
            }
            AccessibilityNodeInfo row = clickable(hit);
            if (row == null || !row.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
                res.error = "방을 누르지 못함";
                dump(s.kakaoRoot(), "방 누르기 실패", res.screens);
                return res;
            }
            sleep(900);
            // 체크 칸이 있는 목록이면 체크됐는지 확인(이미 체크돼 있었다면 방금 눌러 풀렸을 수 있음)
            row.refresh();
            AccessibilityNodeInfo box = findCheckable(row);
            boolean hasBox = box != null;
            if (box != null) {
                box.refresh();
                if (!box.isChecked()) {
                    row.performAction(AccessibilityNodeInfo.ACTION_CLICK);
                    sleep(700);
                    box.refresh();
                    if (!box.isChecked()) {
                        res.error = "방이 선택되지 않음";
                        dump(s.kakaoRoot(), "선택 확인 실패", res.screens);
                        return res;
                    }
                }
            }
            dump(s.kakaoRoot(), "방 고른 뒤", res.screens);

            // 2) 확인·전송 누르기 — 첫 번은 글자·설명 모두, 그 뒤(확인 창)는 글자 버튼만
            int presses = 0;
            int quiet = 0;
            long t2 = System.currentTimeMillis();
            while (System.currentTimeMillis() - t2 < 15_000 && presses < 3) {
                AccessibilityNodeInfo root = s.kakaoRoot();
                AccessibilityNodeInfo btn = root == null ? null : findConfirm(root, presses == 0);
                if (btn != null) {
                    AccessibilityNodeInfo b = clickable(btn);
                    if (b != null && b.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
                        presses++;
                        res.pressedSend = true;
                        quiet = 0;
                        sleep(1500);
                        dump(s.kakaoRoot(), "누름 " + presses, res.screens);
                        continue;
                    }
                }
                if (presses > 0 && ++quiet >= 3) break;   // 더 누를 버튼이 없다 — 끝난 것으로
                sleep(600);
            }
            if (presses == 0) {
                res.error = "확인·전송 버튼을 찾지 못함";
                dump(s.kakaoRoot(), "버튼 찾기 실패", res.screens);
                return res;
            }
            // 누른 뒤에도 공유 화면(방에 체크된 목록)이 그대로면 안 간 것일 수 있다 — 사람이 확인하게
            if (hasBox) {
                AccessibilityNodeInfo root = s.kakaoRoot();
                AccessibilityNodeInfo again = root == null ? null : findExact(root, room);
                AccessibilityNodeInfo againRow = again == null ? null : clickable(again);
                AccessibilityNodeInfo againBox = againRow == null ? null : findCheckable(againRow);
                if (againBox != null) {
                    res.error = "보내기를 눌렀지만 공유 화면이 닫히지 않음";
                    dump(root, "누른 뒤에도 공유 화면", res.screens);
                    return res;
                }
            }
            res.ok = true;
            return res;
        } catch (Exception e) {
            res.error = "보내기 중 오류: " + e.getClass().getSimpleName();
            return res;
        } finally {
            try {
                s.performGlobalAction(GLOBAL_ACTION_HOME);
            } catch (Exception ignored) {
            }
            if (wl.isHeld()) wl.release();
            busyUntil = 0;
            workEnd = System.currentTimeMillis();
        }
    }

    /** 방 화면 한 칸: {top, id, text, desc}. */
    static final class Read {
        boolean ok;
        String error = "";
        final List<String[]> nodes = new ArrayList<>();
        String dump = "";
        final List<String> tapDumps = new ArrayList<>();
        /** 꺼낸 사진·파일 — 줄 글 ikey → {path, name, mime, size} 목록. */
        final java.util.Map<String, List<String[]>> media = new java.util.HashMap<>();
        /** 못 꺼낸 까닭 — 줄 글 ikey → 설명. */
        final java.util.Map<String, String> mediaWhy = new java.util.HashMap<>();
        /** 다 꺼낸 뒤 한 번 더 읽은 칸 — 꺼내는 사이(방이 열려 알림이 없는 동안) 온 글 복구용. */
        final List<String[]> nodesAfter = new ArrayList<>();
    }

    /**
     * 방을 연 김에 꺼낼 사진 묶음·파일 하나. kind = file / bundle.
     * 보낸 사람(sender)의 같은 종류 말풍선 중 아래에서 fromBottom 번째(파일은 같은 이름끼리). count = 묶음 사진 수.
     */
    static final class Target {
        final String ikey, kind, name, sender;
        final int fromBottom, count;

        Target(String ikey, String kind, String name, String sender, int fromBottom, int count) {
            this.ikey = ikey;
            this.kind = kind;
            this.name = name;
            this.sender = sender == null ? "" : sender;
            this.fromBottom = fromBottom;
            this.count = count;
        }
    }

    /**
     * 알림의 '열기'로 카톡방을 열어 화면 칸을 읽는다(답장 원래 글 찾기). 끝나면 홈으로.
     * targets = 알림이 '사진 N장을 보냈습니다'·'파일: …'뿐이던 글 — 말풍선 옆 [공유]로 꺼낸다(앱 1.7).
     */
    static Read readRoomNodes(Context c, android.app.PendingIntent open, String room, List<Target> targets) {
        Read res = new Read();
        KakaoClicker s = instance;
        if (s == null) {
            res.error = "접근성(카톡 연결)이 꺼져 있음";
            return res;
        }
        PowerManager pm = (PowerManager) c.getSystemService(Context.POWER_SERVICE);
        @SuppressWarnings("deprecation")
        PowerManager.WakeLock wl = pm.newWakeLock(PowerManager.SCREEN_BRIGHT_WAKE_LOCK
                | PowerManager.ACQUIRE_CAUSES_WAKEUP, "kakaobridge:read");
        wl.acquire(60_000 + 50_000L * targets.size());
        busyUntil = Long.MAX_VALUE;
        try {
            sleep(600);
            KeyguardManager km = (KeyguardManager) c.getSystemService(Context.KEYGUARD_SERVICE);
            if (km != null && km.isKeyguardLocked()) {
                res.error = "화면 잠금이 걸려 있음";
                return res;
            }
            android.app.ActivityOptions o = android.app.ActivityOptions.makeBasic();
            if (android.os.Build.VERSION.SDK_INT >= 34)
                o.setPendingIntentBackgroundActivityStartMode(
                        android.app.ActivityOptions.MODE_BACKGROUND_ACTIVITY_START_ALLOWED);
            open.send(s, 0, null, null, null, null, o.toBundle());
            AccessibilityNodeInfo root = null;
            long start = System.currentTimeMillis();
            boolean inRoom = false;
            while (System.currentTimeMillis() - start < 8_000) {
                sleep(600);
                root = s.kakaoRoot();
                if (root != null && titleIs(root, room)) {
                    inRoom = true;
                    break;
                }
            }
            if (!inRoom) {
                // 한 번 더 — 홈으로 나갔다가 알림의 '방 열기'를 다시 보낸다(첫 번째가 다른 화면에 막혔을 때)
                String first = activePkg(s);
                s.performGlobalAction(GLOBAL_ACTION_HOME);
                sleep(1200);
                inRoom = openRoom(s, open, room);
                if (!inRoom) {
                    res.error = "카톡방이 열리지 않음(앞 화면 " + first + " → " + activePkg(s) + ")";
                    res.dump = screenText(s.kakaoRoot(), null);
                    return res;
                }
            }
            sleep(700);   // 말풍선이 다 그려지게
            root = s.kakaoRoot();
            res.dump = screenText(root, res.nodes);
            res.ok = true;
            curRoom = room;
            curOpen = open;
            int bundlesAtStart = countLeftBundles(s, root);
            boolean bundlesMoved = false;
            for (Target t : targets) {
                StringBuilder log = new StringBuilder();
                String[] why = {""};
                List<String[]> got = null;
                try {
                    backToRoom(s, log);
                    boolean file = "file".equals(t.kind);
                    // 꺼내는 사이 새 묶음이 오면 '아래에서 몇 번째'가 어긋난다 — 그 뒤 묶음은 꺼내지 않는다(엉뚱한 사진이 붙지 않게)
                    if (!file && (bundlesMoved || countLeftBundles(s, s.kakaoRoot()) != bundlesAtStart)) {
                        bundlesMoved = true;
                        why[0] = "꺼내는 사이 방에 새 사진 묶음이 와 어느 묶음인지 확실하지 않음";
                    } else {
                        if (file) downloadFile(s, t, log, why);
                        got = shareOut(s, t, log, why);
                    }
                } catch (Exception e) {
                    why[0] = "꺼내기 오류 " + e.getClass().getSimpleName();
                }
                if (got != null) {
                    res.media.put(t.ikey, got);
                    StringBuilder part = new StringBuilder();
                    if (t.count > 0 && got.size() < t.count)
                        part.append("사진 ").append(t.count).append("장 중 ").append(got.size()).append("장만 꺼냄");
                    String se = ShareInbox.error();
                    if (!se.isEmpty()) part.append(part.length() > 0 ? "; " : "").append("일부 파일 복사 실패");
                    if (part.length() > 0) res.mediaWhy.put(t.ikey, part.toString());
                } else {
                    res.mediaWhy.put(t.ikey, why[0].isEmpty() ? "알 수 없는 까닭" : why[0]);
                }
                res.tapDumps.add("== 꺼내기 " + t.kind + " " + (t.name == null ? "" : t.name) + " #" + t.fromBottom
                        + (got == null ? " 실패: " + why[0] : " 성공") + "\n" + log);
            }
            if (!targets.isEmpty()) {
                backToRoom(s, new StringBuilder());
                AccessibilityNodeInfo after = s.kakaoRoot();
                if (after != null && titleIs(after, room)) screenText(after, res.nodesAfter);
            }
            return res;
        } catch (Exception e) {
            res.error = "방 읽기 오류: " + e.getClass().getSimpleName() + " " + e.getMessage();
            return res;
        } finally {
            curOpen = null;
            try {
                s.performGlobalAction(GLOBAL_ACTION_HOME);
            } catch (Exception ignored) {
            }
            if (wl.isHeld()) wl.release();
            busyUntil = 0;
            workEnd = System.currentTimeMillis();
        }
    }

    /**
     * 카톡 공감 칸 이름 — 길게 누르면 뜨는 줄(12-04 폴드 실측): 손하트·엄지척·하트·따봉·확인·웃음·놀라움·슬픔.
     * 서버가 주는 이름(좋아요·체크·놀람 …)을 실제 칸 이름으로 바꾼다.
     */
    private static String[] reactionNames(String label) {
        switch (label) {
            case "하트": return new String[]{"하트"};
            case "체크": return new String[]{"확인", "체크"};
            case "웃음": return new String[]{"웃음"};
            case "놀람": return new String[]{"놀라움", "놀람"};
            case "슬픔": return new String[]{"슬픔"};
            case "손하트": return new String[]{"손하트"};
            default: return new String[]{"따봉", "엄지척", "좋아요"};   // 노란 엄지(따봉)가 흔히 쓰는 것 — 살색 엄지척보다 먼저(12-04 부장님)
        }
    }

    /**
     * 슬랙 이모지 → 카톡 공감. 알림의 '방 열기'로 방을 열고, 그 글 말풍선을 길게 눌러 공감을 고른다. 끝나면 홈으로.
     * 말풍선은 글자로 찾는다(아래에서 가장 가까운 것, 안 보이면 위로 5번까지 넘겨 봄).
     * 공감을 누른 뒤에는 pressedSend — 서버가 다시 시도하지 않는다(두 번 누르면 취소되므로).
     */
    static Result react(Context c, android.app.PendingIntent open, String room, String sender, String text, String label) {
        return react(c, open, room, sender, text, label, new String[0], "");
    }

    /**
     * menuNames 가 있으면(빠른 줄에 없는 공감) 빠른 줄 → '리액션 메뉴' 순으로 그 이름을 찾고,
     * 못 찾으면 fallback(빠른 줄 label)으로 대신 누른다. fallback 이 없으면 아무것도 누르지 않는다(엉뚱한 공감 방지).
     * 리액션 메뉴 칸 이름은 확인하지 않은 짐작 — 못 찾으면 메뉴의 버튼 이름만 기록해 둔다(말풍선 글은 남기지 않음).
     */
    static Result react(Context c, android.app.PendingIntent open, String room, String sender, String text, String label,
                        String[] menuNames, String fallback) {
        Result res = new Result();
        KakaoClicker s = instance;
        if (s == null) {
            res.error = "접근성(카톡 연결)이 꺼져 있음";
            return res;
        }
        if (open == null) {
            res.error = "봇 폰이 다시 켜진 뒤 이 방 알림을 아직 받지 못해 방을 열 수 없음";
            return res;
        }
        PowerManager pm = (PowerManager) c.getSystemService(Context.POWER_SERVICE);
        @SuppressWarnings("deprecation")
        PowerManager.WakeLock wl = pm.newWakeLock(PowerManager.SCREEN_BRIGHT_WAKE_LOCK
                | PowerManager.ACQUIRE_CAUSES_WAKEUP, "kakaobridge:react");
        wl.acquire(60_000);
        busyUntil = Long.MAX_VALUE;
        try {
            sleep(600);
            KeyguardManager km = (KeyguardManager) c.getSystemService(Context.KEYGUARD_SERVICE);
            if (km != null && km.isKeyguardLocked()) {
                res.error = "화면 잠금이 걸려 있음";
                return res;
            }
            boolean in = openRoom(s, open, room);
            if (!in && dismissMenus(s) > 0) {   // 앞 작업에서 남은 공감 메뉴가 방을 가리고 있었으면 닫고 다시 본다
                AccessibilityNodeInfo r0 = s.kakaoRoot();
                in = r0 != null && titleIs(r0, room) && hasId(r0, "chat_log_recycler_list");
            }
            if (!in) {
                s.performGlobalAction(GLOBAL_ACTION_HOME);
                sleep(1200);
                in = openRoom(s, open, room);
            }
            if (!in) {
                res.error = "카톡방이 열리지 않음(앞 화면 " + activePkg(s) + ")";
                return res;
            }
            dismissMenus(s);
            sleep(700);
            AccessibilityNodeInfo bubble = null;
            for (int i = 0; i < 6; i++) {
                bubble = findBubble(s.kakaoRoot(), text);
                if (bubble != null || i == 5) break;
                AccessibilityNodeInfo list = null;
                AccessibilityNodeInfo root = s.kakaoRoot();
                if (root != null) for (AccessibilityNodeInfo n : all(root)) if (idIs(n, "chat_log_recycler_list")) list = n;
                if (list == null || !list.performAction(AccessibilityNodeInfo.ACTION_SCROLL_BACKWARD)) break;
                sleep(900);
            }
            if (bubble == null) {
                AccessibilityNodeInfo rr = s.kakaoRoot();
                int msgs = 0;
                if (rr != null) for (AccessibilityNodeInfo n : all(rr)) if (idIs(n, "message")) msgs++;
                res.screens.append("(말풍선 못 찾음: 방 제목 ").append(rr != null && titleIs(rr, room) ? "맞음" : "아님")
                        .append(", 보이는 말풍선 ").append(msgs).append("개, 앞 화면 ").append(activePkg(s)).append(")").append(NL);
                res.error = "카톡 방에서 그 글 말풍선을 찾지 못함(오래됐거나 지워졌을 수 있음)";
                return res;
            }
            if (!longPress(s, bubble)) {
                res.error = "말풍선 길게 누르기 실패";
                return res;
            }
            sleep(1300);
            AccessibilityNodeInfo hit;
            String used = label;
            if (menuNames == null || menuNames.length == 0) {
                hit = findAny(s, reactionNames(label), true);
            } else {
                hit = findAny(s, menuNames, true);   // 빠른 줄에 있으면 바로
                boolean menuOpened = false;
                if (hit == null) {
                    AccessibilityNodeInfo menu = findInWindows(s, "리액션 메뉴", true);
                    AccessibilityNodeInfo mb = menu == null ? null : (menu.isClickable() ? menu : clickable(menu));
                    if (mb != null && mb.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
                        menuOpened = true;
                        sleep(1300);
                        hit = findAny(s, menuNames, false);
                        if (hit == null) dumpButtons(s, "리액션 메뉴(" + label + " 못 찾음)", res.screens);
                    }
                }
                if (hit == null && fallback != null && !fallback.isEmpty()) {
                    // 메뉴를 닫고 다시 길게 눌러 빠른 줄에서 대신할 공감
                    dismissMenus(s);
                    AccessibilityNodeInfo r0 = s.kakaoRoot();
                    if (r0 == null || !titleIs(r0, room)) {
                        res.error = "대신할 공감(" + fallback + ")을 누르려다 방에서 나감";
                        return res;
                    }
                    AccessibilityNodeInfo b2 = findBubble(r0, text);
                    if (b2 == null || !longPress(s, b2)) {
                        res.error = "대신할 공감(" + fallback + ")을 누르려 다시 길게 누르지 못함";
                        return res;
                    }
                    sleep(1300);
                    hit = findAny(s, reactionNames(fallback), true);
                    used = fallback + "(대신)";
                }
            }
            if (hit == null) {
                if (menuNames == null || menuNames.length == 0) dumpButtons(s, "길게 누른 뒤(공감 칸 못 찾음)", res.screens);
                dismissMenus(s);
                res.error = "공감(" + label + ") 칸을 찾지 못함" + (menuNames != null && menuNames.length > 0
                        && (fallback == null || fallback.isEmpty()) ? " — 비슷한 공감이 없어 누르지 않음" : "");
                return res;
            }
            res.screens.append("고른 공감: ").append(used).append('\n');
            AccessibilityNodeInfo b = hit.isClickable() ? hit : clickable(hit);
            boolean pressed;
            if (picker(s) != null) {
                // 큰 판은 '여러 리액션 선택하기' — 칸을 누르면 골라지기만 하고 위의 [확인]을 눌러야 들어간다(12-04 2.11 실측)
                pressed = pickAndConfirm(s, hit, res.screens);
            } else {
                pressed = b != null && b.performAction(AccessibilityNodeInfo.ACTION_CLICK);
                if (!pressed) pressed = tap(s, rect(hit));
            }
            res.screens.append("공감 칸: ").append(txt(hit)).append('|').append(desc(hit)).append(pressed ? " 누름" : " 못 누름").append('\n');
            if (!pressed) {
                dismissMenus(s);
                res.error = "공감 칸을 누르지 못함";
                return res;
            }
            res.pressedSend = true;
            sleep(1000);
            if (menuOpen(s)) {   // 그래도 메뉴가 남아 있으면 들어갔는지 모른다 — 닫고 '모름'(다시 누르면 취소될 수 있어 재시도 안 함)
                dismissMenus(s);
                res.error = "공감을 눌렀지만 메뉴가 닫히지 않아 들어갔는지 확인 못 함";
                return res;
            }
            res.ok = true;
            return res;
        } catch (Exception e) {
            res.error = "공감 오류: " + e.getClass().getSimpleName() + " " + e.getMessage();
            return res;
        } finally {
            try {
                dismissMenus(s);   // 홈으로 나가도 카톡 안의 메뉴는 남아 다음에 방을 열 때 가린다(12-04 실측)
                s.performGlobalAction(GLOBAL_ACTION_HOME);
            } catch (Exception ignored) {
            }
            if (wl.isHeld()) wl.release();
            busyUntil = 0;
            workEnd = System.currentTimeMillis();
        }
    }

    private static final String NL = "\n";

    /** 빠른 줄 공감 칸 이름(폴드 실측). 말풍선 밑 공감 표시는 '따봉 아이콘, 1개'처럼 붙어 같지 않다. */
    private static final String[] QUICK = {"손하트", "엄지척", "하트", "따봉", "확인", "웃음", "놀라움", "슬픔"};

    /** 말풍선 밑에 붙은 공감 표시('리액션 메뉴'·'리액션 조회 열기'·'… 아이콘, 1개') — 떠 있는 메뉴가 아니다. */
    private static boolean bubbleBadge(AccessibilityNodeInfo n) {
        String d = desc(n);
        return idIs(n, "reaction_add_view") || d.contains("아이콘") || d.startsWith("내가 누른 리액션");
    }

    /** 공감 빠른 줄이나 리액션 메뉴 판('리액션 추천, …' 버튼)이 떠 있는지.
     *  말풍선마다 붙는 '리액션 메뉴' 칸(reaction_add_view)은 세지 않는다 — 이걸 메뉴로 알고 뒤로를 눌러 방에서 나가던 것(12-04 2.10). */
    private static boolean menuOpen(KakaoClicker s) {
        for (AccessibilityNodeInfo root : kakaoRoots(s))
            for (AccessibilityNodeInfo n : all(root)) {
                if (bubbleBadge(n) || idIs(n, "message")) continue;
                String d = desc(n);
                if (d.startsWith("리액션 추천") || txt(n).startsWith("여러 리액션 선택")) return true;
                if (n.getClassName() == null || !n.getClassName().toString().contains("Button")) continue;
                for (String q : QUICK) if (q.equals(d)) return true;
            }
        return false;
    }

    /** 리액션 메뉴 판('여러 리액션 선택하기' 글이 있는 창). 없으면 null. */
    private static AccessibilityNodeInfo picker(KakaoClicker s) {
        for (AccessibilityNodeInfo root : kakaoRoots(s))
            for (AccessibilityNodeInfo n : all(root))
                if (txt(n).startsWith("여러 리액션 선택") && !idIs(n, "message")) return root;
        return null;
    }

    /** 판 위쪽의 [확인](글자 '확인', 설명 없음 — 빠른 줄 '확인' 공감 칸은 설명이 '확인'이라 다르다). */
    private static AccessibilityNodeInfo pickerConfirm(AccessibilityNodeInfo root) {
        if (root == null) return null;
        for (AccessibilityNodeInfo n : all(root)) {
            if (idIs(n, "container_reaction") || idIs(n, "chip_search_tag") || idIs(n, "message")) continue;
            if ("확인".equals(txt(n)) && desc(n).isEmpty()) return n.isClickable() ? n : clickable(n);
        }
        return null;
    }

    /** 판 위쪽에 골라 둔 공감 수(골라 둔 것마다 '삭제' 칸이 붙는다). */
    private static int picked(AccessibilityNodeInfo root) {
        int c = 0;
        if (root != null) for (AccessibilityNodeInfo n : all(root)) if ("삭제".equals(desc(n))) c++;
        return c;
    }

    /** 판 위쪽 모습(공감 칸·추천 칸은 빼고) — 판이 생각과 다를 때 원인 보기용. 채팅 글은 이 창에 없다. */
    private static void pickerTop(AccessibilityNodeInfo root, String why, StringBuilder out) {
        out.append("== 판 위쪽(").append(why).append(")").append(NL);
        if (root == null) return;
        int lines = 0;
        for (AccessibilityNodeInfo n : all(root)) {
            if (idIs(n, "container_reaction") || idIs(n, "emoticon_view") || idIs(n, "chip_search_tag") || idIs(n, "message")) continue;
            String t = txt(n), d = desc(n);
            if (t.isEmpty() && d.isEmpty()) continue;
            String cls = n.getClassName() == null ? "" : n.getClassName().toString();
            out.append(cls.substring(cls.lastIndexOf('.') + 1)).append('|').append(t.length() > 20 ? "" : t).append('|')
                    .append(d.length() > 20 ? "" : d).append(n.isEnabled() ? "" : "|꺼짐").append(n.isChecked() ? "|켜짐" : "")
                    .append(NL);
            if (++lines >= 25) return;
        }
    }

    /** 판에서 칸을 골라(골라졌는지 '삭제' 칸 수로 확인) [확인]을 누른다. 한 번 골라졌으면 다시 누르지 않는다 — 다시 누르면 빠진다. */
    private static boolean pickAndConfirm(KakaoClicker s, AccessibilityNodeInfo hit, StringBuilder out) {
        String nm = desc(hit).isEmpty() ? txt(hit) : desc(hit);
        int before = picked(picker(s));
        AccessibilityNodeInfo b = hit.isClickable() ? hit : clickable(hit);
        boolean clicked = b != null && b.performAction(AccessibilityNodeInfo.ACTION_CLICK);
        sleep(900);
        if (picked(picker(s)) <= before) {
            out.append("(판 칸이 ").append(clicked ? "버튼 누르기로 골라지지 않아" : "버튼으로 안 눌려").append(" 손가락으로 누름)").append(NL);
            AccessibilityNodeInfo again = findAny(s, new String[]{nm}, false);
            if (again != null) tap(s, rect(again));
            sleep(900);
        }
        AccessibilityNodeInfo root = picker(s);
        if (root == null) {   // 판이 이미 닫혔으면 바로 들어간 것(판이 한 개 고르기로 바뀐 경우)
            out.append("(판이 바로 닫힘)").append(NL);
            return true;
        }
        if (picked(root) <= before) {
            pickerTop(root, nm + " 골라지지 않음", out);
            return false;
        }
        AccessibilityNodeInfo ok = pickerConfirm(root);
        if (ok == null || !ok.isEnabled()) {
            pickerTop(root, "확인 버튼 못 찾음", out);
            return false;
        }
        boolean done = ok.performAction(AccessibilityNodeInfo.ACTION_CLICK) || tap(s, rect(ok));
        out.append("(판에서 ").append(nm).append(" 고르고 [확인] ").append(done ? "누름" : "못 누름").append(")").append(NL);
        return done;
    }

    /** 떠 있는 공감 메뉴를 뒤로로 닫는다(최대 3번). 닫은 횟수. */
    private static int dismissMenus(KakaoClicker s) {
        int n = 0;
        while (n < 3 && menuOpen(s)) {
            s.performGlobalAction(GLOBAL_ACTION_BACK);
            sleep(800);
            n++;
        }
        return n;
    }

    /** 글자가 같은 말풍선 중 가장 아래 것. 우리 봇이 보낸 '[이름] …' 글은 뺀다. */
    private static AccessibilityNodeInfo findBubble(AccessibilityNodeInfo root, String text) {
        if (root == null) return null;
        AccessibilityNodeInfo hit = null;
        int best = Integer.MIN_VALUE;
        for (AccessibilityNodeInfo n : all(root)) {
            if (!idIs(n, "message")) continue;
            String t = txt(n);
            if (RoomReader.looksOurs(t) || !RoomReader.same(text, t)) continue;
            int top = rect(n).top;
            if (top >= best) {
                best = top;
                hit = n;
            }
        }
        return hit;
    }

    private static boolean longPress(KakaoClicker s, AccessibilityNodeInfo n) {
        AccessibilityNodeInfo cur = n;
        for (int i = 0; cur != null && i < 6; i++) {
            if (cur.isLongClickable()) {
                String id = cur.getViewIdResourceName() == null ? "" : cur.getViewIdResourceName();
                if (id.endsWith("/chat_log_recycler_list") || id.endsWith("/list_container")) break;
                if (cur.performAction(AccessibilityNodeInfo.ACTION_LONG_CLICK)) return true;
            }
            cur = cur.getParent();
        }
        return press(s, rect(n), 900);   // 길게 누를 칸이 없으면 손가락처럼 눌러 본다
    }

    private static boolean tap(KakaoClicker s, android.graphics.Rect r) {
        return press(s, r, 80);
    }

    /** 칸 가운데를 ms 동안 누른다(제스처). 끝날 때까지 기다린다. */
    private static boolean press(KakaoClicker s, android.graphics.Rect r, long ms) {
        if (r == null || r.isEmpty()) return false;
        android.graphics.Path p = new android.graphics.Path();
        p.moveTo(r.exactCenterX(), r.exactCenterY());
        android.accessibilityservice.GestureDescription g = new android.accessibilityservice.GestureDescription.Builder()
                .addStroke(new android.accessibilityservice.GestureDescription.StrokeDescription(p, 0, ms)).build();
        final boolean[] done = {false, false};
        boolean sent = s.dispatchGesture(g, new GestureResultCallback() {
            @Override
            public void onCompleted(android.accessibilityservice.GestureDescription d) {
                done[0] = true;
                done[1] = true;
            }

            @Override
            public void onCancelled(android.accessibilityservice.GestureDescription d) {
                done[0] = true;
            }
        }, null);
        if (!sent) return false;
        long start = System.currentTimeMillis();
        while (!done[0] && System.currentTimeMillis() - start < ms + 2000) sleep(100);
        return done[1];
    }

    private static AccessibilityNodeInfo findAny(KakaoClicker s, String[] names, boolean buttonsOnly) {
        for (String n : names) {
            AccessibilityNodeInfo hit = findInWindows(s, n, buttonsOnly);
            if (hit != null) return hit;
        }
        return null;
    }

    /** 카톡 창들의 눌리는 칸 이름만 기록(말풍선 글·프로필 이름은 빼서 거래처 대화가 남지 않게). */
    private static void dumpButtons(KakaoClicker s, String label, StringBuilder out) {
        out.append("== ").append(label).append('\n');
        int lines = 0;
        for (AccessibilityNodeInfo root : kakaoRoots(s)) {
            for (AccessibilityNodeInfo n : all(root)) {
                if (idIs(n, "message") || idIs(n, "profile") || idIs(n, "nickname")) continue;
                String d = desc(n), t = txt(n);
                if (d.isEmpty() || d.length() > 20 || !(n.isClickable() || clickable(n) != null)) continue;
                String cls = n.getClassName() == null ? "" : n.getClassName().toString();
                String vid = n.getViewIdResourceName() == null ? "" : n.getViewIdResourceName();
                out.append(cls.substring(cls.lastIndexOf('.') + 1)).append('|').append(vid.substring(vid.lastIndexOf('/') + 1))
                        .append('|').append(t.length() > 20 ? "" : t)
                        .append('|').append(d).append('\n');
                if (++lines >= 120) return;
            }
        }
    }

    private static List<AccessibilityNodeInfo> kakaoRoots(KakaoClicker s) {
        List<AccessibilityNodeInfo> roots = new ArrayList<>();
        try {
            for (android.view.accessibility.AccessibilityWindowInfo w : s.getWindows()) {
                AccessibilityNodeInfo r = w.getRoot();
                if (r != null && r.getPackageName() != null && KakaoListener.KAKAO.contentEquals(r.getPackageName()))
                    roots.add(0, r);   // 위에 뜬 창부터
            }
        } catch (Exception ignored) {
        }
        if (roots.isEmpty() && s.kakaoRoot() != null) roots.add(s.kakaoRoot());
        return roots;
    }

    private static AccessibilityNodeInfo findInWindows(KakaoClicker s, String name) {
        return findInWindows(s, name, true);
    }

    /** 모든 창(길게 누르면 뜨는 메뉴는 따로 창일 수 있다)에서 글자·설명이 name 인 칸. 말풍선 글은 뺀다. */
    private static AccessibilityNodeInfo findInWindows(KakaoClicker s, String name, boolean buttonsOnly) {
        List<AccessibilityNodeInfo> roots = new ArrayList<>();
        try {
            for (android.view.accessibility.AccessibilityWindowInfo w : s.getWindows()) {
                AccessibilityNodeInfo r = w.getRoot();
                if (r != null && r.getPackageName() != null && KakaoListener.KAKAO.contentEquals(r.getPackageName()))
                    roots.add(0, r);   // 위에 뜬 창부터
            }
        } catch (Exception ignored) {
        }
        if (roots.isEmpty() && s.kakaoRoot() != null) roots.add(s.kakaoRoot());
        for (AccessibilityNodeInfo root : roots) {
            for (AccessibilityNodeInfo n : all(root)) {
                if (idIs(n, "message") || bubbleBadge(n)) continue;   // 다른 말풍선의 공감 표시를 누르면 그 글 공감이 바뀐다
                // 빠른 줄 공감 칸은 버튼이다 — 말풍선·메뉴 글자('확인' 같은)를 잘못 누르지 않게 버튼만.
                // 리액션 메뉴 칸은 모양을 모름 — 눌리는 칸(또는 그 안)이면 된다. 프로필·닉네임은 뺀다.
                if (buttonsOnly && (n.getClassName() == null || !n.getClassName().toString().contains("Button"))) continue;
                if (!buttonsOnly && (idIs(n, "profile") || idIs(n, "nickname") || !(n.isClickable() || clickable(n) != null)))
                    continue;
                String t = txt(n), d = desc(n);
                if (name.equals(t) || name.equals(d) || d.startsWith(name + " ") || d.startsWith(name + ",")) return n;
            }
        }
        return null;
    }

    /** 방 제목 칸이 이 방 이름으로 시작하는지('슬랙 연동 개발 테스트4명'처럼 인원이 붙음). */
    private static boolean titleIs(AccessibilityNodeInfo root, String room) {
        for (AccessibilityNodeInfo n : all(root)) {
            String id = n.getViewIdResourceName();
            if (id != null && id.endsWith("toolbar_default_title_text")) {
                String v = (txt(n).isEmpty() ? desc(n) : txt(n)).trim();
                // '슬랙 연동 개발 테스트4명'처럼 뒤에 인원만 붙는다 — 'A현장2' 같은 다른 방을 잘못 받아들이지 않게
                return v.equals(room) || (v.startsWith(room) && v.substring(room.length()).trim().matches("\\d+\\s*명?"));
            }
        }
        return false;   // 제목 칸이 없으면(채팅 목록 등) 방 화면이 아니다
    }

    /**
     * 파일 말풍선을 눌러 내려받는다 — '신뢰할 수 없는 파일 … 다운로드하시겠습니까?' 창이면 [다운로드].
     * 이미 받은 파일이면 보기 화면이 열린다 → 뒤로(backToRoom). 내려받기는 카톡이 뒤에서 한다.
     */
    private static void downloadFile(KakaoClicker s, Target t, StringBuilder log, String[] why) {
        AccessibilityNodeInfo[] hit = findTarget(s, t, why);
        if (hit == null) return;                          // shareOut 이 같은 까닭으로 실패한다
        AccessibilityNodeInfo b = hit[1].isClickable() ? hit[1] : clickable(hit[0]);
        String bid = b == null || b.getViewIdResourceName() == null ? "" : b.getViewIdResourceName();
        if (b == null || bid.endsWith("/list_container") || !b.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
            log.append("(파일 말풍선 못 누름 — 받지 않고 바로 공유 시도)\n");
            return;
        }
        sleep(2500);
        AccessibilityNodeInfo root = s.getRootInActiveWindow();
        AccessibilityNodeInfo dl = null;
        if (root != null) for (AccessibilityNodeInfo n : all(root)) if ("다운로드".equals(txt(n)) && n.isClickable()) dl = n;
        if (dl != null && dl.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
            log.append("(다운로드 누름)\n");
            sleep(6000);
        }
        backToRoom(s, log);
    }

    /** 지금 읽는 방(backToRoom 이 다른 방에 머무르지 않게). */
    private static volatile String curRoom = "";
    private static volatile android.app.PendingIntent curOpen = null;   // 방을 다시 열 때 쓰는 알림의 '방 열기'

    /** 방 화면(이 방)이 아니면(뷰어·창·공유 시트·다른 방) 뒤로를 눌러 돌아온다(최대 3번). */
    private static void backToRoom(KakaoClicker s, StringBuilder out) {
        for (int i = 0; i < 3; i++) {
            AccessibilityNodeInfo r = s.kakaoRoot();
            if (r != null && hasId(r, "chat_log_recycler_list") && titleIs(r, curRoom)) return;
            AccessibilityNodeInfo now = s.getRootInActiveWindow();
            String pkg = now == null || now.getPackageName() == null ? "" : now.getPackageName().toString();
            // 카톡 공유 창을 닫으면 방까지 닫혀 홈 화면으로 나간다(12-04 실측) — 홈에서 더 누르지 않고 방을 다시 연다
            if (pkg.contains("launcher")) {
                out.append("(홈 화면으로 나감 — 방 다시 열기)\n");
                break;
            }
            out.append("(방 아님 package=").append(pkg).append(" — 뒤로)\n");
            s.performGlobalAction(GLOBAL_ACTION_BACK);
            sleep(1500);
        }
        AccessibilityNodeInfo r = s.kakaoRoot();
        if (r != null && hasId(r, "chat_log_recycler_list") && titleIs(r, curRoom)) return;
        if (curOpen == null) return;
        boolean ok = openRoom(s, curOpen, curRoom);
        out.append(ok ? "(방 다시 엶)\n" : "(방 다시 열기 실패)\n");
        if (ok) sleep(700);   // 말풍선이 다 그려지게
    }

    private static String activePkg(KakaoClicker s) {
        try {
            AccessibilityNodeInfo now = s.getRootInActiveWindow();
            return now == null || now.getPackageName() == null ? "없음" : now.getPackageName().toString();
        } catch (Exception e) {
            return "?";
        }
    }

    /** 알림의 '방 열기'로 방을 연다(8초 안에 방 제목이 보이면 true). 알림 열기를 다시 쓸 수 없으면 false. */
    private static boolean openRoom(KakaoClicker s, android.app.PendingIntent open, String room) {
        try {
            android.app.ActivityOptions o = android.app.ActivityOptions.makeBasic();
            if (android.os.Build.VERSION.SDK_INT >= 34)
                o.setPendingIntentBackgroundActivityStartMode(
                        android.app.ActivityOptions.MODE_BACKGROUND_ACTIVITY_START_ALLOWED);
            open.send(s, 0, null, null, null, null, o.toBundle());
        } catch (Exception e) {
            return false;
        }
        long start = System.currentTimeMillis();
        while (System.currentTimeMillis() - start < 8_000) {
            sleep(600);
            AccessibilityNodeInfo root = s.kakaoRoot();
            if (root != null && titleIs(root, room) && hasId(root, "chat_log_recycler_list")) return true;
        }
        return false;
    }

    private static boolean hasId(AccessibilityNodeInfo root, String idTail) {
        for (AccessibilityNodeInfo n : all(root)) {
            String id = n.getViewIdResourceName();
            if (id != null && id.endsWith("/" + idTail)) return true;
        }
        return false;
    }

    private static boolean idIs(AccessibilityNodeInfo n, String tail) {
        String id = n.getViewIdResourceName();
        return id != null && id.endsWith("/" + tail);
    }

    private static android.graphics.Rect rect(AccessibilityNodeInfo n) {
        android.graphics.Rect r = new android.graphics.Rect();
        n.getBoundsInScreen(r);
        return r;
    }

    /** 남이 보낸(왼쪽) 사진 묶음 수 — 꺼내는 사이 새 묶음이 왔는지 보려고. */
    private static int countLeftBundles(KakaoClicker s, AccessibilityNodeInfo root) {
        if (root == null) return -1;
        int half = s.getResources().getDisplayMetrics().widthPixels / 2;
        int n = 0;
        for (AccessibilityNodeInfo x : all(root))
            if ((idIs(x, "rcv") || onePhoto(x)) && rect(x).left < half) n++;   // 묶음 + 사진 한 장 말풍선
        return n;
    }

    /** 사진 한 장 말풍선의 그림 칸(id image). 묶음(rcv) 안의 그림은 아니다. */
    private static boolean onePhoto(AccessibilityNodeInfo n) {
        if (!idIs(n, "image")) return false;
        AccessibilityNodeInfo p = n.getParent();
        for (int i = 0; p != null && i < 8; i++, p = p.getParent()) {
            if (idIs(p, "rcv")) return false;
            if (idIs(p, "chat_log_recycler_list")) break;
        }
        return true;
    }

    /**
     * 알림의 파일 이름(전체)과 말풍선에 보이는 이름이 같은 파일인지. 카톡은 긴 이름을 가운데를 줄여
     * '롯데홈쇼핑 냉난방 … 보수…인용).pdf' 처럼 보여 주므로, '…' 앞뒤가 전체 이름의 앞·끝과 맞으면 같다고 본다.
     */
    static boolean sameFileName(String full, String shown) {
        if (full == null || shown == null) return false;
        full = full.trim();
        shown = shown.trim();
        if (full.equals(shown)) return true;
        String mark = shown.contains("…") ? "…" : shown.contains("...") ? "..." : null;
        if (mark == null) return false;
        int i = shown.indexOf(mark);
        String head = shown.substring(0, i).trim();
        String tail = shown.substring(i + mark.length()).trim();
        if (head.length() < 4 || tail.length() < 4) return false;   // 너무 짧게 남으면 다른 파일과 헷갈림
        return head.length() + tail.length() < full.length() && full.startsWith(head) && full.endsWith(tail);
    }

    /**
     * 꺼낼 말풍선 {글 칸(파일 이름·묶음 칸), 말풍선 칸}. 보낸 사람(프로필·이름 칸으로 따라감)이 같고
     * 왼쪽(남이 보낸 것)에 있는 것 중 아래에서 fromBottom 번째. 못 찾으면 null.
     */
    private static AccessibilityNodeInfo[] findTarget(KakaoClicker s, Target t, String[] why) {
        AccessibilityNodeInfo root = s.kakaoRoot();
        if (root == null || !titleIs(root, curRoom)) {
            why[0] = "카톡 방 화면이 아님";
            return null;
        }
        boolean file = "file".equals(t.kind);
        int half = s.getResources().getDisplayMetrics().widthPixels / 2;
        String cur = "";
        List<AccessibilityNodeInfo> hits = new ArrayList<>();
        for (AccessibilityNodeInfo n : all(root)) {
            if (idIs(n, "profile")) {
                String d = desc(n);
                if (d.endsWith(" 님의 프로필 보기")) cur = d.substring(0, d.length() - " 님의 프로필 보기".length());
                continue;
            }
            if (idIs(n, "nickname")) {
                if (!txt(n).isEmpty()) cur = txt(n);
                continue;
            }
            boolean kind = file ? idIs(n, "message") && sameFileName(t.name, txt(n))
                    : "photo".equals(t.kind) ? onePhoto(n) : idIs(n, "rcv");
            if (!kind || rect(n).left >= half) continue;
            if (!t.sender.isEmpty() && !t.sender.equals(cur)) continue;
            hits.add(n);
        }
        if (hits.size() <= t.fromBottom) {
            why[0] = "방 화면에서 그 말풍선을 찾지 못함";
            return null;
        }
        AccessibilityNodeInfo hit = hits.get(hits.size() - 1 - t.fromBottom);
        AccessibilityNodeInfo bubble = hit;
        for (AccessibilityNodeInfo p = hit; p != null; p = p.getParent()) {
            if (idIs(p, "bubble")) {
                bubble = p;
                break;
            }
            if (idIs(p, "chat_log_recycler_list")) break;
        }
        return new AccessibilityNodeInfo[]{hit, bubble};
    }

    /**
     * 말풍선 옆 [공유] → (파일이면 확인 창 [공유]) → 카톡 공유 시트 [더보기] → 폰 공유 화면 '카톡 연결'
     * → ShareIn 이 받은 파일 목록 {path, name, mime, size}. 못 받으면 null 이고 why[0] 에 까닭.
     * 카톡 공유 시트의 방 고르기·보내기는 절대 누르지 않는다(거래처 방으로 잘못 보내지 않게).
     */
    private static List<String[]> shareOut(KakaoClicker s, Target t, StringBuilder log, String[] why) {
        try {
            return shareOutInner(s, t, log, why);
        } finally {
            backToRoom(s, log);
        }
    }

    private static List<String[]> shareOutInner(KakaoClicker s, Target t, StringBuilder log, String[] why) {
        AccessibilityNodeInfo[] hit = findTarget(s, t, why);
        if (hit == null) return null;
        // [공유]는 그 말풍선 오른쪽, 말풍선 높이 안에 있는 것만 — 이어 보낸 다른 말풍선·봇 말풍선의 [공유]를 누르지 않게
        android.graphics.Rect bb = rect(hit[1]);
        AccessibilityNodeInfo fw = null;
        AccessibilityNodeInfo root = s.kakaoRoot();
        if (root != null) for (AccessibilityNodeInfo n : all(root)) {
            if (!idIs(n, "chat_forward")) continue;
            android.graphics.Rect r = rect(n);
            if (r.left >= bb.right - 10 && r.centerY() >= bb.top - 20 && r.centerY() <= bb.bottom + 20) {
                fw = n;
                break;
            }
        }
        AccessibilityNodeInfo b = fw == null ? null : clickable(fw);
        if (b == null || !b.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
            why[0] = "말풍선 옆 [공유]를 누르지 못함";
            return null;
        }
        sleep(1500);
        // 파일은 '친구가 아닌 사용자가 보낸 파일은 … 공유하시겠습니까?' 창이 먼저 뜬다 → [공유]
        AccessibilityNodeInfo w = s.getRootInActiveWindow();
        AccessibilityNodeInfo ok = w == null ? null : findButton(w, "공유");
        if (ok != null && ok.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
            log.append("(확인 창 [공유])\n");
            sleep(1500);
            w = s.getRootInActiveWindow();
        }
        // 카톡 공유 시트 아래 [더보기] → 폰 공유 화면 (카톡 화면에서만 — 다른 앱 화면의 '더보기'는 누르지 않음)
        boolean kakao = w != null && w.getPackageName() != null && KakaoListener.KAKAO.contentEquals(w.getPackageName());
        AccessibilityNodeInfo more = !kakao ? null : findLabel(w, "더보기");
        AccessibilityNodeInfo mb = more == null ? null : (more.isClickable() ? more : clickable(more));
        if (mb == null || !mb.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
            why[0] = "카톡 공유 창의 [더보기]를 찾지 못함";
            return null;
        }
        sleep(2500);
        AccessibilityNodeInfo me = findInChooser(s, log);
        AccessibilityNodeInfo meb = me == null ? null : (me.isClickable() ? me : clickable(me));
        if (meb == null) {
            why[0] = "폰 공유 화면에서 '카톡 연결'을 찾지 못함";
            return null;
        }
        ShareInbox.expect(30_000);
        if (!meb.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
            ShareInbox.await(0);
            why[0] = "'카톡 연결'을 누르지 못함";
            return null;
        }
        List<String[]> got = ShareInbox.await(25_000);
        log.append("(받음: ").append(ShareInbox.info().replace('\n', ' ')).append(")\n");
        if (got == null || got.isEmpty()) {
            why[0] = got == null ? "봇 앱이 25초 안에 파일을 받지 못함" : "받은 파일이 없음(" + ShareInbox.info().trim() + ")";
            return null;
        }
        for (String[] g : got) log.append(g[1]).append(" | ").append(g[2]).append(" | ").append(g[3]).append(" bytes\n");
        return got;
    }

    /**
     * 폰 공유 화면(삼성)에서 '카톡 연결' 칸. 앱 줄은 자주 쓴 앱 9개 + [더보기]만 보여서
     * 처음엔 [더보기] 안 전체 목록에 있다(1.5·1.6 실측). 한 번 쓰면 앞줄로 올라온다.
     */
    private static AccessibilityNodeInfo findInChooser(KakaoClicker s, StringBuilder log) {
        AccessibilityNodeInfo w = s.getRootInActiveWindow();
        String pkg = w == null || w.getPackageName() == null ? "" : w.getPackageName().toString();
        // 폰 공유 화면이 안 떴으면(카톡 공유 창 그대로) 아무것도 누르거나 넘기지 않는다
        if (!pkg.equals("com.android.intentresolver") && !pkg.equals("android")) {
            log.append("(폰 공유 화면이 아님 package=").append(pkg).append(")\n");
            return null;
        }
        AccessibilityNodeInfo me = findLabel(w, "카톡 연결");
        if (me != null) return me;
        AccessibilityNodeInfo all = findLabel(w, "더보기");
        AccessibilityNodeInfo ab = all == null ? null : (all.isClickable() ? all : clickable(all));
        for (int i = 0; ab == null && i < 4; i++) {          // 앱 줄 끝에 있으니 넘겨서 찾는다
            if (!scrollOnce(w, true)) break;
            sleep(700);
            w = s.getRootInActiveWindow();
            all = w == null ? null : findLabel(w, "더보기");
            ab = all == null ? null : (all.isClickable() ? all : clickable(all));
        }
        if (ab == null || !ab.performAction(AccessibilityNodeInfo.ACTION_CLICK)) {
            log.append("(폰 공유 화면 앱 줄 [더보기] 못 누름)\n");
            return null;
        }
        log.append("(앱 전체 목록 열기)\n");
        sleep(2000);
        w = s.getRootInActiveWindow();
        me = w == null ? null : findLabel(w, "카톡 연결");
        for (int i = 0; me == null && w != null && i < 12; i++) {
            if (!scrollOnce(w, false)) break;
            sleep(700);
            w = s.getRootInActiveWindow();
            me = w == null ? null : findLabel(w, "카톡 연결");
        }
        return me;
    }

    /** 공유 화면을 한 번 넘긴다. rowsOnly = 앱 줄(sem_chooser_row_recycler_view)만. */
    private static boolean scrollOnce(AccessibilityNodeInfo w, boolean rowsOnly) {
        for (AccessibilityNodeInfo row : scrollTargets(w)) {
            String id = row.getViewIdResourceName();
            if (rowsOnly && (id == null || !id.endsWith("/sem_chooser_row_recycler_view"))) continue;
            if (row.performAction(AccessibilityNodeInfo.ACTION_SCROLL_FORWARD)) return true;
        }
        return false;
    }

    /** 공유 화면에서 넘길 칸 순서 — 앱 줄(sem_chooser_row_recycler_view, 아래 것부터) 먼저, 그다음 나머지(아래 것부터). */
    private static List<AccessibilityNodeInfo> scrollTargets(AccessibilityNodeInfo root) {
        List<AccessibilityNodeInfo> rows = new java.util.ArrayList<>(), rest = new java.util.ArrayList<>();
        for (AccessibilityNodeInfo n : all(root)) {
            if (!n.isScrollable()) continue;
            String id = n.getViewIdResourceName();
            if (id != null && id.endsWith("/sem_chooser_row_recycler_view")) rows.add(0, n);
            else rest.add(0, n);
        }
        rows.addAll(rest);
        return rows;
    }

    private static AccessibilityNodeInfo findButton(AccessibilityNodeInfo root, String label) {
        for (AccessibilityNodeInfo n : all(root)) {
            String cls = n.getClassName() == null ? "" : n.getClassName().toString();
            if (cls.contains("Button") && label.equals(txt(n)) && n.isEnabled()) return n;
        }
        return null;
    }

    /** 글자나 설명이 정확히 label 인 칸(마지막 것). */
    private static AccessibilityNodeInfo findLabel(AccessibilityNodeInfo root, String label) {
        AccessibilityNodeInfo hit = null;
        for (AccessibilityNodeInfo n : all(root)) if (label.equals(txt(n)) || label.equals(desc(n))) hit = n;
        return hit;
    }

    private static String tapAndDumpNoBack(KakaoClicker s, String idTail, String text) {
        AccessibilityNodeInfo root = s.kakaoRoot();
        if (root == null) return "(카톡 화면 아님)";
        AccessibilityNodeInfo hit = null;
        for (AccessibilityNodeInfo n : all(root)) {
            String id = n.getViewIdResourceName();
            if (id == null || !id.endsWith("/" + idTail)) continue;
            if (text == null || text.equals(txt(n))) hit = n;
        }
        if (hit == null) return "(누를 칸 없음)";
        // 묶음(rcv)은 그 자체가 눌리는 칸이 아니다 — 첫 사진 칸을 누른다
        if ("rcv".equals(idTail) && hit.getChildCount() > 0 && hit.getChild(0) != null) hit = hit.getChild(0);
        AccessibilityNodeInfo b = hit.isClickable() ? hit : clickable(hit);
        if (b == null) return "(누를 칸 없음 — 눌리는 칸이 아님)";
        String bid = b.getViewIdResourceName() == null ? "" : b.getViewIdResourceName();
        if (bid.endsWith("/list_container")) return "(대화 목록 전체가 잡혀 누르지 않음)";
        if (!b.performAction(AccessibilityNodeInfo.ACTION_CLICK)) return "(누르기 실패)";
        sleep(2500);
        AccessibilityNodeInfo after = s.getRootInActiveWindow();
        String pkg = after == null || after.getPackageName() == null ? "" : after.getPackageName().toString();
        return "누른 칸=" + bid + " package=" + pkg + "\n" + screenText(after, null);
    }

    private static String screenText(AccessibilityNodeInfo root, List<String[]> into) {
        if (root == null) return "(화면 없음)";
        StringBuilder out = new StringBuilder();
        int lines = 0;
        for (AccessibilityNodeInfo n : all(root)) {
            String t = txt(n), d = desc(n);
            String vid = n.getViewIdResourceName();
            // 글자 없는 칸도 id 가 있으면 남긴다(묶음 사진 말풍선은 글자가 없다 — 12-04 조사)
            if (t.isEmpty() && d.isEmpty() && (vid == null || into != null)) continue;
            android.graphics.Rect r = new android.graphics.Rect();
            n.getBoundsInScreen(r);
            String cls = n.getClassName() == null ? "" : n.getClassName().toString();
            cls = cls.substring(cls.lastIndexOf('.') + 1);
            String id = n.getViewIdResourceName() == null ? "" : n.getViewIdResourceName();
            id = id.substring(id.lastIndexOf('/') + 1);
            if (into != null) into.add(new String[]{String.valueOf(r.top), id, t, d});
            out.append(r.top).append(',').append(r.left).append('|').append(cls).append('|').append(id).append('|')
                    .append(t.length() > 80 ? t.substring(0, 80) : t).append('|')
                    .append(d.length() > 80 ? d.substring(0, 80) : d)
                    .append(n.isClickable() ? "|클릭" : "").append(n.isLongClickable() ? "|길게" : "").append('\n');
            if (++lines >= 300) break;
        }
        return out.toString();
    }

    private AccessibilityNodeInfo kakaoRoot() {
        AccessibilityNodeInfo r = getRootInActiveWindow();
        if (r == null || r.getPackageName() == null) return null;
        return KakaoListener.KAKAO.contentEquals(r.getPackageName()) ? r : null;
    }

    private static List<AccessibilityNodeInfo> all(AccessibilityNodeInfo root) {
        List<AccessibilityNodeInfo> out = new ArrayList<>();
        walk(root, out, 0);
        return out;
    }

    private static void walk(AccessibilityNodeInfo n, List<AccessibilityNodeInfo> out, int depth) {
        if (n == null || depth > 40 || out.size() > 600) return;
        out.add(n);
        for (int i = 0; i < n.getChildCount(); i++) walk(n.getChild(i), out, depth + 1);
    }

    private static String txt(AccessibilityNodeInfo n) {
        return n.getText() == null ? "" : n.getText().toString().trim();
    }

    private static String desc(AccessibilityNodeInfo n) {
        return n.getContentDescription() == null ? "" : n.getContentDescription().toString().trim();
    }

    /** 글자가 방 이름과 똑같은 칸(편집 칸 제외 — 검색어로 넣은 글자를 방으로 착각하지 않게). */
    private static AccessibilityNodeInfo findExact(AccessibilityNodeInfo root, String room) {
        for (AccessibilityNodeInfo n : all(root)) {
            if (n.isEditable() || (n.getClassName() != null && n.getClassName().toString().contains("EditText")))
                continue;
            if (room.equals(txt(n))) return n;
        }
        return null;
    }

    private static AccessibilityNodeInfo findEdit(AccessibilityNodeInfo root) {
        for (AccessibilityNodeInfo n : all(root)) {
            if (n.isEditable() || (n.getClassName() != null && n.getClassName().toString().contains("EditText")))
                return n;
        }
        return null;
    }

    private static AccessibilityNodeInfo findCheckable(AccessibilityNodeInfo row) {
        for (AccessibilityNodeInfo n : all(row)) if (n.isCheckable()) return n;
        return null;
    }

    private static AccessibilityNodeInfo findConfirm(AccessibilityNodeInfo root, boolean allowDesc) {
        List<AccessibilityNodeInfo> ns = all(root);
        for (String want : CONFIRM) {
            for (AccessibilityNodeInfo n : ns) {
                if (n.isEditable()) continue;
                // 카톡 공유 화면 버튼은 '1 보내기'(고른 방 수 + 보내기) — 앞 숫자는 떼고 비교 (12-04 폴드 확인)
                String t = txt(n).replaceFirst("^\\d+\\s*", "");
                if (want.equals(t) || (allowDesc && want.equals(desc(n)))) {
                    // 두 번째부터는 '버튼'만 — 대화방으로 넘어간 뒤 말풍선 글자 '확인'을 누르지 않게
                    boolean isButton = n.getClassName() != null && n.getClassName().toString().contains("Button");
                    if (n.isEnabled() && (allowDesc || isButton)) return n;
                }
            }
        }
        return null;
    }

    private static AccessibilityNodeInfo clickable(AccessibilityNodeInfo n) {
        AccessibilityNodeInfo cur = n;
        for (int i = 0; cur != null && i < 6; i++) {
            if (cur.isClickable()) return cur;
            cur = cur.getParent();
        }
        return null;
    }

    /** 화면 글자 목록 — 실패 원인 찾기용(서버 작업 기록에 남음). */
    static void dump(AccessibilityNodeInfo root, String label, StringBuilder out) {
        out.append("== ").append(label).append('\n');
        if (root == null) {
            out.append("(카톡 화면 아님)\n");
            return;
        }
        int lines = 0;
        for (AccessibilityNodeInfo n : all(root)) {
            String t = txt(n), d = desc(n);
            if (t.isEmpty() && d.isEmpty() && !n.isCheckable()) continue;
            String cls = n.getClassName() == null ? "" : n.getClassName().toString();
            cls = cls.substring(cls.lastIndexOf('.') + 1);
            out.append(cls).append('|').append(t.length() > 40 ? t.substring(0, 40) : t).append('|')
                    .append(d.length() > 40 ? d.substring(0, 40) : d)
                    .append(n.isClickable() ? "|클릭" : "").append(n.isCheckable() ? (n.isChecked() ? "|체크됨" : "|체크칸") : "")
                    .append('\n');
            if (++lines >= 120) break;
        }
        if (out.length() > 18000) out.setLength(18000);
    }

    private static void sleep(long ms) {
        try {
            Thread.sleep(ms);
        } catch (InterruptedException ignored) {
        }
    }
}
