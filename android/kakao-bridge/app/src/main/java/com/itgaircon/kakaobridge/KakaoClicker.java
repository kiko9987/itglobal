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
        }
    }

    /** 알림의 '열기'로 카톡방을 열고 화면 글자(위치 포함)를 돌려준다 — 3단계 조사용. 끝나면 홈으로. */
    static String readRoom(Context c, android.app.PendingIntent open, String room) {
        StringBuilder out = new StringBuilder();
        KakaoClicker s = instance;
        if (s == null) return "접근성(카톡 연결)이 꺼져 있음";
        PowerManager pm = (PowerManager) c.getSystemService(Context.POWER_SERVICE);
        @SuppressWarnings("deprecation")
        PowerManager.WakeLock wl = pm.newWakeLock(PowerManager.SCREEN_BRIGHT_WAKE_LOCK
                | PowerManager.ACQUIRE_CAUSES_WAKEUP, "kakaobridge:read");
        wl.acquire(30_000);
        try {
            sleep(800);
            KeyguardManager km = (KeyguardManager) c.getSystemService(Context.KEYGUARD_SERVICE);
            if (km != null && km.isKeyguardLocked()) return "화면 잠금이 걸려 있음";
            android.app.ActivityOptions o = android.app.ActivityOptions.makeBasic();
            if (android.os.Build.VERSION.SDK_INT >= 34)
                o.setPendingIntentBackgroundActivityStartMode(
                        android.app.ActivityOptions.MODE_BACKGROUND_ACTIVITY_START_ALLOWED);
            open.send(s, 0, null, null, null, null, o.toBundle());
            AccessibilityNodeInfo root = null;
            long start = System.currentTimeMillis();
            while (System.currentTimeMillis() - start < 8_000) {
                sleep(700);
                root = s.kakaoRoot();
                if (root != null && findExact(root, room) != null) break;
            }
            sleep(800);   // 말풍선·미리보기가 다 그려지게
            root = s.kakaoRoot();
            if (root == null) return "카톡 화면이 열리지 않음";
            int lines = 0;
            for (AccessibilityNodeInfo n : all(root)) {
                String t = txt(n), d = desc(n);
                if (t.isEmpty() && d.isEmpty()) continue;
                android.graphics.Rect r = new android.graphics.Rect();
                n.getBoundsInScreen(r);
                String cls = n.getClassName() == null ? "" : n.getClassName().toString();
                cls = cls.substring(cls.lastIndexOf('.') + 1);
                String id = n.getViewIdResourceName() == null ? "" : n.getViewIdResourceName();
                id = id.substring(id.lastIndexOf('/') + 1);
                out.append(r.top).append(',').append(r.left).append('|').append(cls).append('|').append(id).append('|')
                        .append(t.length() > 80 ? t.substring(0, 80) : t).append('|')
                        .append(d.length() > 80 ? d.substring(0, 80) : d)
                        .append(n.isClickable() ? "|클릭" : "").append(n.isLongClickable() ? "|길게" : "").append('\n');
                if (++lines >= 300) break;
            }
            return out.toString();
        } catch (Exception e) {
            return out + "\n오류: " + e.getClass().getSimpleName() + " " + e.getMessage();
        } finally {
            try {
                s.performGlobalAction(GLOBAL_ACTION_HOME);
            } catch (Exception ignored) {
            }
            if (wl.isHeld()) wl.release();
        }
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
