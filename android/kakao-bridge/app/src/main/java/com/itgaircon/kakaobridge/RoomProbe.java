package com.itgaircon.kakaobridge;

import android.app.PendingIntent;
import android.content.Context;

import org.json.JSONObject;

/**
 * 3단계 조사(0.9): 시험방에 글이 오면 잠시 뒤 봇 폰이 그 카톡방을 열어 화면 글자를 서버에 남긴다.
 * 묶음 사진·파일·답장 말풍선이 화면에서 어떻게 보이는지 알아야 '저장·원래 글 읽기'를 만들 수 있다.
 * 거래처 방은 열지 않는다(읽음 표시·대화 내용) — 시험방만.
 */
final class RoomProbe {
    static final String TEST_ROOM = "슬랙 연동 개발 테스트";
    private static final long SETTLE_MS = 4_000;     // 글이 연달아 오면 마지막 글 4초 뒤 한 번만
    private static final long MIN_GAP_MS = 20_000;

    private static PendingIntent pending;
    private static String why = "";
    private static long dueAt = 0, lastRun = 0;

    private RoomProbe() {}

    static synchronized void request(String room, PendingIntent open, String text) {
        if (!TEST_ROOM.equals(room) || open == null) return;
        pending = open;
        why = text.length() > 100 ? text.substring(0, 100) : text;
        dueAt = System.currentTimeMillis() + SETTLE_MS;
    }

    /** 보내기 작업 줄(OutSender 한 줄)에서 부른다 — 화면을 쓰는 일이 겹치지 않게. */
    static void runPending(Context c) {
        PendingIntent pi;
        String w;
        synchronized (RoomProbe.class) {
            long now = System.currentTimeMillis();
            if (pending == null || now < dueAt || now - lastRun < MIN_GAP_MS) return;
            pi = pending;
            w = why;
            pending = null;
            lastRun = now;
        }
        String screen = KakaoClicker.readRoom(c, pi, TEST_ROOM);
        try {
            JSONObject body = new JSONObject();
            body.put("token", BuildConfig.TOKEN);
            body.put("room", TEST_ROOM);
            body.put("why", w);
            body.put("screen", screen);
            OutSender.postJsonPublic("/kakao/probe/screen", body);
        } catch (Exception ignored) {
        }
    }
}
