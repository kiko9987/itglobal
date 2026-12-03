package com.itgaircon.kakaobridge;

import java.util.ArrayList;
import java.util.List;

/**
 * 방 읽기(작업 줄 스레드)와 ShareIn(화면 스레드) 사이 — '지금 공유를 기다림' 표시와 받은 파일 목록.
 * 회차 번호로 묶는다: 지난 시도(시간 초과)의 파일이 늦게 와도 다음 대상에 붙지 않게(1.7 점검).
 */
final class ShareInbox {
    private static int round = 0;
    private static long expectUntil = 0;
    private static List<String[]> got = null;    // {path, name, mime, size}
    private static String info = "";
    private static String err = "";

    private ShareInbox() {}

    /** 새 회차를 열고 번호를 돌려준다. */
    static synchronized int expect(long ms) {
        round++;
        expectUntil = System.currentTimeMillis() + ms;
        got = null;
        info = "";
        err = "";
        return round;
    }

    /** ShareIn 이 시작할 때 — 지금 기다리는 회차 번호, 기다리지 않으면 -1. */
    static synchronized int begin() {
        return System.currentTimeMillis() < expectUntil && got == null ? round : -1;
    }

    /** 받은 파일을 넘긴다. 이미 지난 회차면 false — 부른 쪽이 복사한 파일을 지운다. */
    static synchronized boolean deliver(int r, List<String[]> files, String detail, String error) {
        if (r != round || got != null) return false;
        got = new ArrayList<>(files);
        info = detail;
        err = error == null ? "" : error;
        ShareInbox.class.notifyAll();
        return true;
    }

    static synchronized void fail(int r, String detail) {
        if (r != round || got != null) return;
        got = new ArrayList<>();
        info = detail;
        ShareInbox.class.notifyAll();
    }

    static synchronized void note(String detail) {
        info = info + detail + "\n";
    }

    /** 받을 때까지(최대 ms) 기다린다. 못 받으면 null — 그 회차는 닫아 늦게 온 파일은 버려지게 한다. */
    static synchronized List<String[]> await(long ms) {
        long end = System.currentTimeMillis() + ms;
        while (got == null) {
            long left = end - System.currentTimeMillis();
            if (left <= 0) break;
            try {
                ShareInbox.class.wait(left);
            } catch (InterruptedException e) {
                break;
            }
        }
        expectUntil = 0;
        if (got == null) round++;
        return got;
    }

    static synchronized String info() {
        return info;
    }

    /** 일부 파일을 복사하지 못했을 때 그 내용(없으면 ""). */
    static synchronized String error() {
        return err;
    }
}
