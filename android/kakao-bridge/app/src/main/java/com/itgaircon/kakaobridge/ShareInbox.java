package com.itgaircon.kakaobridge;

import java.util.ArrayList;
import java.util.List;

/** 방 읽기(작업 줄 스레드)와 ShareIn(화면 스레드) 사이 — '지금 공유를 기다림' 표시와 받은 파일 목록. */
final class ShareInbox {
    private static long expectUntil = 0;
    private static List<String[]> got = null;    // {path, name, mime, size}
    private static String info = "";

    private ShareInbox() {}

    static synchronized void expect(long ms) {
        expectUntil = System.currentTimeMillis() + ms;
        got = null;
        info = "";
    }

    static synchronized boolean expecting() {
        return System.currentTimeMillis() < expectUntil && got == null;
    }

    static synchronized void deliver(List<String[]> files, String detail) {
        got = new ArrayList<>(files);
        info = detail;
        ShareInbox.class.notifyAll();
    }

    static synchronized void fail(String detail) {
        got = new ArrayList<>();
        info = detail;
        ShareInbox.class.notifyAll();
    }

    static synchronized void note(String detail) {
        info = info + detail + "\n";
    }

    /** 받을 때까지(최대 ms) 기다린다. 못 받으면 null. */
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
        return got;
    }

    static synchronized String info() {
        return info;
    }
}
