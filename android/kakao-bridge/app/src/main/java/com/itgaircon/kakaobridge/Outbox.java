package com.itgaircon.kakaobridge;

import android.content.Context;
import android.content.SharedPreferences;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.nio.charset.StandardCharsets;
import java.util.Arrays;
import java.util.LinkedHashSet;
import java.util.concurrent.atomic.AtomicInteger;

/**
 * 서버로 보낼 글 줄(파일 하나 = 글 하나). 서버가 200 을 줄 때만 지운다.
 * 파일 이름 = 받은시각ms_순번.json → 이름순 = 받은 순서. 폰을 다시 켜도 남는다.
 */
final class Outbox {
    private static final AtomicInteger SEQ = new AtomicInteger();
    private static final int RECENT_MAX = 500;

    private Outbox() {}

    static File dir(Context c) {
        File d = new File(c.getFilesDir(), "outbox");
        if (!d.exists()) d.mkdirs();
        return d;
    }

    static synchronized void add(Context c, JSONObject item) throws Exception {
        String name = System.currentTimeMillis() + "_" + String.format("%05d", SEQ.incrementAndGet() % 100000) + ".json";
        File tmp = new File(dir(c), name + ".tmp");
        try (FileOutputStream out = new FileOutputStream(tmp)) {
            out.write(item.toString().getBytes(StandardCharsets.UTF_8));
            out.getFD().sync();
        }
        if (!tmp.renameTo(new File(dir(c), name))) throw new IllegalStateException("outbox rename 실패");
    }

    static File[] list(Context c) {
        File[] fs = dir(c).listFiles((d, n) -> n.endsWith(".json"));
        if (fs == null) return new File[0];
        Arrays.sort(fs, (a, b) -> a.getName().compareTo(b.getName()));
        return fs;
    }

    static JSONObject read(File f) throws Exception {
        byte[] buf = new byte[(int) f.length()];
        try (FileInputStream in = new FileInputStream(f)) {
            int off = 0;
            while (off < buf.length) {
                int n = in.read(buf, off, buf.length - off);
                if (n < 0) break;
                off += n;
            }
        }
        return new JSONObject(new String(buf, StandardCharsets.UTF_8));
    }

    static void write(File f, JSONObject item) throws Exception {
        File tmp = new File(f.getPath() + ".tmp");
        try (FileOutputStream out = new FileOutputStream(tmp)) {
            out.write(item.toString().getBytes(StandardCharsets.UTF_8));
        }
        if (!tmp.renameTo(f)) throw new IllegalStateException("outbox rewrite 실패");
    }

    static int count(Context c) {
        return list(c).length;
    }

    /** 가장 오래 기다린 글의 받은 시각(ms), 없으면 0. */
    static long oldestMs(Context c) {
        File[] fs = list(c);
        if (fs.length == 0) return 0;
        try {
            return Long.parseLong(fs[0].getName().split("_")[0]);
        } catch (Exception e) {
            return 0;
        }
    }

    static synchronized boolean seen(Context c, String key) {
        try {
            JSONArray arr = new JSONArray(c.getSharedPreferences("seen", Context.MODE_PRIVATE).getString("keys", "[]"));
            for (int i = 0; i < arr.length(); i++) if (key.equals(arr.getString(i))) return true;
        } catch (Exception ignored) {
        }
        return false;
    }

    /** 같은 알림이 다시 떠도(알림 갱신·묶음) 같은 글을 두 번 줄 세우지 않게 최근 500건 기억. */
    static synchronized boolean markSeen(Context c, String key) {
        SharedPreferences p = c.getSharedPreferences("seen", Context.MODE_PRIVATE);
        LinkedHashSet<String> set = new LinkedHashSet<>();
        try {
            JSONArray arr = new JSONArray(p.getString("keys", "[]"));
            for (int i = 0; i < arr.length(); i++) set.add(arr.getString(i));
        } catch (Exception ignored) {
        }
        if (set.contains(key)) return false;
        set.add(key);
        while (set.size() > RECENT_MAX) set.remove(set.iterator().next());
        p.edit().putString("keys", new JSONArray(set).toString()).apply();
        return true;
    }
}
