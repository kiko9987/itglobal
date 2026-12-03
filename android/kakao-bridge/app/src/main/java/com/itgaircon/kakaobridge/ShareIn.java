package com.itgaircon.kakaobridge;

import android.app.Activity;
import android.content.Intent;
import android.database.Cursor;
import android.net.Uri;
import android.os.Bundle;
import android.provider.OpenableColumns;

import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.List;

/**
 * 카톡 [공유] → 더보기 → '카톡 연결'로 넘겨받는 곳(3단계: 묶음 사진·파일 꺼내기).
 * 봇이 방 읽기 중에 기다리고 있을 때만 받는다(ShareInbox.expecting) — 그 밖에 들어온 공유는 버린다.
 * 화면은 없다(투명) — 파일만 앱 안에 복사하고 바로 닫는다.
 */
public class ShareIn extends Activity {
    static final long MAX_ONE = 50L * 1024 * 1024;
    private int round = -1;

    @Override
    protected void onCreate(Bundle b) {
        super.onCreate(b);
        try {
            round = ShareInbox.begin();
            if (round < 0) ShareInbox.note("기다리지 않을 때 들어온 공유 — 버림");
            else handle(getIntent());
        } catch (Throwable t) {
            ShareInbox.fail(round, "받기 오류: " + t.getClass().getSimpleName());
        }
        finish();
    }

    private void handle(Intent it) {
        List<Uri> uris = new ArrayList<>();
        if (Intent.ACTION_SEND_MULTIPLE.equals(it.getAction())) {
            ArrayList<Uri> l = it.getParcelableArrayListExtra(Intent.EXTRA_STREAM);
            if (l != null) uris.addAll(l);
        } else {
            Uri u = it.getParcelableExtra(Intent.EXTRA_STREAM);
            if (u != null) uris.add(u);
        }
        File dir = new File(new File(getFilesDir(), "sharein"), String.valueOf(System.currentTimeMillis()));
        dir.mkdirs();
        List<String[]> got = new ArrayList<>();   // {path, name, mime, size}
        StringBuilder err = new StringBuilder();
        int i = 0;
        for (Uri u : uris) {
            i++;
            String name = nameOf(u, "file" + i);
            String mime = getContentResolver().getType(u);
            if (mime == null) mime = it.getType() == null ? "application/octet-stream" : it.getType();
            File out = new File(dir, i + "_" + name.replaceAll("[\\\\/:*?\"<>|\\x00-\\x1f]", "_"));
            long n = 0;
            try (InputStream in = getContentResolver().openInputStream(u); OutputStream os = new FileOutputStream(out)) {
                if (in == null) throw new IllegalStateException("빈 스트림");
                byte[] buf = new byte[65536];
                int r;
                while ((r = in.read(buf)) > 0) {
                    os.write(buf, 0, r);
                    n += r;
                    if (n > MAX_ONE) throw new IllegalStateException("50MB 넘음");
                }
                got.add(new String[]{out.getPath(), name, mime, String.valueOf(n)});
            } catch (Exception e) {
                err.append(name).append(": ").append(e.getClass().getSimpleName()).append(' ').append(e.getMessage()).append('\n');
                out.delete();
            }
        }
        String detail = "action=" + it.getAction() + " type=" + it.getType() + " uris=" + uris.size();
        if (!ShareInbox.deliver(round, got, detail, err.toString().trim())) {
            // 지난 회차(기다리던 쪽이 이미 시간 초과로 넘어감) — 다른 글에 붙지 않게 지운다
            for (String[] g : got) new File(g[0]).delete();
            dir.delete();
        }
    }

    private String nameOf(Uri u, String fallback) {
        try (Cursor c = getContentResolver().query(u, new String[]{OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) {
                String s = c.getString(0);
                if (s != null && !s.isEmpty()) return s;
            }
        } catch (Exception ignored) {
        }
        String p = u.getLastPathSegment();
        return p == null || p.isEmpty() ? fallback : p;
    }
}
