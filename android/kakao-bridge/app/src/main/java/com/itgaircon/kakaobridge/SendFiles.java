package com.itgaircon.kakaobridge;

import android.content.ContentProvider;
import android.content.ContentValues;
import android.content.Context;
import android.database.Cursor;
import android.database.MatrixCursor;
import android.net.Uri;
import android.os.ParcelFileDescriptor;
import android.provider.OpenableColumns;
import android.webkit.MimeTypeMap;

import java.io.File;
import java.io.FileNotFoundException;

/**
 * 카톡 '공유하기'에 넘길 파일 창구 — 앱 캐시의 send/ 폴더 안 파일만, 읽기만.
 * 주소: content://com.itgaircon.kakaobridge.files/작업id/순번/원래이름
 */
public class SendFiles extends ContentProvider {
    static final String AUTHORITY = "com.itgaircon.kakaobridge.files";

    static File root(Context c) {
        File d = new File(c.getCacheDir(), "send");
        if (!d.exists()) d.mkdirs();
        return d;
    }

    static Uri uriFor(String jobId, int idx, String name) {
        return new Uri.Builder().scheme("content").authority(AUTHORITY)
                .appendPath(jobId).appendPath(String.valueOf(idx)).appendPath(name).build();
    }

    private File fileFor(Uri uri) throws FileNotFoundException {
        if (uri.getPathSegments().size() != 3) throw new FileNotFoundException("bad uri");
        try {
            File base = root(getContext()).getCanonicalFile();
            File f = new File(base, uri.getPathSegments().get(0) + "/" + uri.getPathSegments().get(1) + "/"
                    + uri.getPathSegments().get(2)).getCanonicalFile();
            if (!f.getPath().startsWith(base.getPath() + File.separator) || !f.isFile())
                throw new FileNotFoundException("no file");
            return f;
        } catch (java.io.IOException e) {
            throw new FileNotFoundException(e.getMessage());
        }
    }

    @Override
    public boolean onCreate() {
        return true;
    }

    @Override
    public ParcelFileDescriptor openFile(Uri uri, String mode) throws FileNotFoundException {
        if (mode != null && mode.contains("w")) throw new FileNotFoundException("read only");
        return ParcelFileDescriptor.open(fileFor(uri), ParcelFileDescriptor.MODE_READ_ONLY);
    }

    @Override
    public String getType(Uri uri) {
        String name = uri.getLastPathSegment();
        int dot = name == null ? -1 : name.lastIndexOf('.');
        String t = dot < 0 ? null : MimeTypeMap.getSingleton().getMimeTypeFromExtension(name.substring(dot + 1).toLowerCase());
        return t != null ? t : "application/octet-stream";
    }

    @Override
    public Cursor query(Uri uri, String[] projection, String selection, String[] args, String sort) {
        File f;
        try {
            f = fileFor(uri);
        } catch (FileNotFoundException e) {
            return null;
        }
        String[] cols = {OpenableColumns.DISPLAY_NAME, OpenableColumns.SIZE};
        MatrixCursor c = new MatrixCursor(cols, 1);
        c.addRow(new Object[]{f.getName(), f.length()});
        return c;
    }

    @Override
    public Uri insert(Uri uri, ContentValues v) {
        throw new UnsupportedOperationException();
    }

    @Override
    public int delete(Uri uri, String s, String[] a) {
        throw new UnsupportedOperationException();
    }

    @Override
    public int update(Uri uri, ContentValues v, String s, String[] a) {
        throw new UnsupportedOperationException();
    }
}
