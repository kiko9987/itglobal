package com.itgaircon.kakaobridge;

import android.content.ClipData;
import android.content.Context;
import android.content.Intent;
import android.net.Uri;
import android.util.Log;

import org.json.JSONArray;
import org.json.JSONObject;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.net.HttpURLConnection;
import java.net.URL;
import java.nio.charset.StandardCharsets;
import java.util.ArrayList;
import java.util.List;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.atomic.AtomicBoolean;

/**
 * 슬랙 → 카톡 보내기 (2단계). 15초마다 서버에 보낼 작업을 묻고, 있으면 한 건씩:
 * 파일 내려받기 → 글 → 사진 묶음 → 파일 하나씩 '공유하기'로 보내고 결과를 서버에 알린다.
 * 결과를 못 알렸으면 기억해 두었다가 다음 번에 먼저 알린다(서버가 '갔는지 모름'으로 두지 않게).
 */
final class OutSender {
    private static final String TAG = "KakaoBridge";
    private static final ExecutorService EXEC = Executors.newSingleThreadExecutor();
    private static final AtomicBoolean BUSY = new AtomicBoolean(false);

    private OutSender() {}

    static void poll(Context c) {
        if (!BUSY.compareAndSet(false, true)) return;
        Context app = c.getApplicationContext();
        EXEC.execute(() -> {
            try {
                try {
                    RoomReader.runPending(app);   // 방 읽기(답장 원래 글) — 같은 줄에서 돌려 보내기와 화면이 겹치지 않게
                } catch (Exception e) {
                    status(app, "방 화면 조사 오류: " + e.getClass().getSimpleName());
                }
                if (!flushPendingResult(app)) return;
                cleanOld(app);
                JSONObject req = new JSONObject();
                req.put("token", BuildConfig.TOKEN);
                JSONObject resp = postJson("/kakao/outbox/next", req);
                if (resp == null) return;
                JSONObject job = resp.optJSONObject("job");
                if (job == null) return;
                run(app, job);
            } catch (Exception e) {
                status(app, "보내기 작업 오류: " + e.getClass().getSimpleName());
            } finally {
                BUSY.set(false);
            }
        });
    }

    /** 슬랙 이모지 → 카톡 공감(12-04). 공감을 누른 뒤엔 다시 시도하지 않는다 — 같은 공감을 또 누르면 카톡에선 취소된다. */
    private static void runReact(Context c, JSONObject job) throws Exception {
        String id = job.getString("id");
        String room = job.getString("room");
        String attempt = job.optString("attempt", "");
        JSONObject rc = job.optJSONObject("react");
        if (rc == null) rc = new JSONObject();
        status(c, "공감 남기는 중: " + room);
        JSONObject result = new JSONObject();
        result.put("job", id);
        result.put("attempt", attempt);
        KakaoClicker.Result r;
        try {
            stillMine(id, attempt);
            JSONArray na = rc.optJSONArray("names");
            String[] names = new String[na == null ? 0 : na.length()];
            for (int i = 0; i < names.length; i++) names[i] = na.optString(i);
            r = KakaoClicker.react(c, RoomReader.openFor(room), room, rc.optString("sender"), rc.optString("text"),
                    rc.optString("label"), names, rc.optString("fallback"));
        } catch (StepFail e) {
            r = new KakaoClicker.Result();
            r.error = e.getMessage();
        } catch (Exception e) {
            r = new KakaoClicker.Result();
            r.error = "앱 오류: " + e.getClass().getSimpleName() + " " + e.getMessage();
        }
        result.put("ok", r.ok);
        result.put("pressed_send", !r.ok && r.pressedSend);
        result.put("done_steps", new JSONArray());
        result.put("error", r.error);
        result.put("screens", r.screens.toString());
        status(c, r.ok ? "카톡 공감: " + room : "카톡 공감 실패: " + r.error);
        Sender.prefs(c).edit().putString("pending_result", result.toString()).apply();
        flushPendingResult(c);
    }

    private static void run(Context c, JSONObject job) throws Exception {
        if ("react".equals(job.optString("kind"))) {
            runReact(c, job);
            return;
        }
        String id = job.getString("id");
        String room = job.getString("room");
        String attempt = job.optString("attempt", "");
        String text = job.optString("text", "");
        JSONArray files = job.optJSONArray("files");
        JSONArray doneArr = job.optJSONArray("done_steps");
        List<String> done = new ArrayList<>();
        if (doneArr != null) for (int i = 0; i < doneArr.length(); i++) done.add(doneArr.getString(i));
        status(c, "보내는 중: " + room);
        lastStepPressed = false;
        curJob = id;
        curAttempt = attempt;

        JSONObject result = new JSONObject();
        result.put("job", id);
        result.put("attempt", attempt);
        StringBuilder screens = new StringBuilder();
        String error = "";
        File dir = new File(SendFiles.root(c), id);
        try {
            // 파일 먼저 다 받아 둔다 — 중간에 못 받으면 아무것도 보내기 전에 멈추게
            List<Uri> images = new ArrayList<>();
            List<String> imageMimes = new ArrayList<>();
            List<Object[]> others = new ArrayList<>();   // {idx, uri, mime}
            if (files != null) {
                for (int i = 0; i < files.length(); i++) {
                    JSONObject f = files.getJSONObject(i);
                    int idx = f.getInt("idx");
                    String name = safeName(f.optString("name", "file"));
                    String mime = f.optString("mime", "application/octet-stream");
                    File out = new File(new File(dir, String.valueOf(idx)), name);
                    stillMine(id, attempt);
                    download(id, idx, out);
                    Uri u = SendFiles.uriFor(id, idx, name);
                    if (isHeic(mime, name)) {
                        // 갤럭시·아이폰 HEIC 사진은 카톡 방에서 회색 빈칸으로 보인다 — JPEG로 바꿔 보낸다
                        String jpg = name.replaceAll("(?i)\\.(heic|heif)$", "") + ".jpg";
                        if (toJpeg(out, new File(out.getParentFile(), jpg))) {
                            u = SendFiles.uriFor(id, idx, jpg);
                            mime = "image/jpeg";
                        } else {
                            mime = "application/octet-stream";   // 못 바꾸면 사진 말고 파일로(받는 쪽이 내려받아 볼 수 있게)
                        }
                    }
                    if (mime.startsWith("image/")) {
                        images.add(u);
                        imageMimes.add(mime);
                    } else {
                        others.add(new Object[]{idx, u, mime});
                    }
                }
            }

            if (!text.isEmpty() && !done.contains("text")) {
                Intent it = new Intent(Intent.ACTION_SEND);
                it.setType("text/plain");
                it.putExtra(Intent.EXTRA_TEXT, text);
                KakaoClicker.Result r = step(c, it, room, "글", screens);
                if (!r.ok) throw new StepFail(r.error);
                done.add("text");
            }
            if (!images.isEmpty() && !done.contains("images")) {
                Intent it;
                if (images.size() == 1) {
                    it = new Intent(Intent.ACTION_SEND);
                    it.setType(imageMimes.get(0));
                    it.putExtra(Intent.EXTRA_STREAM, images.get(0));
                } else {
                    it = new Intent(Intent.ACTION_SEND_MULTIPLE);
                    it.setType("image/*");
                    it.putParcelableArrayListExtra(Intent.EXTRA_STREAM, new ArrayList<>(images));
                }
                grant(it, images);
                KakaoClicker.Result r = step(c, it, room, "사진", screens);
                if (!r.ok) throw new StepFail(r.error);
                done.add("images");
            }
            for (Object[] o : others) {
                String key = "file:" + o[0];
                if (done.contains(key)) continue;
                Intent it = new Intent(Intent.ACTION_SEND);
                it.setType((String) o[2]);
                it.putExtra(Intent.EXTRA_STREAM, (Uri) o[1]);
                List<Uri> one = new ArrayList<>();
                one.add((Uri) o[1]);
                grant(it, one);
                KakaoClicker.Result r = step(c, it, room, "파일 " + o[0], screens);
                if (!r.ok) throw new StepFail(r.error);
                done.add(key);
            }
            result.put("ok", true);
            status(c, "카톡 전송: " + room);
        } catch (StepFail e) {
            error = e.getMessage();
        } catch (Exception e) {
            error = "앱 오류: " + e.getClass().getSimpleName() + " " + e.getMessage();
        }
        // 파일은 바로 지우지 않는다 — 카톡이 아직 읽으며 올리는 중일 수 있다(30분 지난 것만 다음에 지움)
        if (!error.isEmpty()) {
            result.put("ok", false);
            status(c, "카톡 보내기 실패: " + error);
        }
        // 이번 단계에서 보내기를 눌렀는지(끝난 단계는 done_steps 로 따로 알림)
        result.put("pressed_send", !error.isEmpty() && lastStepPressed);
        result.put("done_steps", new JSONArray(done));
        result.put("error", error);
        result.put("screens", screens.toString());
        Sender.prefs(c).edit().putString("pending_result", result.toString()).apply();
        flushPendingResult(c);
    }

    // 실패한 그 단계에서 보내기를 눌렀는지 — 앞 단계(글)는 성공해 done_steps 에 들어가므로 따로 본다
    private static boolean lastStepPressed = false;

    private static String curJob = "", curAttempt = "";

    private static KakaoClicker.Result step(Context c, Intent it, String room, String label, StringBuilder screens)
            throws StepFail {
        lastStepPressed = false;
        stillMine(curJob, curAttempt);
        it.setPackage(KakaoListener.KAKAO);
        KakaoClicker.Result r = KakaoClicker.share(c, it, room);
        lastStepPressed = r.pressedSend;
        if (r.screens.length() > 0) screens.append("### ").append(label).append('\n').append(r.screens);
        Log.i(TAG, "step " + label + " ok=" + r.ok + " pressed=" + r.pressedSend + " " + r.error);
        return r;
    }

    private static void grant(Intent it, List<Uri> uris) {
        it.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
        ClipData cd = null;
        for (Uri u : uris) {
            if (cd == null) cd = ClipData.newRawUri("file", u);
            else cd.addItem(new ClipData.Item(u));
        }
        if (cd != null) it.setClipData(cd);
    }

    /** 서버에 '일하는 중' 신호 — 기한을 늘린다. 서버가 이 시도는 끝났다고 하면(go=false) 멈춘다.
     *  연결이 안 되면 그냥 계속(결과는 나중에 알림, 서버는 늦게 온 '보냄'도 받아 준다). */
    private static void stillMine(String jobId, String attempt) throws StepFail {
        try {
            JSONObject body = new JSONObject();
            body.put("token", BuildConfig.TOKEN);
            body.put("job", jobId);
            body.put("attempt", attempt);
            JSONObject resp = postJson("/kakao/outbox/progress", body);
            if (resp != null && !resp.optBoolean("go", true)) throw new StepFail("서버가 이 작업을 멈추라고 함");
        } catch (StepFail e) {
            throw e;
        } catch (Exception ignored) {
        }
    }

    /** 30분 지난 보낼 파일 폴더 지우기. */
    private static void cleanOld(Context c) {
        File[] dirs = SendFiles.root(c).listFiles();
        if (dirs == null) return;
        long cut = System.currentTimeMillis() - 30 * 60_000L;
        for (File d : dirs) if (d.lastModified() < cut) deleteTree(d);
    }

    /** 못 알린 결과가 있으면 먼저 알린다. 남아 있으면 false(새 작업을 가져가지 않음). */
    private static boolean flushPendingResult(Context c) {
        String pending = Sender.prefs(c).getString("pending_result", null);
        if (pending == null) return true;
        try {
            JSONObject body = new JSONObject(pending);
            body.put("token", BuildConfig.TOKEN);
            if (postJson("/kakao/outbox/result", body) != null) {
                Sender.prefs(c).edit().remove("pending_result").apply();
                return true;
            }
        } catch (Exception e) {
            Log.w(TAG, "결과 알리기 실패", e);
        }
        return false;
    }

    private static void download(String jobId, int idx, File out) throws Exception {
        out.getParentFile().mkdirs();
        JSONObject body = new JSONObject();
        body.put("token", BuildConfig.TOKEN);
        body.put("job", jobId);
        body.put("idx", idx);
        HttpURLConnection con = open("/kakao/outbox/file", body);
        try {
            int code = con.getResponseCode();
            if (code != 200) throw new StepFail("파일 내려받기 실패(" + code + ")");
            try (InputStream in = con.getInputStream(); OutputStream o = new FileOutputStream(out)) {
                byte[] buf = new byte[16384];
                int n;
                while ((n = in.read(buf)) > 0) o.write(buf, 0, n);
            }
        } finally {
            con.disconnect();
        }
    }

    private static HttpURLConnection open(String path, JSONObject body) throws Exception {
        HttpURLConnection con = (HttpURLConnection) new URL(BuildConfig.SERVER_URL + path).openConnection();
        con.setRequestMethod("POST");
        con.setConnectTimeout(15000);
        con.setReadTimeout(120000);
        con.setDoOutput(true);
        con.setRequestProperty("Content-Type", "application/json; charset=utf-8");
        byte[] data = body.toString().getBytes(StandardCharsets.UTF_8);
        con.setFixedLengthStreamingMode(data.length);
        try (OutputStream out = con.getOutputStream()) {
            out.write(data);
        }
        return con;
    }

    /** 200 이면 응답 JSON, 아니면 null. */
    static JSONObject postJsonPublic(String path, JSONObject body) {
        return postJson(path, body);
    }

    private static JSONObject postJson(String path, JSONObject body) {
        HttpURLConnection con = null;
        try {
            con = open(path, body);
            int code = con.getResponseCode();
            if (code != 200) return null;
            try (InputStream in = con.getInputStream()) {
                ByteArrayOutputStream bo = new ByteArrayOutputStream();
                byte[] buf = new byte[4096];
                int n;
                while ((n = in.read(buf)) > 0) bo.write(buf, 0, n);
                return new JSONObject(new String(bo.toByteArray(), StandardCharsets.UTF_8));
            }
        } catch (Exception e) {
            return null;
        } finally {
            if (con != null) con.disconnect();
        }
    }

    static boolean isHeic(String mime, String name) {
        String m = mime == null ? "" : mime.toLowerCase(java.util.Locale.ROOT);
        String n = name == null ? "" : name.toLowerCase(java.util.Locale.ROOT);
        return m.equals("image/heic") || m.equals("image/heif") || n.endsWith(".heic") || n.endsWith(".heif");
    }

    /** HEIC → JPEG(긴 변 최대 4000px, 품질 90). 사진 방향은 ImageDecoder 가 맞춰 준다. 실패하면 false. */
    private static boolean toJpeg(File src, File dst) {
        File tmp = new File(dst.getPath() + ".tmp");
        try {
            android.graphics.Bitmap bm = android.graphics.ImageDecoder.decodeBitmap(
                    android.graphics.ImageDecoder.createSource(src), (dec, info, s) -> {
                        dec.setAllocator(android.graphics.ImageDecoder.ALLOCATOR_SOFTWARE);
                        int w = info.getSize().getWidth(), h = info.getSize().getHeight();
                        int big = Math.max(w, h);
                        if (big > 4000) dec.setTargetSize(w * 4000 / big, h * 4000 / big);
                    });
            boolean ok;
            try (FileOutputStream fo = new FileOutputStream(tmp)) {
                ok = bm.compress(android.graphics.Bitmap.CompressFormat.JPEG, 90, fo);
            } finally {
                bm.recycle();
            }
            if (!ok || tmp.length() <= 0 || !tmp.renameTo(dst)) {
                tmp.delete();
                return false;
            }
            return true;
        } catch (Throwable e) {   // OutOfMemoryError 포함
            tmp.delete();
            Log.w(TAG, "HEIC 바꾸기 실패: " + e);
            return false;
        }
    }

    private static String safeName(String n) {
        String s = n.replaceAll("[\\\\/:*?\"<>|\\x00-\\x1f]", "_").trim();
        if (s.isEmpty() || s.equals(".") || s.equals("..")) s = "file";
        return s.length() > 120 ? s.substring(s.length() - 120) : s;
    }

    private static void deleteTree(File f) {
        if (f == null || !f.exists()) return;
        File[] kids = f.listFiles();
        if (kids != null) for (File k : kids) deleteTree(k);
        f.delete();
    }

    static void status(Context c, String s) {
        Log.i(TAG, s);
        Sender.prefs(c).edit().putString("last_out", Sender.now() + " " + s).apply();
    }

    private static final class StepFail extends Exception {
        StepFail(String m) {
            super(m);
        }
    }
}
