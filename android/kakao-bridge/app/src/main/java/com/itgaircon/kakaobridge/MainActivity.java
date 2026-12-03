package com.itgaircon.kakaobridge;

import android.app.Activity;
import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.os.PowerManager;
import android.provider.Settings;
import android.view.ViewGroup;
import android.widget.Button;
import android.widget.LinearLayout;
import android.widget.ScrollView;
import android.widget.TextView;

/** 상태 확인용 화면 — 권한·배터리 설정 열기, 줄 상태, 마지막 보낸 결과. */
public class MainActivity extends Activity {
    private TextView info;

    @Override
    protected void onCreate(Bundle saved) {
        super.onCreate(saved);
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        int pad = (int) (16 * getResources().getDisplayMetrics().density);
        box.setPadding(pad, pad, pad, pad);

        info = new TextView(this);
        info.setTextSize(16);
        box.addView(info);

        box.addView(button("알림 읽기 권한 설정 열기", () ->
                startActivity(new Intent(Settings.ACTION_NOTIFICATION_LISTENER_SETTINGS))));
        box.addView(button("보내기 권한(접근성) 설정 열기", () ->
                startActivity(new Intent(Settings.ACTION_ACCESSIBILITY_SETTINGS))));
        box.addView(button("배터리 최적화에서 빼기", () -> {
            Intent i = new Intent(Settings.ACTION_REQUEST_IGNORE_BATTERY_OPTIMIZATIONS);
            i.setData(Uri.parse("package:" + getPackageName()));
            startActivity(i);
        }));
        box.addView(button("지금 서버로 보내기·신호 보내기", () -> {
            Sender.kick(this);
            Sender.heartbeatAsync(this, false);
            OutSender.poll(this);
            info.postDelayed(this::refresh, 3000);
        }));
        box.addView(button("새로고침", this::refresh));

        ScrollView sv = new ScrollView(this);
        sv.addView(box);
        setContentView(sv);
    }

    @Override
    protected void onResume() {
        super.onResume();
        refresh();
    }

    private Button button(String label, Runnable r) {
        Button b = new Button(this);
        b.setText(label);
        b.setAllCaps(false);
        b.setLayoutParams(new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.WRAP_CONTENT));
        b.setOnClickListener(v -> r.run());
        return b;
    }

    private void refresh() {
        PowerManager pm = (PowerManager) getSystemService(POWER_SERVICE);
        boolean battOk = pm != null && pm.isIgnoringBatteryOptimizations(getPackageName());
        String s = "카톡 연결 " + BuildConfig.VERSION_NAME + "\n\n"
                + "알림 읽기 권한: " + (Sender.listenerEnabled(this) ? "켜짐 ✅" : "꺼짐 ❌") + "\n"
                + "보내기 권한(접근성): " + (KakaoClicker.enabled() ? "켜짐 ✅" : "꺼짐 ❌") + "\n"
                + "배터리 최적화 제외: " + (battOk ? "됨 ✅" : "안 됨 ❌") + "\n"
                + "비밀값: " + (BuildConfig.TOKEN.isEmpty() ? "없음 ❌" : "있음 ✅") + "\n"
                + "네트워크: " + Sender.network(this) + "\n"
                + "못 보낸 글: " + Outbox.count(this) + "건\n\n"
                + "마지막 보내기: " + Sender.prefs(this).getString("last_send", "-") + "\n"
                + "마지막 신호: " + Sender.prefs(this).getString("last_hb", "-") + "\n"
                + "마지막 카톡 보내기: " + Sender.prefs(this).getString("last_out", "-") + "\n";
        info.setText(s);
    }
}
