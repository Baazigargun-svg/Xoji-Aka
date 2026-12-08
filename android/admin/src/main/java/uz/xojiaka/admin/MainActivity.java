
package uz.xojiaka.admin;

import android.app.Activity;
import android.os.Bundle;
import android.graphics.Color;
import android.view.View;
import android.webkit.*;
import android.widget.*;
import android.net.Uri;
import android.content.Intent;

public class MainActivity extends Activity {

    private static final String BASE =
        "https://xojiaka.pythonanywhere.com";

    private WebView web;
    private ProgressBar progress;

    private boolean trusted(Uri u) {
        return "https".equalsIgnoreCase(u.getScheme())
            && "xojiaka.pythonanywhere.com".equalsIgnoreCase(u.getHost())
            && (u.getPort() == -1 || u.getPort() == 443);
    }

    private void go(String path) {
        String prefix=getPreferences(MODE_PRIVATE).getString("tenant_prefix", "/xoji-aka");
        web.loadUrl(BASE + prefix + path);
    }

    @Override
    public void onCreate(Bundle state) {
        super.onCreate(state);

        LinearLayout root = new LinearLayout(this);
        root.setOrientation(1);
        root.setBackgroundColor(Color.WHITE);

        root.setOnApplyWindowInsetsListener((v, i) -> {
            v.setPadding(
                i.getSystemWindowInsetLeft(),
                i.getSystemWindowInsetTop(),
                i.getSystemWindowInsetRight(),
                i.getSystemWindowInsetBottom()
            );
            return i;
        });

        TextView title = new TextView(this);
        title.setText("Xoji Aka  •  ADMIN");
        title.setTextColor(Color.WHITE);
        title.setTextSize(20);
        title.setPadding(20, 18, 20, 18);
        title.setBackgroundColor(Color.rgb(17, 123, 112));

        root.addView(title);

        progress = new ProgressBar(
            this,
            null,
            android.R.attr.progressBarStyleHorizontal
        );

        root.addView(
            progress,
            new LinearLayout.LayoutParams(-1, 5)
        );

        web = new WebView(this);

        root.addView(
            web,
            new LinearLayout.LayoutParams(-1, 0, 1)
        );

        WebSettings s = web.getSettings();

        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(false);
        s.setMixedContentMode(
            WebSettings.MIXED_CONTENT_NEVER_ALLOW
        );
        s.setSaveFormData(false);

        CookieManager.getInstance().setAcceptCookie(true);

        CookieManager.getInstance()
            .setAcceptThirdPartyCookies(web, false);

        web.setWebViewClient(new WebViewClient() {

            @Override
            public boolean shouldOverrideUrlLoading(
                WebView v,
                WebResourceRequest r
            ) {
                return !trusted(r.getUrl());
            }

            @Override
            public boolean shouldOverrideUrlLoading(
                WebView v,
                String url
            ) {
                return !trusted(Uri.parse(url));
            }

            @Override
            public void onPageFinished(WebView v, String url) {
                Uri u=Uri.parse(url);
                if(trusted(u)) {
                    java.util.List<String> parts=u.getPathSegments();
                    if(parts.size()>=2 && "workspace".equals(parts.get(1))) getPreferences(MODE_PRIVATE).edit().putString("tenant_prefix", "/"+parts.get(0)).apply();
                    CookieManager.getInstance().flush();
                }
            }
            @Override
            public void onReceivedError(
                WebView v,
                WebResourceRequest r,
                WebResourceError e
            ) {
                if (r.isForMainFrame()) {
                    Toast.makeText(
                        MainActivity.this,
                        "Internet yoki server bilan aloqa yo‘q. Yangilashni bosing.",
                        Toast.LENGTH_LONG
                    ).show();
                }
            }
        });

        web.setWebChromeClient(new WebChromeClient() {

            @Override
            public void onProgressChanged(
                WebView v,
                int p
            ) {
                progress.setProgress(p);

                progress.setVisibility(
                    p == 100 ? View.GONE : View.VISIBLE
                );
            }
        });

        web.setDownloadListener(
            (url, ua, cd, mime, len) -> {

                if (!trusted(Uri.parse(url))) {
                    return;
                }

                try {
                    android.app.DownloadManager.Request req =
                        new android.app.DownloadManager.Request(
                            Uri.parse(url)
                        );

                    String cookie =
                        CookieManager.getInstance().getCookie(url);

                    if (cookie != null) {
                        req.addRequestHeader("Cookie", cookie);
                    }

                    req.addRequestHeader("User-Agent", ua);

                    req.setNotificationVisibility(
                        android.app.DownloadManager.Request
                            .VISIBILITY_VISIBLE_NOTIFY_COMPLETED
                    );

                    req.setDestinationInExternalFilesDir(
                        this,
                        android.os.Environment.DIRECTORY_DOWNLOADS,
                        android.webkit.URLUtil.guessFileName(
                            url, cd, mime
                        )
                    );

                    android.app.DownloadManager manager =
                        (android.app.DownloadManager)
                            getSystemService(DOWNLOAD_SERVICE);

                    manager.enqueue(req);

                    Toast.makeText(
                        this,
                        "Yuklash boshlandi",
                        Toast.LENGTH_SHORT
                    ).show();

                } catch (Exception e) {

                    Toast.makeText(
                        this,
                        "Faylni yuklab bo‘lmadi",
                        Toast.LENGTH_LONG
                    ).show();
                }
            }
        );

        LinearLayout nav = new LinearLayout(this);

        nav.setBackgroundColor(
            Color.rgb(240, 247, 246)
        );

        root.addView(nav);

        String[] names = {
            "Asosiy",
            "Savdo",
            "Moliya",
            "Yangilash"
        };

        String[] paths = {
            "/workspace#tab-dashboard",
            "/workspace#tab-orders",
            "/workspace#tab-kassa"
        };

        for (int j = 0; j < names.length; j++) {

            final int k = j;

            Button b = new Button(this);

            b.setText(names[j]);
            b.setAllCaps(false);
            b.setTextSize(12);
            b.setPadding(0, 0, 0, 0);

            nav.addView(
                b,
                new LinearLayout.LayoutParams(0, -2, 1)
            );

            b.setOnClickListener(v -> {

                if (k == 3) {
                    web.reload();
                } else {
                    go(paths[k]);
                }

            });
        }

        setContentView(root);

        if (state == null) {
            go("/workspace#tab-dashboard");
        } else {
            web.restoreState(state);
        }
    }

    @Override
    protected void onPause(){CookieManager.getInstance().flush();super.onPause();}

    @Override
    protected void onSaveInstanceState(Bundle out) {
        web.saveState(out);
        super.onSaveInstanceState(out);
    }

    @Override
    public void onBackPressed() {

        if (web.canGoBack()) {
            web.goBack();
        } else {
            super.onBackPressed();
        }
    }
}
