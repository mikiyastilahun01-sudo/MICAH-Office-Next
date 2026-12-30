package com.micah.office;

import android.annotation.SuppressLint;
import android.content.Intent;
import android.graphics.Color;
import android.net.Uri;
import android.os.Bundle;
import android.os.Handler;
import android.os.Looper;
import android.view.ViewGroup;
import android.webkit.ConsoleMessage;
import android.webkit.RenderProcessGoneDetail;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebResourceResponse;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.FrameLayout;
import android.widget.Toast;

import androidx.activity.EdgeToEdge;
import androidx.activity.OnBackPressedCallback;
import androidx.activity.SystemBarStyle;
import androidx.annotation.NonNull;
import androidx.annotation.Nullable;
import androidx.appcompat.app.AppCompatActivity;
import androidx.core.graphics.Insets;
import androidx.core.view.ViewCompat;
import androidx.core.view.WindowInsetsCompat;
import androidx.webkit.WebViewAssetLoader;

import java.io.ByteArrayInputStream;
import java.nio.charset.StandardCharsets;

/**
 * Modular WebView Host Activity for MICAH Office Next.
 * Strictly responsible for API 36 Edge-to-Edge setup, offline WebViewAssetLoader routing,
 * native bridge registration, window insets, back-button routing, and Open-With intent forwarding.
 */
public class MainActivity extends AppCompatActivity {

    private static final String TAG = "MicahMainActivity";
    private static final String APP_ORIGIN_HOST = "appassets.androidplatform.net";
    private static final String ENTRY_URL = "https://" + APP_ORIGIN_HOST + "/assets/index.html";

    private final Handler mainHandler = new Handler(Looper.getMainLooper());

    private WebView webView;
    private WebViewAssetLoader assetLoader;
    private FileBridge fileBridge;
    private PdfNativeBridge pdfBridge;
    private ScannerManager scannerManager;
    private long lastBackPressTime = 0L;

    @SuppressLint("SetJavaScriptEnabled")
    @Override
    protected void onCreate(@Nullable Bundle savedInstanceState) {
        // Android 15/16 (API 35/36) compliant Edge-to-Edge with light system icons on Midnight Navy
        EdgeToEdge.enable(
                this,
                SystemBarStyle.dark(Color.TRANSPARENT),
                SystemBarStyle.dark(Color.TRANSPARENT)
        );
        super.onCreate(savedInstanceState);

        // Root container matching Midnight Navy brand background so startup has zero white flash
        FrameLayout root = new FrameLayout(this);
        root.setBackgroundColor(Color.parseColor("#06142B"));
        root.setLayoutParams(new ViewGroup.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
        ));

        // Keep WebView safely inside system bars, camera cutouts, and smoothly resize above keyboard
        ViewCompat.setOnApplyWindowInsetsListener(root, (view, windowInsets) -> {
            Insets insets = windowInsets.getInsets(
                    WindowInsetsCompat.Type.systemBars()
                            | WindowInsetsCompat.Type.displayCutout()
                            | WindowInsetsCompat.Type.ime()
            );
            view.setPadding(insets.left, insets.top, insets.right, insets.bottom);
            return WindowInsetsCompat.CONSUMED;
        });

        webView = new WebView(this);
        webView.setBackgroundColor(Color.parseColor("#06142B"));
        webView.setOverScrollMode(WebView.OVER_SCROLL_NEVER);
        webView.setLayoutParams(new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT,
                ViewGroup.LayoutParams.MATCH_PARENT
        ));
        root.addView(webView);
        setContentView(root);
        ViewCompat.requestApplyInsets(root);

        // Configure offline WebViewAssetLoader for /assets/
        assetLoader = new WebViewAssetLoader.Builder()
                .setDomain(APP_ORIGIN_HOST)
                .addPathHandler("/assets/", new WebViewAssetLoader.AssetsPathHandler(this))
                .build();

        configureWebViewSettings(webView);

        // Instantiate modular native bridges (registering ActivityResultLaunchers before STARTED)
        fileBridge = new FileBridge(this, webView);
        pdfBridge = new PdfNativeBridge(this, webView);
        scannerManager = new ScannerManager(this, webView, pdfBridge, fileBridge);

        webView.addJavascriptInterface(fileBridge, "MicahFileBridge");
        webView.addJavascriptInterface(pdfBridge, "MicahPdfBridge");
        webView.addJavascriptInterface(scannerManager, "MicahScanBridge");

        webView.setWebViewClient(createOfflineWebViewClient());
        webView.setWebChromeClient(createDiagnosticChromeClient());

        registerBackNavigation();

        // Capture any Open-With file intent passed on cold launch
        fileBridge.handleIncomingIntent(getIntent());

        FileBridge.recordNativeLog(webView, mainHandler, "INFO", TAG, "Booting offline shell: " + ENTRY_URL);
        webView.loadUrl(ENTRY_URL);
    }
    @SuppressLint("SetJavaScriptEnabled")
    private void configureWebViewSettings(WebView wv) {
        WebView.setWebContentsDebuggingEnabled(BuildConfig.DEBUG);

        WebSettings settings = wv.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(true);
        settings.setDatabaseEnabled(true);
        settings.setAllowFileAccess(false);
        settings.setAllowContentAccess(true);
        settings.setUseWideViewPort(true);
        settings.setLoadWithOverviewMode(true);
        settings.setSupportZoom(false);
        settings.setBuiltInZoomControls(false);
        settings.setDisplayZoomControls(false);
        settings.setMediaPlaybackRequiresUserGesture(false);
        settings.setCacheMode(WebSettings.LOAD_NO_CACHE);
        settings.setTextZoom(100);
    }

    private WebViewClient createOfflineWebViewClient() {
        return new WebViewClient() {
            @Nullable
            @Override
            public WebResourceResponse shouldInterceptRequest(WebView view, WebResourceRequest request) {
                Uri url = request.getUrl();
                if (url == null) {
                    return null;
                }
                String scheme = url.getScheme();
                String host = url.getHost();

                // Serve all bundled app assets strictly from local APK assets
                if (APP_ORIGIN_HOST.equalsIgnoreCase(host)) {
                    String path = url.getPath();
                    if ("/favicon.ico".equalsIgnoreCase(path)) {
                        return new WebResourceResponse(
                                "image/x-icon",
                                null,
                                204,
                                "No Content",
                                null,
                                new ByteArrayInputStream(new byte[0])
                        );
                    }
                    WebResourceResponse assetResponse = assetLoader.shouldInterceptRequest(url);
                    if (assetResponse == null) {
                        FileBridge.recordNativeLog(webView, mainHandler, "ERROR", TAG,
                                "Missing local asset: " + path);
                    }
                    return assetResponse;
                }

                // Enforce 100% offline behavior: block accidental external network calls
                if ("http".equalsIgnoreCase(scheme) || "https".equalsIgnoreCase(scheme)) {
                    FileBridge.recordNativeLog(webView, mainHandler, "WARN", TAG,
                            "Blocked external request (offline mode): " + url);
                    return new WebResourceResponse(
                            "text/plain",
                            "UTF-8",
                            403,
                            "Offline Mode",
                            null,
                            new ByteArrayInputStream("Offline mode".getBytes(StandardCharsets.UTF_8))
                    );
                }

                return super.shouldInterceptRequest(view, request);
            }

            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                Uri url = request.getUrl();
                if (url != null && APP_ORIGIN_HOST.equalsIgnoreCase(url.getHost())) {
                    return false;
                }
                // Allow external links (e.g. mailto or tel) to open outside WebView safely
                if (url != null) {
                    try {
                        Intent external = new Intent(Intent.ACTION_VIEW, url);
                        startActivity(external);
                    } catch (Throwable ignored) {
                    }
                }
                return true;
            }

            @Override
            public void onReceivedError(WebView view, WebResourceRequest request, WebResourceError error) {
                super.onReceivedError(view, request, error);
                String url = request != null && request.getUrl() != null ? request.getUrl().toString() : "unknown";
                if (url.endsWith("/favicon.ico")) {
                    return;
                }
                String desc = error != null && error.getDescription() != null ? error.getDescription().toString() : "error";
                FileBridge.recordNativeLog(webView, mainHandler, "ERROR", TAG,
                        "WebView load error on " + url + ": " + desc);
            }

            @Override
            public boolean onRenderProcessGone(WebView view, RenderProcessGoneDetail detail) {
                FileBridge.recordNativeLog(webView, mainHandler, "ERROR", TAG,
                        "WebView render process crashed (didCrash=" + detail.didCrash() + "). Reloading shell.");
                if (webView != null) {
                    try {
                        webView.loadUrl(ENTRY_URL);
                    } catch (Throwable ignored) {
                    }
                }
                return true;
            }
        };
    }

    private WebChromeClient createDiagnosticChromeClient() {
        return new WebChromeClient() {
            @Override
            public boolean onConsoleMessage(ConsoleMessage cm) {
                if (cm != null) {
                    String level = "INFO";
                    if (cm.messageLevel() == ConsoleMessage.MessageLevel.ERROR) {
                        level = "ERROR";
                    } else if (cm.messageLevel() == ConsoleMessage.MessageLevel.WARNING) {
                        level = "WARN";
                    }
                    String source = cm.sourceId() != null ? cm.sourceId() : "js";
                    int slash = source.lastIndexOf('/');
                    if (slash >= 0) {
                        source = source.substring(slash + 1);
                    }
                    FileBridge.recordNativeLog(
                            webView,
                            mainHandler,
                            level,
                            "WebConsole",
                            source + ":" + cm.lineNumber() + " - " + cm.message()
                    );
                }
                return true;
            }
        };
    }

    private void registerBackNavigation() {
        getOnBackPressedDispatcher().addCallback(this, new OnBackPressedCallback(true) {
            @Override
            public void handleOnBackPressed() {
                if (webView == null) {
                    finish();
                    return;
                }
                webView.evaluateJavascript(
                        "(function(){return window.__micahHandleBack ? String(window.__micahHandleBack()) : 'exit';})()",
                        result -> {
                            if (result != null && result.contains("handled")) {
                                return;
                            }
                            long now = System.currentTimeMillis();
                            if (now - lastBackPressTime < 2000L) {
                                finish();
                            } else {
                                lastBackPressTime = now;
                                Toast.makeText(
                                        MainActivity.this,
                                        "Press back again to exit MICAH Office Next",
                                        Toast.LENGTH_SHORT
                                ).show();
                            }
                        }
                );
            }
        });
    }

    @Override
    protected void onNewIntent(@NonNull Intent intent) {
        super.onNewIntent(intent);
        setIntent(intent);
        if (fileBridge != null) {
            fileBridge.handleIncomingIntent(intent);
        }
    }

    @Override
    protected void onPause() {
        super.onPause();
        if (webView != null) {
            webView.evaluateJavascript(
                    "if(window.__micahNativeEvent){window.__micahNativeEvent('appPause',{});}",
                    null
            );
            webView.onPause();
        }
    }

    @Override
    protected void onResume() {
        super.onResume();
        if (webView != null) {
            webView.onResume();
            webView.evaluateJavascript(
                    "if(window.__micahNativeEvent){window.__micahNativeEvent('appResume',{});}",
                    null
            );
        }
    }

    @Override
    protected void onDestroy() {
        if (scannerManager != null) {
            scannerManager.destroy();
        }
        if (pdfBridge != null) {
            pdfBridge.destroy();
        }
        if (fileBridge != null) {
            fileBridge.destroy();
        }
        if (webView != null) {
            webView.removeJavascriptInterface("MicahFileBridge");
            webView.removeJavascriptInterface("MicahPdfBridge");
            webView.removeJavascriptInterface("MicahScanBridge");
            webView.stopLoading();
            webView.destroy();
            webView = null;
        }
        super.onDestroy();
    }
}
