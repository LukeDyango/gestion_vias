package cl.sacyr.gestionvias;

import android.Manifest;
import android.annotation.SuppressLint;
import android.app.Activity;
import android.app.DownloadManager;
import android.content.ActivityNotFoundException;
import android.content.ContentValues;
import android.content.Context;
import android.content.Intent;
import android.content.pm.PackageManager;
import android.graphics.Color;
import android.graphics.Insets;
import android.graphics.Typeface;
import android.graphics.drawable.GradientDrawable;
import android.net.ConnectivityManager;
import android.net.NetworkCapabilities;
import android.net.Uri;
import android.os.Build;
import android.os.Bundle;
import android.os.Environment;
import android.os.Handler;
import android.os.Looper;
import android.provider.MediaStore;
import android.util.Base64;
import android.view.Gravity;
import android.view.View;
import android.view.ViewGroup;
import android.view.Window;
import android.view.WindowInsets;
import android.view.WindowInsetsController;
import android.view.WindowManager;
import android.webkit.CookieManager;
import android.webkit.GeolocationPermissions;
import android.webkit.JavascriptInterface;
import android.webkit.MimeTypeMap;
import android.webkit.RenderProcessGoneDetail;
import android.webkit.URLUtil;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceError;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;
import android.widget.Button;
import android.widget.FrameLayout;
import android.widget.ImageView;
import android.widget.LinearLayout;
import android.widget.ProgressBar;
import android.widget.TextView;
import android.widget.Toast;

import androidx.webkit.WebViewCompat;
import androidx.webkit.WebViewFeature;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.InputStream;
import java.io.OutputStream;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashSet;
import java.util.LinkedHashSet;
import java.util.List;
import java.util.Locale;
import java.util.Set;

/**
 * App nativa Gestión Vías: abre la web app de Streamlit (Prueba_app3.py) a pantalla completa,
 * sin barra de navegador ni menús de Streamlit, con pantalla de carga propia y acceso a
 * GPS, cámara, archivos y descargas.
 */
public class MainActivity extends Activity {

    private static final int BLUE = Color.parseColor("#0B3B8A");
    private static final int REQ_FILE = 101;
    private static final int REQ_LOCATION = 102;
    private static final int REQ_STORAGE = 103;

    private static final long BUSY_AS_READY_MS = 8_000;   // si la primera carga tarda, mostrar igual
    private static final long SLOW_HINT_MS = 25_000;
    private static final long SPLASH_MAX_MS = 120_000;
    private static final long RELOAD_AFTER_BACKGROUND_MS = 30 * 60_000; // media hora fuera de la app
    private static final long RECONNECT_RELOAD_MS = 20_000;            // reconexión que no prospera

    private final Handler ui = new Handler(Looper.getMainLooper());

    private WebView web;
    private View splash;
    private TextView splashStatus;
    private ProgressBar busyBar;
    private TextView banner;
    private View errorView;
    private View topSpacer;
    private View bottomSpacer;

    private boolean appReady = false;
    private String lastState = "";
    private long pausedAt = 0;
    private boolean mainFrameError = false;
    private String injectJs = "";
    private String appHost = "";

    private ValueCallback<Uri[]> filePathCallback;
    private Uri cameraUri;
    private GeolocationPermissions.Callback geoCallback;
    private String geoOrigin;

    private final Runnable busyAsReady = this::markReady;
    private final Runnable slowHint = () -> {
        if (!appReady) setSplashText("Esto está tardando más de lo normal.\nRevisa tu señal; la app sigue intentando…");
    };
    private final Runnable splashMax = () -> {
        // Si la app de Streamlit Cloud sigue despertando, la pantalla de carga se queda:
        // nunca se muestra la página de "app dormida".
        if (isWaking()) {
            ui.postDelayed(this.splashMax, 15_000);
        } else {
            markReady();
        }
    };
    private final Runnable reconnectReload = () -> {
        if ("connecting".equals(lastState) && isOnline()) loadApp();
    };

    // ====================================================================== inicio

    @Override
    protected void onCreate(Bundle savedInstanceState) {
        super.onCreate(savedInstanceState);
        Window w = getWindow();
        w.addFlags(WindowManager.LayoutParams.FLAG_KEEP_SCREEN_ON); // la pantalla no se apaga

        Uri start = Uri.parse(BuildConfig.APP_URL);
        if (start.getHost() != null) appHost = start.getHost().toLowerCase(Locale.ROOT);
        injectJs = readAsset("gv_inject.js");

        setContentView(buildLayout());
        setupEdgeToEdge(w); // después de setContentView: antes la ventana aún no existe (crash)
        configureWebView();

        if (Build.VERSION.SDK_INT < Build.VERSION_CODES.Q
                && checkSelfPermission(Manifest.permission.WRITE_EXTERNAL_STORAGE) != PackageManager.PERMISSION_GRANTED) {
            requestPermissions(new String[]{Manifest.permission.WRITE_EXTERNAL_STORAGE}, REQ_STORAGE);
        }

        loadApp();
        checkWebViewVersion();
    }

    /** Streamlit necesita un motor web moderno; si el del teléfono es muy viejo, se ofrece actualizarlo. */
    private void checkWebViewVersion() {
        try {
            android.content.pm.PackageInfo wv = WebViewCompat.getCurrentWebViewPackage(this);
            if (wv == null || wv.versionName == null) return;
            int major = Integer.parseInt(wv.versionName.split("\\.")[0]);
            if (major >= 100) return;
            String pkg = wv.packageName;
            new android.app.AlertDialog.Builder(this)
                    .setTitle("Actualiza Android System WebView")
                    .setMessage("Este teléfono tiene un motor web antiguo (versión " + major
                            + ") y la app puede no cargar. Actualízalo gratis en Play Store y vuelve a abrir Gestión Vías.")
                    .setPositiveButton("Actualizar", (d, which) -> {
                        try {
                            startActivity(new Intent(Intent.ACTION_VIEW, Uri.parse("market://details?id=" + pkg)));
                        } catch (ActivityNotFoundException e) {
                            openExternal(new Intent(Intent.ACTION_VIEW,
                                    Uri.parse("https://play.google.com/store/apps/details?id=" + pkg)));
                        }
                    })
                    .setNegativeButton("Ahora no", null)
                    .show();
        } catch (Exception ignored) {
        }
    }

    private void setupEdgeToEdge(Window w) {
        w.setStatusBarColor(Color.TRANSPARENT);
        w.setNavigationBarColor(Color.TRANSPARENT);
        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.R) {
            w.setDecorFitsSystemWindows(false);
            WindowInsetsController c = w.getDecorView().getWindowInsetsController();
            if (c != null) {
                c.setSystemBarsAppearance(WindowInsetsController.APPEARANCE_LIGHT_NAVIGATION_BARS,
                        WindowInsetsController.APPEARANCE_LIGHT_NAVIGATION_BARS
                                | WindowInsetsController.APPEARANCE_LIGHT_STATUS_BARS);
            }
        } else {
            int flags = View.SYSTEM_UI_FLAG_LAYOUT_STABLE
                    | View.SYSTEM_UI_FLAG_LAYOUT_FULLSCREEN
                    | View.SYSTEM_UI_FLAG_LAYOUT_HIDE_NAVIGATION;
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.O) flags |= View.SYSTEM_UI_FLAG_LIGHT_NAVIGATION_BAR;
            w.getDecorView().setSystemUiVisibility(flags);
        }
    }

    private View buildLayout() {
        FrameLayout outer = new FrameLayout(this);
        outer.setBackgroundColor(Color.WHITE);

        LinearLayout column = new LinearLayout(this);
        column.setOrientation(LinearLayout.VERTICAL);
        outer.addView(column, match());

        topSpacer = new View(this);
        topSpacer.setBackgroundColor(BLUE);
        column.addView(topSpacer, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, 0));

        FrameLayout content = new FrameLayout(this);
        column.addView(content, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, 0, 1f));

        bottomSpacer = new View(this);
        // Android 7 no permite íconos oscuros en la barra de navegación: fondo azul para que se vean
        bottomSpacer.setBackgroundColor(Build.VERSION.SDK_INT >= Build.VERSION_CODES.O ? Color.WHITE : BLUE);
        column.addView(bottomSpacer, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, 0));

        web = new WebView(this);
        web.setBackgroundColor(Color.WHITE);
        content.addView(web, match());

        busyBar = new ProgressBar(this, null, android.R.attr.progressBarStyleHorizontal);
        busyBar.setIndeterminate(true);
        busyBar.setVisibility(View.GONE);
        FrameLayout.LayoutParams bp = new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, dp(6), Gravity.TOP);
        bp.topMargin = -dp(1);
        content.addView(busyBar, bp);

        banner = new TextView(this);
        banner.setTextColor(Color.WHITE);
        banner.setTextSize(13);
        banner.setGravity(Gravity.CENTER);
        banner.setPadding(dp(12), dp(8), dp(12), dp(8));
        banner.setBackgroundColor(Color.parseColor("#E65100"));
        banner.setVisibility(View.GONE);
        content.addView(banner, new FrameLayout.LayoutParams(
                ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.WRAP_CONTENT, Gravity.BOTTOM));

        errorView = buildErrorView();
        errorView.setVisibility(View.GONE);
        content.addView(errorView, match());

        splash = buildSplash();
        outer.addView(splash, match());

        outer.setOnApplyWindowInsetsListener((v, insets) -> {
            int top, bottom, left, right;
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.R) {
                Insets bars = insets.getInsets(WindowInsets.Type.systemBars() | WindowInsets.Type.displayCutout());
                Insets ime = insets.getInsets(WindowInsets.Type.ime());
                top = bars.top;
                bottom = Math.max(bars.bottom, ime.bottom);
                left = bars.left;
                right = bars.right;
            } else {
                top = insets.getSystemWindowInsetTop();
                bottom = insets.getSystemWindowInsetBottom();
                left = insets.getSystemWindowInsetLeft();
                right = insets.getSystemWindowInsetRight();
            }
            setHeight(topSpacer, top);
            setHeight(bottomSpacer, bottom);
            column.setPadding(left, 0, right, 0);
            return insets;
        });
        return outer;
    }

    private View buildSplash() {
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER);
        box.setBackgroundColor(BLUE);
        box.setClickable(true);

        ImageView logo = new ImageView(this);
        logo.setImageResource(R.drawable.ic_launcher_foreground);
        box.addView(logo, new LinearLayout.LayoutParams(dp(150), dp(150)));

        TextView title = new TextView(this);
        title.setText(R.string.app_name);
        title.setTextColor(Color.WHITE);
        title.setTextSize(26);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        title.setGravity(Gravity.CENTER);
        box.addView(title);

        TextView sub = new TextView(this);
        sub.setText("EFE · Tramo Malloco – Melipilla");
        sub.setTextColor(Color.parseColor("#C9D6F0"));
        sub.setTextSize(14);
        sub.setGravity(Gravity.CENTER);
        sub.setPadding(0, dp(4), 0, dp(36));
        box.addView(sub);

        ProgressBar spin = new ProgressBar(this);
        spin.setIndeterminate(true);
        if (spin.getIndeterminateDrawable() != null) spin.getIndeterminateDrawable().setTint(Color.WHITE);
        box.addView(spin, new LinearLayout.LayoutParams(dp(44), dp(44)));

        splashStatus = new TextView(this);
        splashStatus.setTextColor(Color.WHITE);
        splashStatus.setTextSize(14);
        splashStatus.setGravity(Gravity.CENTER);
        splashStatus.setPadding(dp(32), dp(18), dp(32), 0);
        box.addView(splashStatus);
        return box;
    }

    // ====================================================================== WebView

    @SuppressLint("SetJavaScriptEnabled")
    private void configureWebView() {
        WebSettings s = web.getSettings();
        s.setJavaScriptEnabled(true);
        s.setDomStorageEnabled(true);        // borradores y sesión recordada (localStorage)
        s.setDatabaseEnabled(true);
        s.setGeolocationEnabled(true);
        s.setMediaPlaybackRequiresUserGesture(false);
        s.setLoadWithOverviewMode(true);
        s.setUseWideViewPort(true);
        s.setSupportZoom(false);
        s.setBuiltInZoomControls(false);
        s.setTextZoom(100);
        s.setAllowFileAccess(false);
        s.setAllowContentAccess(true);
        s.setCacheMode(WebSettings.LOAD_DEFAULT);
        s.setUserAgentString(s.getUserAgentString() + " GestionViasApp/" + BuildConfig.VERSION_NAME);
        web.setOverScrollMode(View.OVER_SCROLL_NEVER);

        CookieManager cm = CookieManager.getInstance();
        cm.setAcceptCookie(true);
        cm.setAcceptThirdPartyCookies(web, true);

        installBridge();

        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                return handleUrl(request.getUrl());
            }

            @Override
            public void onPageStarted(WebView view, String url, android.graphics.Bitmap favicon) {
                mainFrameError = false;
            }

            @Override
            public void onPageFinished(WebView view, String url) {
                if (!mainFrameError) errorView.setVisibility(View.GONE);
                // Respaldo para WebView antiguos sin inyección al inicio del documento
                if (!injectJs.isEmpty()) view.evaluateJavascript(injectJs, null);
                CookieManager.getInstance().flush();
            }

            @Override
            public void onReceivedError(WebView view, WebResourceRequest request, WebResourceError error) {
                if (request.isForMainFrame()) {
                    mainFrameError = true;
                    errorView.setVisibility(View.VISIBLE);
                    hideSplashNow();
                }
            }

            @Override
            public boolean onRenderProcessGone(WebView view, RenderProcessGoneDetail detail) {
                // El sistema mató el motor web (poca memoria): se reinicia la pantalla limpia.
                Intent again = new Intent(MainActivity.this, MainActivity.class);
                again.addFlags(Intent.FLAG_ACTIVITY_NEW_TASK | Intent.FLAG_ACTIVITY_CLEAR_TASK);
                startActivity(again);
                finish();
                return true;
            }
        });

        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public void onGeolocationPermissionsShowPrompt(String origin, GeolocationPermissions.Callback callback) {
                if (hasLocationPermission()) {
                    callback.invoke(origin, true, false);
                } else {
                    geoOrigin = origin;
                    geoCallback = callback;
                    requestPermissions(new String[]{
                            Manifest.permission.ACCESS_FINE_LOCATION,
                            Manifest.permission.ACCESS_COARSE_LOCATION}, REQ_LOCATION);
                }
            }

            @Override
            public boolean onShowFileChooser(WebView webView, ValueCallback<Uri[]> callback,
                                             FileChooserParams params) {
                return openFileChooser(callback, params);
            }
        });

        web.setDownloadListener((url, userAgent, contentDisposition, mimeType, contentLength) ->
                handleDownload(url, userAgent, contentDisposition, mimeType));
    }

    /** Canal página → app nativa (estado de carga) y CSS/JS inyectado en cada frame. */
    @SuppressLint({"AddJavascriptInterface", "RequiresFeature"})
    private void installBridge() {
        Set<String> origins = new HashSet<>();
        origins.add("https://*.streamlit.app");
        if (!appHost.isEmpty()) origins.add("https://" + appHost);

        boolean listener = false;
        if (WebViewFeature.isFeatureSupported(WebViewFeature.WEB_MESSAGE_LISTENER)) {
            try {
                WebViewCompat.addWebMessageListener(web, "GVNative", origins,
                        (view, message, sourceOrigin, isMainFrame, replyProxy) -> {
                            String data = message.getData();
                            if (data != null) onPageState(data);
                        });
                listener = true;
            } catch (Exception ignored) {
            }
        }
        if (!listener) web.addJavascriptInterface(new StateBridge(), "GVNativeJI");

        if (!injectJs.isEmpty() && WebViewFeature.isFeatureSupported(WebViewFeature.DOCUMENT_START_SCRIPT)) {
            try {
                WebViewCompat.addDocumentStartJavaScript(web, injectJs, origins);
            } catch (Exception ignored) {
            }
        }
        web.addJavascriptInterface(new BlobBridge(), "AndroidBlob");
    }

    private class StateBridge {
        @JavascriptInterface
        public void postMessage(String state) {
            ui.post(() -> onPageState(state));
        }
    }

    private void loadApp() {
        appReady = false;
        errorView.setVisibility(View.GONE);
        banner.setVisibility(View.GONE);
        busyBar.setVisibility(View.GONE);
        splash.animate().cancel();
        splash.setAlpha(1f);
        splash.setVisibility(View.VISIBLE);
        setSplashText("Inicializando la app…");
        lastState = "";
        ui.removeCallbacks(busyAsReady);
        ui.removeCallbacks(slowHint);
        ui.removeCallbacks(splashMax);
        ui.removeCallbacks(reconnectReload);
        ui.postDelayed(slowHint, SLOW_HINT_MS);
        ui.postDelayed(splashMax, SPLASH_MAX_MS);
        web.loadUrl(BuildConfig.APP_URL);
    }

    // ====================================================================== estado de carga

    private boolean isWaking() {
        return "sleeping".equals(lastState) || "waking".equals(lastState);
    }

    private void onPageState(String state) {
        lastState = state;
        if (!"connecting".equals(state)) ui.removeCallbacks(reconnectReload);
        switch (state) {
            case "sleeping":
            case "waking":
                if (appReady) {
                    // Se durmió con la app abierta: se vuelve a la pantalla de carga mientras despierta.
                    appReady = false;
                    splash.animate().cancel();
                    splash.setAlpha(1f);
                    splash.setVisibility(View.VISIBLE);
                    banner.setVisibility(View.GONE);
                    busyBar.setVisibility(View.GONE);
                }
                setSplashText("Inicializando la app…\nla primera vez del día puede tardar hasta 1 minuto");
                break;
            case "loading":
                if (!appReady) setSplashText("Cargando tus datos…");
                break;
            case "connecting":
                if (appReady) {
                    ui.removeCallbacks(reconnectReload);
                    ui.postDelayed(reconnectReload, RECONNECT_RELOAD_MS);
                    banner.setText("Sin conexión con el servidor · reconectando…\nLo que llevas escrito queda guardado en el teléfono");
                    banner.setVisibility(View.VISIBLE);
                } else {
                    setSplashText("Inicializando la app…");
                }
                break;
            case "busy":
                banner.setVisibility(View.GONE);
                if (appReady) {
                    busyBar.setVisibility(View.VISIBLE);
                } else {
                    setSplashText("Cargando tus datos…");
                    ui.removeCallbacks(busyAsReady);
                    ui.postDelayed(busyAsReady, BUSY_AS_READY_MS);
                }
                break;
            case "idle":
                banner.setVisibility(View.GONE);
                busyBar.setVisibility(View.GONE);
                markReady();
                break;
            default:
                break;
        }
    }

    private void markReady() {
        ui.removeCallbacks(busyAsReady);
        ui.removeCallbacks(slowHint);
        ui.removeCallbacks(splashMax);
        if (appReady) return;
        appReady = true;
        splash.animate().alpha(0f).setDuration(350).withEndAction(() -> splash.setVisibility(View.GONE)).start();
    }

    private void hideSplashNow() {
        ui.removeCallbacks(busyAsReady);
        ui.removeCallbacks(slowHint);
        ui.removeCallbacks(splashMax);
        splash.animate().cancel();
        splash.setVisibility(View.GONE);
    }

    private void setSplashText(String t) {
        splashStatus.setText(t);
    }

    // ====================================================================== enlaces

    /** true = la URL se abre fuera de la app. */
    private boolean handleUrl(Uri uri) {
        String scheme = uri.getScheme() == null ? "" : uri.getScheme().toLowerCase(Locale.ROOT);
        if (scheme.equals("http") || scheme.equals("https")) {
            String host = uri.getHost() == null ? "" : uri.getHost().toLowerCase(Locale.ROOT);
            boolean inApp = host.equals(appHost)
                    || host.endsWith(".streamlit.app") || host.equals("streamlit.app")
                    || host.endsWith(".streamlit.io") || host.equals("streamlit.io");
            if (inApp) return false;
            openExternal(new Intent(Intent.ACTION_VIEW, uri));
            return true;
        }
        try {
            Intent intent = scheme.equals("intent")
                    ? Intent.parseUri(uri.toString(), Intent.URI_INTENT_SCHEME)
                    : new Intent(Intent.ACTION_VIEW, uri);
            openExternal(intent);
        } catch (Exception ignored) {
        }
        return true;
    }

    private void openExternal(Intent intent) {
        try {
            startActivity(intent);
        } catch (ActivityNotFoundException e) {
            toast("No hay una app para abrir este enlace");
        }
    }

    // ====================================================================== archivos / cámara

    private boolean openFileChooser(ValueCallback<Uri[]> callback, WebChromeClient.FileChooserParams params) {
        if (filePathCallback != null) filePathCallback.onReceiveValue(null);
        filePathCallback = callback;
        cameraUri = null;

        String[] mimes = acceptToMimes(params.getAcceptTypes());
        boolean wantsImages = mimes.length == 0;
        for (String m : mimes) if (m.startsWith("image/")) wantsImages = true;

        Intent pick = new Intent(Intent.ACTION_GET_CONTENT);
        pick.addCategory(Intent.CATEGORY_OPENABLE);
        pick.setType(mimes.length == 1 ? mimes[0] : "*/*");
        if (mimes.length > 1) pick.putExtra(Intent.EXTRA_MIME_TYPES, mimes);
        if (params.getMode() == WebChromeClient.FileChooserParams.MODE_OPEN_MULTIPLE) {
            pick.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
        }

        List<Intent> extra = new ArrayList<>();
        if (wantsImages) {
            Intent cam = buildCameraIntent();
            if (cam != null) extra.add(cam);
        }

        Intent chooser = Intent.createChooser(pick, "Tomar foto o elegir archivo");
        if (!extra.isEmpty()) chooser.putExtra(Intent.EXTRA_INITIAL_INTENTS, extra.toArray(new Intent[0]));

        try {
            startActivityForResult(chooser, REQ_FILE);
            return true;
        } catch (ActivityNotFoundException e) {
            filePathCallback = null;
            toast("No se pudo abrir el selector de archivos");
            return false;
        }
    }

    private Intent buildCameraIntent() {
        Intent cam = new Intent(MediaStore.ACTION_IMAGE_CAPTURE);
        if (cam.resolveActivity(getPackageManager()) == null) return null;
        if (Build.VERSION.SDK_INT < Build.VERSION_CODES.Q
                && checkSelfPermission(Manifest.permission.WRITE_EXTERNAL_STORAGE) != PackageManager.PERMISSION_GRANTED) {
            return null;
        }
        try {
            String name = "GV_" + new SimpleDateFormat("yyyyMMdd_HHmmss", Locale.US).format(new Date()) + ".jpg";
            ContentValues v = new ContentValues();
            v.put(MediaStore.Images.Media.DISPLAY_NAME, name);
            v.put(MediaStore.Images.Media.MIME_TYPE, "image/jpeg");
            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                v.put(MediaStore.Images.Media.RELATIVE_PATH, Environment.DIRECTORY_PICTURES + "/GestionVias");
            }
            cameraUri = getContentResolver().insert(MediaStore.Images.Media.EXTERNAL_CONTENT_URI, v);
            if (cameraUri == null) return null;
            cam.putExtra(MediaStore.EXTRA_OUTPUT, cameraUri);
            cam.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_READ_URI_PERMISSION);
            return cam;
        } catch (Exception e) {
            cameraUri = null;
            return null;
        }
    }

    /** Streamlit envía extensiones (".png,.jpg"); el selector de Android necesita tipos MIME. */
    private String[] acceptToMimes(String[] accept) {
        Set<String> out = new LinkedHashSet<>();
        if (accept != null) {
            for (String group : accept) {
                if (group == null) continue;
                for (String raw : group.split(",")) {
                    String t = raw.trim().toLowerCase(Locale.ROOT);
                    if (t.isEmpty()) continue;
                    if (t.contains("/")) {
                        out.add(t);
                    } else {
                        String ext = t.startsWith(".") ? t.substring(1) : t;
                        String mime = MimeTypeMap.getSingleton().getMimeTypeFromExtension(ext);
                        if (mime == null && ext.equals("csv")) mime = "text/csv";
                        if (mime != null) out.add(mime);
                    }
                }
            }
        }
        if (out.contains("text/csv")) {
            out.add("text/comma-separated-values");
            out.add("application/vnd.ms-excel");
            out.add("text/plain");
        }
        return out.toArray(new String[0]);
    }

    @Override
    protected void onActivityResult(int requestCode, int resultCode, Intent data) {
        if (requestCode != REQ_FILE) {
            super.onActivityResult(requestCode, resultCode, data);
            return;
        }
        Uri[] results = null;
        boolean cameraUsed = false;
        if (resultCode == RESULT_OK) {
            if (data != null && data.getClipData() != null) {
                int n = data.getClipData().getItemCount();
                results = new Uri[n];
                for (int i = 0; i < n; i++) results[i] = data.getClipData().getItemAt(i).getUri();
            } else if (data != null && data.getData() != null) {
                results = new Uri[]{data.getData()};
            } else if (cameraUri != null) {
                results = new Uri[]{cameraUri};
                cameraUsed = true;
            }
        }
        if (cameraUri != null && !cameraUsed) {
            try {
                getContentResolver().delete(cameraUri, null, null);
            } catch (Exception ignored) {
            }
        }
        cameraUri = null;
        if (filePathCallback != null) filePathCallback.onReceiveValue(results);
        filePathCallback = null;
    }

    // ====================================================================== descargas

    private void handleDownload(String url, String userAgent, String contentDisposition, String mimeType) {
        String fileName = URLUtil.guessFileName(url, contentDisposition, mimeType);
        try {
            if (url.startsWith("blob:")) {
                String js = "(function(){fetch('" + url.replace("'", "\\'") + "').then(r=>r.blob()).then(b=>{"
                        + "var fr=new FileReader();fr.onloadend=function(){"
                        + "AndroidBlob.save(fr.result,'" + fileName.replace("'", "") + "');};"
                        + "fr.readAsDataURL(b);}).catch(function(e){AndroidBlob.fail(String(e));});})();";
                web.evaluateJavascript(js, null);
            } else if (url.startsWith("data:")) {
                saveDataUrl(url, fileName);
            } else {
                DownloadManager.Request req = new DownloadManager.Request(Uri.parse(url));
                String cookies = CookieManager.getInstance().getCookie(url);
                if (cookies != null) req.addRequestHeader("Cookie", cookies);
                req.addRequestHeader("User-Agent", userAgent);
                if (mimeType != null) req.setMimeType(mimeType);
                req.setTitle(fileName);
                req.setNotificationVisibility(DownloadManager.Request.VISIBILITY_VISIBLE_NOTIFY_COMPLETED);
                req.setDestinationInExternalPublicDir(Environment.DIRECTORY_DOWNLOADS, fileName);
                DownloadManager dm = (DownloadManager) getSystemService(Context.DOWNLOAD_SERVICE);
                dm.enqueue(req);
                toast("Descargando " + fileName);
            }
        } catch (Exception e) {
            toast("No se pudo descargar: " + e.getMessage());
        }
    }

    private class BlobBridge {
        @JavascriptInterface
        public void save(String dataUrl, String fileName) {
            ui.post(() -> saveDataUrl(dataUrl, fileName));
        }

        @JavascriptInterface
        public void fail(String msg) {
            ui.post(() -> toast("No se pudo descargar: " + msg));
        }
    }

    private void saveDataUrl(String dataUrl, String fileName) {
        try {
            int comma = dataUrl.indexOf(',');
            String meta = dataUrl.substring(5, comma);
            String mime = meta.split(";")[0];
            if (mime.isEmpty()) mime = "application/octet-stream";
            byte[] bytes = meta.contains("base64")
                    ? Base64.decode(dataUrl.substring(comma + 1), Base64.DEFAULT)
                    : Uri.decode(dataUrl.substring(comma + 1)).getBytes("UTF-8");
            String name = (fileName == null || fileName.isEmpty()) ? "descarga" : fileName;

            if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.Q) {
                ContentValues v = new ContentValues();
                v.put(MediaStore.Downloads.DISPLAY_NAME, name);
                v.put(MediaStore.Downloads.MIME_TYPE, mime);
                v.put(MediaStore.Downloads.RELATIVE_PATH, Environment.DIRECTORY_DOWNLOADS);
                Uri uri = getContentResolver().insert(MediaStore.Downloads.EXTERNAL_CONTENT_URI, v);
                if (uri == null) throw new IllegalStateException("sin acceso a Descargas");
                try (OutputStream os = getContentResolver().openOutputStream(uri)) {
                    if (os == null) throw new IllegalStateException("sin acceso a Descargas");
                    os.write(bytes);
                }
            } else {
                File dir = Environment.getExternalStoragePublicDirectory(Environment.DIRECTORY_DOWNLOADS);
                if (!dir.exists()) dir.mkdirs();
                try (FileOutputStream os = new FileOutputStream(new File(dir, name))) {
                    os.write(bytes);
                }
            }
            toast("Guardado en Descargas: " + name);
        } catch (Exception e) {
            toast("No se pudo guardar: " + e.getMessage());
        }
    }

    // ====================================================================== permisos

    private boolean hasLocationPermission() {
        return checkSelfPermission(Manifest.permission.ACCESS_FINE_LOCATION) == PackageManager.PERMISSION_GRANTED
                || checkSelfPermission(Manifest.permission.ACCESS_COARSE_LOCATION) == PackageManager.PERMISSION_GRANTED;
    }

    @Override
    public void onRequestPermissionsResult(int requestCode, String[] permissions, int[] grantResults) {
        super.onRequestPermissionsResult(requestCode, permissions, grantResults);
        if (requestCode == REQ_LOCATION && geoCallback != null) {
            geoCallback.invoke(geoOrigin, hasLocationPermission(), false);
            geoCallback = null;
            geoOrigin = null;
        }
    }

    // ====================================================================== ciclo de vida

    @Override
    public void onBackPressed() {
        if (errorView.getVisibility() != View.VISIBLE && splash.getVisibility() != View.VISIBLE && web.canGoBack()) {
            web.goBack();
        } else {
            // Igual que una app nativa: se va al fondo sin cerrar, y al volver sigue donde estaba.
            moveTaskToBack(true);
        }
    }

    @Override
    protected void onResume() {
        super.onResume();
        web.onResume();
        // Tras mucho rato fuera, la sesión de Streamlit probablemente se cerró (o la app se
        // durmió): se recarga detrás de la pantalla de carga en vez de mostrar una página muerta.
        if (pausedAt > 0 && appReady && System.currentTimeMillis() - pausedAt > RELOAD_AFTER_BACKGROUND_MS
                && isOnline()) {
            loadApp();
        }
        pausedAt = 0;
    }

    @Override
    protected void onPause() {
        super.onPause();
        pausedAt = System.currentTimeMillis();
        CookieManager.getInstance().flush();
    }

    @Override
    protected void onDestroy() {
        ui.removeCallbacksAndMessages(null);
        if (web != null) {
            web.stopLoading();
            web.destroy();
        }
        super.onDestroy();
    }

    // ====================================================================== auxiliares

    private View buildErrorView() {
        LinearLayout box = new LinearLayout(this);
        box.setOrientation(LinearLayout.VERTICAL);
        box.setGravity(Gravity.CENTER);
        box.setBackgroundColor(Color.WHITE);
        box.setPadding(dp(32), dp(32), dp(32), dp(32));
        box.setClickable(true);

        TextView title = new TextView(this);
        title.setText("Sin conexión");
        title.setTextSize(22);
        title.setTypeface(Typeface.DEFAULT_BOLD);
        title.setTextColor(BLUE);
        title.setGravity(Gravity.CENTER);
        box.addView(title);

        TextView msg = new TextView(this);
        msg.setText("No se pudo cargar la app. Revisa tu señal o datos móviles e intenta de nuevo.\nTus borradores siguen guardados en el teléfono.");
        msg.setTextSize(15);
        msg.setTextColor(Color.DKGRAY);
        msg.setGravity(Gravity.CENTER);
        msg.setPadding(0, dp(12), 0, dp(24));
        box.addView(msg);

        Button retry = new Button(this);
        retry.setText("Reintentar");
        retry.setTextColor(Color.WHITE);
        retry.setAllCaps(false);
        GradientDrawable bg = new GradientDrawable();
        bg.setColor(BLUE);
        bg.setCornerRadius(dp(10));
        retry.setBackground(bg);
        retry.setPadding(dp(32), 0, dp(32), 0);
        retry.setOnClickListener(v -> {
            if (isOnline()) loadApp();
            else toast("Todavía sin conexión");
        });
        box.addView(retry, new LinearLayout.LayoutParams(ViewGroup.LayoutParams.WRAP_CONTENT, dp(48)));
        return box;
    }

    private boolean isOnline() {
        ConnectivityManager cm = (ConnectivityManager) getSystemService(Context.CONNECTIVITY_SERVICE);
        if (cm == null) return true;
        NetworkCapabilities nc = cm.getNetworkCapabilities(cm.getActiveNetwork());
        return nc != null && nc.hasCapability(NetworkCapabilities.NET_CAPABILITY_INTERNET);
    }

    private String readAsset(String name) {
        try (InputStream in = getAssets().open(name)) {
            ByteArrayOutputStream out = new ByteArrayOutputStream();
            byte[] buf = new byte[8192];
            int n;
            while ((n = in.read(buf)) > 0) out.write(buf, 0, n);
            return out.toString("UTF-8");
        } catch (Exception e) {
            return "";
        }
    }

    private static FrameLayout.LayoutParams match() {
        return new FrameLayout.LayoutParams(ViewGroup.LayoutParams.MATCH_PARENT, ViewGroup.LayoutParams.MATCH_PARENT);
    }

    private static void setHeight(View v, int h) {
        ViewGroup.LayoutParams lp = v.getLayoutParams();
        if (lp.height != h) {
            lp.height = h;
            v.setLayoutParams(lp);
        }
    }

    private int dp(int v) {
        return Math.round(v * getResources().getDisplayMetrics().density);
    }

    private void toast(String s) {
        Toast.makeText(this, s, Toast.LENGTH_LONG).show();
    }
}
