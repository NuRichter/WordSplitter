package io.github.nurichter.wordsplitter;

import android.app.Activity;
import android.content.ActivityNotFoundException;
import android.content.Intent;
import android.net.Uri;
import android.os.Bundle;
import android.util.Base64;
import android.webkit.JavascriptInterface;
import android.webkit.ValueCallback;
import android.webkit.WebChromeClient;
import android.webkit.WebResourceRequest;
import android.webkit.WebSettings;
import android.webkit.WebView;
import android.webkit.WebViewClient;

import java.io.OutputStream;

/**
 * Shows the browser version of WordSplitter, which is stored inside the app.
 * Documents are read and written through the system's file picker, so the app
 * never needs a permission and never touches the network.
 */
public class MainActivity extends Activity {
    private static final String PAGE = "file:///android_asset/index.html";
    private static final String DOCX =
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    private static final int PICK = 1;
    private static final int SAVE = 2;

    private WebView web;
    /** The page waits for the file the user picks. */
    private ValueCallback<Uri[]> picking;
    /** A result that waits for the place where it is saved. */
    private byte[] saving;

    @Override
    protected void onCreate(Bundle state) {
        super.onCreate(state);
        web = new WebView(this);
        WebSettings settings = web.getSettings();
        settings.setJavaScriptEnabled(true);
        settings.setDomStorageEnabled(true); // remembers language and theme
        web.setWebViewClient(new WebViewClient() {
            @Override
            public boolean shouldOverrideUrlLoading(WebView view, WebResourceRequest request) {
                return true; // the page never leaves itself
            }
        });
        web.setWebChromeClient(new WebChromeClient() {
            @Override
            public boolean onShowFileChooser(
                    WebView view, ValueCallback<Uri[]> callback, FileChooserParams params) {
                if (picking != null) {
                    picking.onReceiveValue(null);
                }
                picking = callback;
                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("*/*");
                // Some storage apps describe a .docx only as binary data.
                intent.putExtra(Intent.EXTRA_MIME_TYPES,
                        new String[] {DOCX, "application/octet-stream"});
                try {
                    startActivityForResult(intent, PICK);
                    return true;
                } catch (ActivityNotFoundException missing) {
                    picking = null;
                    return false;
                }
            }
        });
        web.addJavascriptInterface(new Bridge(), "WordSplitterAndroid");
        setContentView(web);
        if (state == null || web.restoreState(state) == null) {
            web.loadUrl(PAGE);
        }
    }

    @Override
    protected void onSaveInstanceState(Bundle state) {
        super.onSaveInstanceState(state);
        web.saveState(state);
    }

    @Override
    protected void onActivityResult(int request, int result, Intent data) {
        Uri chosen = result == RESULT_OK && data != null ? data.getData() : null;
        if (request == PICK && picking != null) {
            picking.onReceiveValue(chosen == null ? null : new Uri[] {chosen});
            picking = null;
        } else if (request == SAVE && saving != null) {
            byte[] bytes = saving;
            saving = null;
            if (chosen != null) {
                answer(write(chosen, bytes));
            }
        }
    }

    private boolean write(Uri target, byte[] bytes) {
        try (OutputStream out = getContentResolver().openOutputStream(target, "wt")) {
            if (out == null) {
                return false;
            }
            out.write(bytes);
            return true;
        } catch (Exception failed) {
            return false;
        }
    }

    /** Tells the page whether the file was saved. */
    private void answer(boolean saved) {
        web.evaluateJavascript(
                "window.androidSaved && window.androidSaved(" + saved + ")", null);
    }

    /** Back closes an open dialog first, as Escape does on a computer. */
    @Override
    public void onBackPressed() {
        String close = "(() => { const d = document.getElementById('dialog');"
                + " if (d && d.open) { d.close(); return true; } return false; })()";
        web.evaluateJavascript(close, new ValueCallback<String>() {
            @Override
            public void onReceiveValue(String closed) {
                if (!"true".equals(closed)) {
                    finish();
                }
            }
        });
    }

    @Override
    protected void onDestroy() {
        web.destroy();
        super.onDestroy();
    }

    /** What the page may ask of the app. */
    private final class Bridge {
        @JavascriptInterface
        public void save(final String name, String base64) {
            final byte[] bytes = Base64.decode(base64, Base64.DEFAULT);
            runOnUiThread(new Runnable() {
                @Override
                public void run() {
                    saving = bytes;
                    Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
                    intent.addCategory(Intent.CATEGORY_OPENABLE);
                    intent.setType(DOCX);
                    intent.putExtra(Intent.EXTRA_TITLE, name);
                    try {
                        startActivityForResult(intent, SAVE);
                    } catch (ActivityNotFoundException missing) {
                        saving = null;
                        answer(false);
                    }
                }
            });
        }
    }
}
