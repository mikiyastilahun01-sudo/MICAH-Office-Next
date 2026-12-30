package com.micah.office;

import android.content.Context;
import android.content.res.AssetManager;
import android.graphics.Bitmap;
import android.graphics.Canvas;
import android.graphics.ColorMatrix;
import android.graphics.ColorMatrixColorFilter;
import android.graphics.Paint;

import com.googlecode.tesseract.android.TessBaseAPI;

import java.io.BufferedInputStream;
import java.io.BufferedOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;

/**
 * 100% Offline Ethiopic (Amharic / Ge'ez) + English OCR Engine
 * powered by Tesseract4Android 4.9.0 with bundled tessdata_fast models.
 */
public class EthiopicOcrEngine {

    private static final String ASSET_TESS_DIR = "tessdata";
    private static final String[] MODEL_FILES = new String[] {
            "amh.traineddata",
            "eng.traineddata"
    };

    private final Context appContext;
    private final Object lock = new Object();

    private TessBaseAPI tessApi;
    private String loadedLanguage = "";
    private boolean modelsPrepared = false;

    public EthiopicOcrEngine(Context context) {
        this.appContext = context.getApplicationContext();
    }

    /**
     * Copies bundled .traineddata files from APK assets into internal storage once.
     */
    private File ensureModelsReady() throws IOException {
        File rootDir = new File(appContext.getFilesDir(), "tesseract");
        File tessDir = new File(rootDir, "tessdata");
        if (!tessDir.exists() && !tessDir.mkdirs()) {
            throw new IOException("Unable to create tesseract tessdata directory");
        }

        if (!modelsPrepared) {
            AssetManager assets = appContext.getAssets();
            for (String fileName : MODEL_FILES) {
                File target = new File(tessDir, fileName);
                if (target.exists() && target.length() > 10240) {
                    continue;
                }
                copyAssetAtomic(assets, ASSET_TESS_DIR + "/" + fileName, target);
            }
            modelsPrepared = true;
        }
        return rootDir;
    }

    private static void copyAssetAtomic(AssetManager assets, String assetPath, File dest) throws IOException {
        File tmp = new File(dest.getParentFile(), dest.getName() + ".tmp");
        try (InputStream in = new BufferedInputStream(assets.open(assetPath), 32768);
             OutputStream out = new BufferedOutputStream(new FileOutputStream(tmp), 32768)) {
            byte[] buf = new byte[32768];
            int len;
            while ((len = in.read(buf)) != -1) {
                out.write(buf, 0, len);
            }
            out.flush();
        }
        if (dest.exists()) {
            //noinspection ResultOfMethodCallIgnored
            dest.delete();
        }
        if (!tmp.renameTo(dest)) {
            throw new IOException("Failed to finalize OCR model file: " + dest.getName());
        }
    }

    /**
     * Normalizes requested language code to valid Tesseract language expression:
     * "amh", "eng", or "amh+eng" (default bilingual).
     */
    public static String normalizeLanguage(String lang) {
        if (lang == null) return "amh+eng";
        String clean = lang.trim().toLowerCase();
        if ("amh".equals(clean) || "am".equals(clean) || "ethiopic".equals(clean)) {
            return "amh";
        }
        if ("eng".equals(clean) || "en".equals(clean)) {
            return "eng";
        }
        return "amh+eng";
    }

    /**
     * Recognizes text from a Bitmap offline in Amharic, English, or bilingual mode.
     * Does NOT recycle the caller's Bitmap.
     */
    public String recognizeBitmap(Bitmap source, String requestedLang) throws IOException {
        if (source == null || source.isRecycled()) {
            throw new IOException("Invalid image for OCR");
        }

        String lang = normalizeLanguage(requestedLang);
        Bitmap prepared = preprocessForEthiopicOcr(source);

        synchronized (lock) {
            try {
                File dataRoot = ensureModelsReady();
                ensureEngineInitialized(dataRoot.getAbsolutePath(), lang);

                tessApi.setPageSegMode(TessBaseAPI.PageSegMode.PSM_AUTO);
                tessApi.setImage(prepared);
                String text = tessApi.getUTF8Text();
                tessApi.clear();
                return text != null ? text.trim() : "";
            } finally {
                if (prepared != source && !prepared.isRecycled()) {
                    prepared.recycle();
                }
            }
        }
    }

    private void ensureEngineInitialized(String dataPath, String lang) throws IOException {
        if (tessApi != null && lang.equals(loadedLanguage)) {
            return;
        }
        if (tessApi != null) {
            try {
                tessApi.recycle();
            } catch (Throwable ignored) {
            }
            tessApi = null;
            loadedLanguage = "";
        }

        TessBaseAPI api = new TessBaseAPI();
        boolean ok = api.init(dataPath, lang);
        if (!ok) {
            api.recycle();
            throw new IOException("Tesseract OCR init failed for language: " + lang);
        }
        this.tessApi = api;
        this.loadedLanguage = lang;
    }

    /**
     * Enhances sharpness and grayscale contrast so small Ethiopic/Ge'ez diacritics
     * recognize accurately offline.
     */
    private static Bitmap preprocessForEthiopicOcr(Bitmap src) {
        int w = src.getWidth();
        int h = src.getHeight();
        int longest = Math.max(w, h);

        float scale = 1.0f;
        if (longest < 1200) {
            scale = Math.min(2.0f, 1500.0f / Math.max(1, longest));
        } else if (longest > 2400) {
            scale = 2400.0f / longest;
        }

        int outW = Math.max(1, Math.round(w * scale));
        int outH = Math.max(1, Math.round(h * scale));

        Bitmap out = Bitmap.createBitmap(outW, outH, Bitmap.Config.ARGB_8888);
        Canvas canvas = new Canvas(out);
        canvas.drawColor(0xFFFFFFFF);

        // Grayscale + moderate contrast lift for paper documents
        ColorMatrix gray = new ColorMatrix();
        gray.setSaturation(0f);

        float contrast = 1.28f;
        float translate = (-0.5f * contrast + 0.5f) * 255f;
        ColorMatrix contrastMatrix = new ColorMatrix(new float[] {
                contrast, 0, 0, 0, translate,
                0, contrast, 0, 0, translate,
                0, 0, contrast, 0, translate,
                0, 0, 0, 1, 0
        });
        gray.postConcat(contrastMatrix);

        Paint paint = new Paint(Paint.ANTI_ALIAS_FLAG | Paint.FILTER_BITMAP_FLAG);
        paint.setColorFilter(new ColorMatrixColorFilter(gray));

        android.graphics.Rect dstRect = new android.graphics.Rect(0, 0, outW, outH);
        canvas.drawBitmap(src, null, dstRect, paint);
        return out;
    }

    public boolean areModelsBundled() {
        try {
            String[] list = appContext.getAssets().list(ASSET_TESS_DIR);
            if (list == null) return false;
            boolean hasAmh = false;
            for (String f : list) {
                if ("amh.traineddata".equals(f)) {
                    hasAmh = true;
                    break;
                }
            }
            return hasAmh;
        } catch (IOException e) {
            return false;
        }
    }

    public void release() {
        synchronized (lock) {
            if (tessApi != null) {
                try {
                    tessApi.recycle();
                } catch (Throwable ignored) {
                }
                tessApi = null;
                loadedLanguage = "";
            }
        }
    }
}
