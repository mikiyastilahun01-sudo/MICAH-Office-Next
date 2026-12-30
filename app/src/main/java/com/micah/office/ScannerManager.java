package com.micah.office;

import android.app.Activity;
import android.content.ContentResolver;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Matrix;
import android.net.Uri;
import android.os.Handler;
import android.os.Looper;
import android.util.Base64;
import android.util.Log;
import android.webkit.JavascriptInterface;
import android.webkit.WebView;

import androidx.activity.ComponentActivity;
import androidx.activity.result.ActivityResult;
import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.IntentSenderRequest;
import androidx.activity.result.contract.ActivityResultContracts;
import androidx.exifinterface.media.ExifInterface;

import com.google.android.gms.tasks.Tasks;
import com.google.gson.Gson;
import com.google.gson.GsonBuilder;
import com.google.mlkit.vision.common.InputImage;
import com.google.mlkit.vision.documentscanner.GmsDocumentScanner;
import com.google.mlkit.vision.documentscanner.GmsDocumentScannerOptions;
import com.google.mlkit.vision.documentscanner.GmsDocumentScanning;
import com.google.mlkit.vision.documentscanner.GmsDocumentScanningResult;
import com.google.mlkit.vision.text.Text;
import com.google.mlkit.vision.text.TextRecognition;
import com.google.mlkit.vision.text.TextRecognizer;
import com.google.mlkit.vision.text.latin.TextRecognizerOptions;

import java.io.BufferedInputStream;
import java.io.BufferedOutputStream;
import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.io.OutputStream;
import java.util.ArrayList;
import java.util.Collections;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

/**
 * Native Document Scanner & On-Device Offline OCR Manager for MICAH Office Next.
 * Powered by Google ML Kit Document Scanner API and bundled ML Kit Text Recognition.
 * All image processing, file copying, and OCR workloads execute on background threads.
 */
public class ScannerManager {

    private static final String TAG = "MicahScanBridge";
    private static final int IO_BUFFER_SIZE = 64 * 1024;
    private static final int PREVIEW_MAX_DIM = 900;
    private static final int OCR_MAX_DIM = 2000;

    private static final Gson GSON = new GsonBuilder().disableHtmlEscaping().create();

    private final ComponentActivity activity;
    private final WebView webView;
    private final PdfNativeBridge pdfBridge;
    private final Handler mainHandler = new Handler(Looper.getMainLooper());
    private final ExecutorService workerExecutor = Executors.newFixedThreadPool(2);
    private final TextRecognizer textRecognizer;

    private volatile String pendingScanRequestId;
    private final ActivityResultLauncher<IntentSenderRequest> scannerLauncher;

    public ScannerManager(ComponentActivity activity, WebView webView, PdfNativeBridge pdfBridge) {
        this.activity = activity;
        this.webView = webView;
        this.pdfBridge = pdfBridge;
        this.textRecognizer = TextRecognition.getClient(TextRecognizerOptions.DEFAULT_OPTIONS);

        this.scannerLauncher = activity.registerForActivityResult(
                new ActivityResultContracts.StartIntentSenderForResult(),
                this::onScannerResult
        );
    }

    // =========================================================================
    // JS Callback, Event Dispatch & Logging Helpers
    // =========================================================================

    private void logInfo(String msg) {
        FileBridge.recordNativeLog(webView, mainHandler, "INFO", TAG, msg);
    }

    private void logError(String msg, Throwable t) {
        String full = t != null ? (msg + " | " + t.getClass().getSimpleName() + ": " + t.getMessage()) : msg;
        FileBridge.recordNativeLog(webView, mainHandler, "ERROR", TAG, full);
    }

    private void dispatchResponse(String requestId, boolean success, Object data, String error) {
        if (requestId == null || requestId.isEmpty()) {
            return;
        }
        Map<String, Object> payload = new HashMap<>();
        payload.put("success", success);
        if (data != null) {
            payload.put("data", data);
        }
        if (error != null) {
            payload.put("error", error);
        }
        String reqJson = GSON.toJson(requestId);
        String payloadJson = GSON.toJson(payload).replace("\u2028", "\\u2028").replace("\u2029", "\\u2029");
        String js = "if(window.__micahNativeCallback){window.__micahNativeCallback(" + reqJson + "," + payloadJson + ");}";
        mainHandler.post(() -> {
            try {
                webView.evaluateJavascript(js, null);
            } catch (Throwable t) {
                Log.e(TAG, "Failed to dispatch scan callback: " + t.getMessage());
            }
        });
    }

    private void dispatchEvent(String eventName, Object data) {
        String nameJson = GSON.toJson(eventName);
        String dataJson = GSON.toJson(data).replace("\u2028", "\\u2028").replace("\u2029", "\\u2029");
        String js = "if(window.__micahNativeEvent){window.__micahNativeEvent(" + nameJson + "," + dataJson + ");}";
        mainHandler.post(() -> {
            try {
                webView.evaluateJavascript(js, null);
            } catch (Throwable t) {
                Log.e(TAG, "Failed to dispatch scan event: " + t.getMessage());
            }
        });
    }
    // =========================================================================
    // Google ML Kit Document Scanner (Camera + Edge Detection + Filters + PDF)
    // =========================================================================

    @JavascriptInterface
    public void startDocumentScan(String requestId, int pageLimit, boolean allowGalleryImport) {
        mainHandler.post(() -> {
            try {
                pendingScanRequestId = requestId;
                int safeLimit = Math.max(1, Math.min(pageLimit > 0 ? pageLimit : 50, 100));

                GmsDocumentScannerOptions options = new GmsDocumentScannerOptions.Builder()
                        .setGalleryImportAllowed(allowGalleryImport)
                        .setPageLimit(safeLimit)
                        .setResultFormats(
                                GmsDocumentScannerOptions.RESULT_FORMAT_JPEG,
                                GmsDocumentScannerOptions.RESULT_FORMAT_PDF
                        )
                        .setScannerMode(GmsDocumentScannerOptions.SCANNER_MODE_FULL)
                        .build();

                GmsDocumentScanner scanner = GmsDocumentScanning.getClient(options);
                scanner.getStartScanIntent(activity)
                        .addOnSuccessListener(intentSender -> {
                            try {
                                IntentSenderRequest req = new IntentSenderRequest.Builder(intentSender).build();
                                scannerLauncher.launch(req);
                            } catch (Throwable t) {
                                pendingScanRequestId = null;
                                logError("Failed to launch ML Kit Document Scanner intent", t);
                                dispatchResponse(requestId, false, null,
                                        "Could not launch document scanner: " + t.getMessage());
                            }
                        })
                        .addOnFailureListener(e -> {
                            pendingScanRequestId = null;
                            logError("ML Kit Document Scanner unavailable", e);
                            dispatchResponse(requestId, false, null,
                                    "ML Kit Document Scanner unavailable on this device: " + e.getMessage());
                        });
            } catch (Throwable t) {
                pendingScanRequestId = null;
                logError("startDocumentScan failed", t);
                dispatchResponse(requestId, false, null, "Scanner initialization failed: " + t.getMessage());
            }
        });
    }

    private void onScannerResult(ActivityResult result) {
        final String reqId = pendingScanRequestId;
        pendingScanRequestId = null;
        if (reqId == null) {
            return;
        }
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null) {
            Map<String, Object> cancelled = new HashMap<>();
            cancelled.put("cancelled", true);
            dispatchResponse(reqId, true, cancelled, null);
            return;
        }

        final GmsDocumentScanningResult scanResult =
                GmsDocumentScanningResult.fromActivityResultIntent(result.getData());
        if (scanResult == null) {
            dispatchResponse(reqId, false, null, "Document scanner returned empty result.");
            return;
        }

        workerExecutor.execute(() -> {
            try {
                File scansRoot = getScansDir();
                String batchId = "scan_" + System.currentTimeMillis();
                File batchDir = new File(scansRoot, batchId);
                if (!batchDir.exists() && !batchDir.mkdirs()) {
                    throw new IOException("Unable to create scan batch directory");
                }

                List<Object> pageEntries = new ArrayList<>();
                List<GmsDocumentScanningResult.Page> pages = scanResult.getPages();
                if (pages != null) {
                    int index = 1;
                    for (GmsDocumentScanningResult.Page page : pages) {
                        Uri pageUri = page.getImageUri();
                        File destFile = new File(batchDir, "page_" + index + "_" + UUID.randomUUID().toString().substring(0, 6) + ".jpg");
                        copyUriToFile(pageUri, destFile);

                        Map<String, Object> pageInfo = buildImagePreviewPayload(destFile, PREVIEW_MAX_DIM);
                        pageInfo.put("pageNumber", index);
                        pageEntries.add(pageInfo);
                        index++;
                    }
                }

                Map<String, Object> pdfInfo = null;
                GmsDocumentScanningResult.Pdf pdf = scanResult.getPdf();
                if (pdf != null && pdf.getUri() != null) {
                    File pdfFile = new File(batchDir, batchId + ".pdf");
                    copyUriToFile(pdf.getUri(), pdfFile);
                    pdfInfo = new HashMap<>();
                    pdfInfo.put("path", pdfFile.getAbsolutePath());
                    pdfInfo.put("name", pdfFile.getName());
                    pdfInfo.put("pageCount", pdf.getPageCount());
                    pdfInfo.put("size", pdfFile.length());
                }

                Map<String, Object> response = new HashMap<>();
                response.put("cancelled", false);
                response.put("batchId", batchId);
                response.put("pages", pageEntries);
                response.put("pdf", pdfInfo);

                logInfo("Document scan completed: " + pageEntries.size() + " page(s)");
                dispatchResponse(reqId, true, response, null);
            } catch (Throwable t) {
                logError("Failed to process ML Kit scan output", t);
                dispatchResponse(reqId, false, null, "Failed to save scanned pages: " + t.getMessage());
            }
        });
    }

    // =========================================================================
    // Scan Studio Image Loading, Saving Edited Crops/Filters & Cleanup
    // =========================================================================

    @JavascriptInterface
    public void loadImageDataUrl(String requestId, String uriOrPath, int maxDimension) {
        workerExecutor.execute(() -> {
            try {
                int maxDim = maxDimension > 0 ? Math.min(maxDimension, 2400) : 1600;
                Bitmap bmp = decodeSourceBitmap(uriOrPath, maxDim);
                if (bmp == null) {
                    throw new IOException("Unable to decode image");
                }
                try {
                    ByteArrayOutputStream baos = new ByteArrayOutputStream();
                    bmp.compress(Bitmap.CompressFormat.JPEG, 92, baos);
                    Map<String, Object> data = new HashMap<>();
                    data.put("path", uriOrPath);
                    data.put("width", bmp.getWidth());
                    data.put("height", bmp.getHeight());
                    data.put("dataUrl", "data:image/jpeg;base64," + Base64.encodeToString(baos.toByteArray(), Base64.NO_WRAP));
                    dispatchResponse(requestId, true, data, null);
                } finally {
                    bmp.recycle();
                }
            } catch (Throwable t) {
                logError("loadImageDataUrl failed for " + uriOrPath, t);
                dispatchResponse(requestId, false, null, "Failed to load image: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void saveEditedScanImage(String requestId, String base64DataUrl, String existingPath) {
        workerExecutor.execute(() -> {
            try {
                if (base64DataUrl == null || base64DataUrl.trim().isEmpty()) {
                    throw new IOException("Empty image payload");
                }
                String b64 = base64DataUrl;
                int comma = b64.indexOf(',');
                if (comma >= 0) {
                    b64 = b64.substring(comma + 1);
                }
                byte[] imageBytes = Base64.decode(b64, Base64.DEFAULT);

                File destFile;
                if (existingPath != null && !existingPath.trim().isEmpty() && isInsideAppStorage(existingPath)) {
                    destFile = new File(existingPath);
                    File parent = destFile.getParentFile();
                    if (parent != null && !parent.exists()) {
                        //noinspection ResultOfMethodCallIgnored
                        parent.mkdirs();
                    }
                } else {
                    File editedDir = new File(getScansDir(), "edited");
                    if (!editedDir.exists()) {
                        //noinspection ResultOfMethodCallIgnored
                        editedDir.mkdirs();
                    }
                    destFile = new File(editedDir, "page_" + System.currentTimeMillis() + "_" + UUID.randomUUID().toString().substring(0, 6) + ".jpg");
                }

                File tmpFile = new File(destFile.getParentFile(), destFile.getName() + ".tmp");
                try (FileOutputStream fos = new FileOutputStream(tmpFile)) {
                    fos.write(imageBytes);
                    fos.flush();
                }
                if (!tmpFile.renameTo(destFile)) {
                    try (InputStream in = new FileInputStream(tmpFile);
                         OutputStream out = new FileOutputStream(destFile)) {
                        copyStream(in, out);
                    }
                    //noinspection ResultOfMethodCallIgnored
                    tmpFile.delete();
                }

                Map<String, Object> payload = buildImagePreviewPayload(destFile, PREVIEW_MAX_DIM);
                dispatchResponse(requestId, true, payload, null);
            } catch (Throwable t) {
                logError("saveEditedScanImage failed", t);
                dispatchResponse(requestId, false, null, "Failed to save edited scan: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void deleteScanAsset(String requestId, String filePath) {
        workerExecutor.execute(() -> {
            boolean deleted = false;
            try {
                if (filePath != null && isInsideAppStorage(filePath)) {
                    File f = new File(filePath);
                    deleted = !f.exists() || f.delete();
                }
                dispatchResponse(requestId, true, Collections.singletonMap("deleted", deleted), null);
            } catch (Throwable t) {
                logError("deleteScanAsset failed", t);
                dispatchResponse(requestId, false, null, "Failed to delete scan asset: " + t.getMessage());
            }
        });
    }
    // =========================================================================
    // On-Device Offline OCR (Images & Multi-Page PDF -> Editable Word Text)
    // =========================================================================

    @JavascriptInterface
    public void recognizeTextFromImage(String requestId, String imageSource) {
        workerExecutor.execute(() -> {
            Bitmap bmp = null;
            try {
                bmp = decodeSourceBitmap(imageSource, OCR_MAX_DIM);
                if (bmp == null) {
                    throw new IOException("Unable to decode image for OCR");
                }
                InputImage inputImage = InputImage.fromBitmap(bmp, 0);
                Text result = Tasks.await(textRecognizer.process(inputImage));

                List<Object> blocks = new ArrayList<>();
                for (Text.TextBlock block : result.getTextBlocks()) {
                    Map<String, Object> b = new HashMap<>();
                    b.put("text", block.getText());
                    List<String> lines = new ArrayList<>();
                    for (Text.Line line : block.getLines()) {
                        lines.add(line.getText());
                    }
                    b.put("lines", lines);
                    blocks.add(b);
                }

                Map<String, Object> data = new HashMap<>();
                data.put("text", result.getText() != null ? result.getText() : "");
                data.put("blockCount", blocks.size());
                data.put("blocks", blocks);

                logInfo("Offline OCR extracted " + String.valueOf(data.get("text")).length() + " chars");
                dispatchResponse(requestId, true, data, null);
            } catch (Throwable t) {
                logError("recognizeTextFromImage failed", t);
                dispatchResponse(requestId, false, null, "Offline OCR failed: " + t.getMessage());
            } finally {
                if (bmp != null) {
                    bmp.recycle();
                }
            }
        });
    }

    @JavascriptInterface
    public void recognizeTextFromPdfPages(String requestId, String docId, int startPage, int endPage) {
        workerExecutor.execute(() -> {
            try {
                if (pdfBridge == null) {
                    throw new IllegalStateException("PDF bridge is not initialized");
                }
                int from = Math.max(0, startPage);
                int to = Math.max(from, endPage);
                int totalToProcess = (to - from) + 1;

                List<Object> pageTexts = new ArrayList<>(totalToProcess);
                StringBuilder combined = new StringBuilder();

                for (int i = from; i <= to; i++) {
                    File renderedPage = null;
                    Bitmap bmp = null;
                    try {
                        renderedPage = pdfBridge.renderPageToTempFileSync(docId, i, 1500);
                        bmp = BitmapFactory.decodeFile(renderedPage.getAbsolutePath());
                        String extracted = "";
                        if (bmp != null) {
                            InputImage input = InputImage.fromBitmap(bmp, 0);
                            Text ocrResult = Tasks.await(textRecognizer.process(input));
                            extracted = ocrResult.getText() != null ? ocrResult.getText().trim() : "";
                        }

                        Map<String, Object> entry = new HashMap<>();
                        entry.put("pageIndex", i);
                        entry.put("pageNumber", i + 1);
                        entry.put("text", extracted);
                        pageTexts.add(entry);

                        if (combined.length() > 0) {
                            combined.append("\n\n");
                        }
                        if (!extracted.isEmpty()) {
                            combined.append(extracted);
                        }

                        int done = (i - from) + 1;
                        Map<String, Object> progress = new HashMap<>();
                        progress.put("requestId", requestId);
                        progress.put("currentPage", i + 1);
                        progress.put("processed", done);
                        progress.put("total", totalToProcess);
                        progress.put("percent", Math.round((done * 100f) / totalToProcess));
                        dispatchEvent("ocrProgress", progress);
                    } finally {
                        if (bmp != null) {
                            bmp.recycle();
                        }
                        if (renderedPage != null) {
                            //noinspection ResultOfMethodCallIgnored
                            renderedPage.delete();
                        }
                    }
                }

                Map<String, Object> result = new HashMap<>();
                result.put("docId", docId);
                result.put("pageCount", pageTexts.size());
                result.put("fullText", combined.toString());
                result.put("pages", pageTexts);

                logInfo("PDF OCR completed for " + pageTexts.size() + " page(s)");
                dispatchResponse(requestId, true, result, null);
            } catch (Throwable t) {
                logError("recognizeTextFromPdfPages failed", t);
                dispatchResponse(requestId, false, null, "PDF text extraction failed: " + t.getMessage());
            }
        });
    }

    // =========================================================================
    // Internal Image Decoding & Storage Utilities
    // =========================================================================

    private File getScansDir() throws IOException {
        File dir = new File(activity.getFilesDir(), "scans");
        if (!dir.exists() && !dir.mkdirs()) {
            throw new IOException("Unable to create scans storage directory");
        }
        return dir;
    }

    private boolean isInsideAppStorage(String path) {
        try {
            String canonical = new File(path).getCanonicalPath();
            String filesCanonical = activity.getFilesDir().getCanonicalPath();
            String cacheCanonical = activity.getCacheDir().getCanonicalPath();
            return canonical.startsWith(filesCanonical) || canonical.startsWith(cacheCanonical);
        } catch (IOException e) {
            return false;
        }
    }

    private void copyUriToFile(Uri uri, File destFile) throws IOException {
        try (InputStream in = activity.getContentResolver().openInputStream(uri);
             OutputStream out = new BufferedOutputStream(new FileOutputStream(destFile), IO_BUFFER_SIZE)) {
            if (in == null) {
                throw new IOException("Unable to open scanned URI stream");
            }
            copyStream(in, out);
            out.flush();
        }
    }

    private Map<String, Object> buildImagePreviewPayload(File imageFile, int maxDim) throws IOException {
        BitmapFactory.Options bounds = new BitmapFactory.Options();
        bounds.inJustDecodeBounds = true;
        BitmapFactory.decodeFile(imageFile.getAbsolutePath(), bounds);

        int fullW = bounds.outWidth;
        int fullH = bounds.outHeight;

        Bitmap preview = decodeSourceBitmap(imageFile.getAbsolutePath(), maxDim);
        if (preview == null) {
            throw new IOException("Failed to decode preview for " + imageFile.getName());
        }
        try {
            ByteArrayOutputStream baos = new ByteArrayOutputStream();
            preview.compress(Bitmap.CompressFormat.JPEG, 82, baos);
            Map<String, Object> info = new HashMap<>();
            info.put("path", imageFile.getAbsolutePath());
            info.put("name", imageFile.getName());
            info.put("size", imageFile.length());
            info.put("width", fullW > 0 ? fullW : preview.getWidth());
            info.put("height", fullH > 0 ? fullH : preview.getHeight());
            info.put("previewDataUrl", "data:image/jpeg;base64," + Base64.encodeToString(baos.toByteArray(), Base64.NO_WRAP));
            return info;
        } finally {
            preview.recycle();
        }
    }

    private Bitmap decodeSourceBitmap(String source, int maxDim) throws IOException {
        if (source == null || source.trim().isEmpty()) {
            return null;
        }
        if (source.startsWith("data:image")) {
            int comma = source.indexOf(',');
            if (comma < 0) return null;
            byte[] bytes = Base64.decode(source.substring(comma + 1), Base64.DEFAULT);

            BitmapFactory.Options bounds = new BitmapFactory.Options();
            bounds.inJustDecodeBounds = true;
            BitmapFactory.decodeByteArray(bytes, 0, bytes.length, bounds);

            BitmapFactory.Options opts = new BitmapFactory.Options();
            opts.inSampleSize = computeSampleSize(bounds.outWidth, bounds.outHeight, maxDim);
            Bitmap bmp = BitmapFactory.decodeByteArray(bytes, 0, bytes.length, opts);
            return scaleAndRotate(bmp, maxDim, 0);
        }

        int rotation = 0;
        BitmapFactory.Options bounds = new BitmapFactory.Options();
        bounds.inJustDecodeBounds = true;

        if (source.startsWith("content://")) {
            Uri uri = Uri.parse(source);
            ContentResolver cr = activity.getContentResolver();
            try (InputStream exifIn = cr.openInputStream(uri)) {
                if (exifIn != null) rotation = readExifRotation(new ExifInterface(exifIn));
            } catch (Exception ignored) {
            }
            try (InputStream is = cr.openInputStream(uri)) {
                if (is == null) return null;
                BitmapFactory.decodeStream(is, null, bounds);
            }
            BitmapFactory.Options opts = new BitmapFactory.Options();
            opts.inSampleSize = computeSampleSize(bounds.outWidth, bounds.outHeight, maxDim);
            Bitmap bmp;
            try (InputStream is = cr.openInputStream(uri)) {
                if (is == null) return null;
                bmp = BitmapFactory.decodeStream(is, null, opts);
            }
            return scaleAndRotate(bmp, maxDim, rotation);
        } else {
            File file = FileBridge.resolveLocalFile(source);
            if (!file.exists()) return null;
            try {
                rotation = readExifRotation(new ExifInterface(file.getAbsolutePath()));
            } catch (Exception ignored) {
            }
            BitmapFactory.decodeFile(file.getAbsolutePath(), bounds);
            BitmapFactory.Options opts = new BitmapFactory.Options();
            opts.inSampleSize = computeSampleSize(bounds.outWidth, bounds.outHeight, maxDim);
            Bitmap bmp = BitmapFactory.decodeFile(file.getAbsolutePath(), opts);
            return scaleAndRotate(bmp, maxDim, rotation);
        }
    }

    private static int readExifRotation(ExifInterface exif) {
        int o = exif.getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL);
        if (o == ExifInterface.ORIENTATION_ROTATE_90) return 90;
        if (o == ExifInterface.ORIENTATION_ROTATE_180) return 180;
        if (o == ExifInterface.ORIENTATION_ROTATE_270) return 270;
        return 0;
    }

    private static int computeSampleSize(int w, int h, int maxDim) {
        int sample = 1;
        int longest = Math.max(w, h);
        while (longest / sample > maxDim * 2) {
            sample *= 2;
        }
        return sample;
    }

    private static Bitmap scaleAndRotate(Bitmap bmp, int maxDim, int rotation) {
        if (bmp == null) return null;
        float scale = 1f;
        int longest = Math.max(bmp.getWidth(), bmp.getHeight());
        if (longest > maxDim) {
            scale = (float) maxDim / (float) longest;
        }
        if (scale < 1f || rotation != 0) {
            Matrix m = new Matrix();
            if (scale < 1f) m.postScale(scale, scale);
            if (rotation != 0) m.postRotate(rotation);
            Bitmap transformed = Bitmap.createBitmap(bmp, 0, 0, bmp.getWidth(), bmp.getHeight(), m, true);
            if (transformed != bmp) {
                bmp.recycle();
            }
            return transformed;
        }
        return bmp;
    }

    private static void copyStream(InputStream in, OutputStream out) throws IOException {
        byte[] buf = new byte[IO_BUFFER_SIZE];
        int len;
        while ((len = in.read(buf)) != -1) {
            out.write(buf, 0, len);
        }
    }

    public void destroy() {
        try {
            textRecognizer.close();
        } catch (Throwable ignored) {
        }
        workerExecutor.shutdownNow();
    }
}
