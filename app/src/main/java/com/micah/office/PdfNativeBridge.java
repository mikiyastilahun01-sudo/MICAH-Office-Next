package com.micah.office;

import android.content.ContentResolver;
import android.content.Context;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Canvas;
import android.graphics.Color;
import android.graphics.Matrix;
import android.graphics.Rect;
import android.graphics.pdf.PdfDocument;
import android.graphics.pdf.PdfRenderer;
import android.net.Uri;
import android.os.Bundle;
import android.os.CancellationSignal;
import android.os.Handler;
import android.os.Looper;
import android.os.ParcelFileDescriptor;
import android.print.PageRange;
import android.print.PrintAttributes;
import android.print.PrintDocumentAdapter;
import android.print.PrintDocumentInfo;
import android.print.PrintManager;
import android.util.Base64;
import android.util.Log;
import android.webkit.JavascriptInterface;
import android.webkit.WebView;

import androidx.activity.ComponentActivity;
import androidx.exifinterface.media.ExifInterface;

import com.google.gson.Gson;
import com.google.gson.GsonBuilder;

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
import java.util.Comparator;
import java.util.HashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;
import java.util.concurrent.Future;

/**
 * High-performance Native PDF Engine for MICAH Office Next.
 * - Uses Android PdfRenderer on a dedicated background thread (prevents UI freezes & concurrency errors).
 * - Supports 1,000+ pages and 100MB+ files via lazy page rendering, bounded disk cache, and immediate bitmap recycling.
 * - Supports streaming PrintManager printing, multi-page PDF creation from images, and high-res page image export.
 */
public class PdfNativeBridge {

    private static final String TAG = "MicahPdfBridge";
    private static final int IO_BUFFER_SIZE = 64 * 1024;
    private static final int MAX_RENDER_WIDTH_PX = 2200;
    private static final long MAX_DISK_CACHE_BYTES = 60L * 1024L * 1024L;

    private static final Gson GSON = new GsonBuilder().disableHtmlEscaping().create();

    private final ComponentActivity activity;
    private final WebView webView;
    private final Handler mainHandler = new Handler(Looper.getMainLooper());

    private final ExecutorService pdfExecutor = Executors.newSingleThreadExecutor();
    private final ExecutorService exportExecutor = Executors.newSingleThreadExecutor();

    private final ConcurrentHashMap<String, PdfSession> openSessions = new ConcurrentHashMap<>();

    private static final class PdfSession {
        final String docId;
        final String sourceUri;
        final String fileName;
        final long fileSize;
        final ParcelFileDescriptor pfd;
        final PdfRenderer renderer;
        final File tempStreamCopy;
        final File pageCacheDir;

        PdfSession(String docId, String sourceUri, String fileName, long fileSize,
                   ParcelFileDescriptor pfd, PdfRenderer renderer, File tempStreamCopy, File pageCacheDir) {
            this.docId = docId;
            this.sourceUri = sourceUri;
            this.fileName = fileName;
            this.fileSize = fileSize;
            this.pfd = pfd;
            this.renderer = renderer;
            this.tempStreamCopy = tempStreamCopy;
            this.pageCacheDir = pageCacheDir;
        }
    }

    public PdfNativeBridge(ComponentActivity activity, WebView webView) {
        this.activity = activity;
        this.webView = webView;
    }

    // =========================================================================
    // JS Callback & Logging Helpers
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
                Log.e(TAG, "Failed to dispatch PDF callback: " + t.getMessage());
            }
        });
    }
    // =========================================================================
    // Native PDF Opening & Lazy Page Sizing
    // =========================================================================

    @JavascriptInterface
    public void openPdf(String requestId, String uriOrPath) {
        pdfExecutor.execute(() -> {
            ParcelFileDescriptor pfd = null;
            PdfRenderer renderer = null;
            File tempStreamCopy = null;
            try {
                if (uriOrPath == null || uriOrPath.trim().isEmpty()) {
                    throw new IOException("Empty PDF URI or path");
                }

                String fileName = "document.pdf";
                long fileSize = 0L;

                if (uriOrPath.startsWith("content://")) {
                    Uri uri = Uri.parse(uriOrPath);
                    fileName = queryDisplayName(uri);
                    try {
                        pfd = activity.getContentResolver().openFileDescriptor(uri, "r");
                        if (pfd != null) {
                            fileSize = Math.max(0L, pfd.getStatSize());
                            renderer = new PdfRenderer(pfd);
                        }
                    } catch (IOException | SecurityException nonSeekable) {
                        closeQuietly(pfd);
                        pfd = null;
                        tempStreamCopy = streamUriToTempPdf(uri);
                        fileSize = tempStreamCopy.length();
                        pfd = ParcelFileDescriptor.open(tempStreamCopy, ParcelFileDescriptor.MODE_READ_ONLY);
                        renderer = new PdfRenderer(pfd);
                    }
                    if (renderer == null) {
                        tempStreamCopy = streamUriToTempPdf(uri);
                        fileSize = tempStreamCopy.length();
                        pfd = ParcelFileDescriptor.open(tempStreamCopy, ParcelFileDescriptor.MODE_READ_ONLY);
                        renderer = new PdfRenderer(pfd);
                    }
                } else {
                    File file = FileBridge.resolveLocalFile(uriOrPath);
                    if (!file.exists()) {
                        throw new IOException("PDF file not found: " + file.getName());
                    }
                    fileName = file.getName();
                    fileSize = file.length();
                    pfd = ParcelFileDescriptor.open(file, ParcelFileDescriptor.MODE_READ_ONLY);
                    renderer = new PdfRenderer(pfd);
                }

                int pageCount = renderer.getPageCount();
                int firstW = 595;
                int firstH = 842;
                if (pageCount > 0) {
                    try (PdfRenderer.Page firstPage = renderer.openPage(0)) {
                        firstW = firstPage.getWidth();
                        firstH = firstPage.getHeight();
                    }
                }

                String docId = UUID.randomUUID().toString();
                File cacheDir = new File(new File(activity.getCacheDir(), "pdf_pages"), docId);
                if (!cacheDir.exists()) {
                    //noinspection ResultOfMethodCallIgnored
                    cacheDir.mkdirs();
                }

                PdfSession session = new PdfSession(
                        docId, uriOrPath, fileName, fileSize, pfd, renderer, tempStreamCopy, cacheDir
                );
                openSessions.put(docId, session);
                pruneDiskCacheIfNeeded();

                Map<String, Object> result = new HashMap<>();
                result.put("docId", docId);
                result.put("pageCount", pageCount);
                result.put("fileName", fileName);
                result.put("fileSize", fileSize);
                result.put("uri", uriOrPath);
                result.put("firstPageWidth", firstW);
                result.put("firstPageHeight", firstH);

                logInfo("Opened PDF: " + fileName + " (" + pageCount + " pages, " + (fileSize / 1024) + " KB)");
                dispatchResponse(requestId, true, result, null);
            } catch (Throwable t) {
                closeQuietly(renderer);
                closeQuietly(pfd);
                if (tempStreamCopy != null) {
                    //noinspection ResultOfMethodCallIgnored
                    tempStreamCopy.delete();
                }
                logError("openPdf failed for " + uriOrPath, t);
                dispatchResponse(requestId, false, null, "Unable to open PDF: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void getPageSizes(String requestId, String docId, int startPage, int count) {
        pdfExecutor.execute(() -> {
            PdfSession session = openSessions.get(docId);
            if (session == null) {
                dispatchResponse(requestId, false, null, "PDF session is closed or invalid.");
                return;
            }
            try {
                int total = session.renderer.getPageCount();
                int from = Math.max(0, startPage);
                int to = Math.min(total, from + Math.max(1, Math.min(count, 200)));
                List<Object> sizes = new ArrayList<>(to - from);

                for (int i = from; i < to; i++) {
                    try (PdfRenderer.Page page = session.renderer.openPage(i)) {
                        Map<String, Object> dim = new HashMap<>();
                        dim.put("pageIndex", i);
                        dim.put("width", page.getWidth());
                        dim.put("height", page.getHeight());
                        sizes.add(dim);
                    }
                }

                Map<String, Object> data = new HashMap<>();
                data.put("docId", docId);
                data.put("totalPages", total);
                data.put("sizes", sizes);
                dispatchResponse(requestId, true, data, null);
            } catch (Throwable t) {
                logError("getPageSizes failed for doc " + docId, t);
                dispatchResponse(requestId, false, null, "Failed to read page dimensions: " + t.getMessage());
            }
        });
    }
    // =========================================================================
    // On-Demand Page Rendering, High-Res Page Export & Session Closing
    // =========================================================================

    @JavascriptInterface
    public void renderPage(String requestId, String docId, int pageIndex, int targetWidthPx, boolean isThumbnail) {
        pdfExecutor.execute(() -> {
            PdfSession session = openSessions.get(docId);
            if (session == null) {
                dispatchResponse(requestId, false, null, "PDF session is closed or invalid.");
                return;
            }
            try {
                int total = session.renderer.getPageCount();
                if (pageIndex < 0 || pageIndex >= total) {
                    dispatchResponse(requestId, false, null, "Page index out of range: " + pageIndex);
                    return;
                }

                int clampedWidth = Math.max(120, Math.min(targetWidthPx, MAX_RENDER_WIDTH_PX));
                int quality = isThumbnail ? 65 : 86;
                File cachedFile = new File(session.pageCacheDir,
                        String.format(Locale.US, "p_%d_w%d_q%d.jpg", pageIndex, clampedWidth, quality));

                byte[] jpegBytes;
                int renderWidth;
                int renderHeight;
                int origWidth;
                int origHeight;

                if (cachedFile.exists() && cachedFile.length() > 0) {
                    jpegBytes = readFileBytes(cachedFile);
                    //noinspection ResultOfMethodCallIgnored
                    cachedFile.setLastModified(System.currentTimeMillis());

                    BitmapFactory.Options opts = new BitmapFactory.Options();
                    opts.inJustDecodeBounds = true;
                    BitmapFactory.decodeByteArray(jpegBytes, 0, jpegBytes.length, opts);
                    renderWidth = opts.outWidth;
                    renderHeight = opts.outHeight;
                    origWidth = renderWidth;
                    origHeight = renderHeight;
                } else {
                    RenderResult rendered = renderPageInternal(session.renderer, pageIndex, clampedWidth, quality);
                    jpegBytes = rendered.jpegBytes;
                    renderWidth = rendered.renderWidth;
                    renderHeight = rendered.renderHeight;
                    origWidth = rendered.origWidth;
                    origHeight = rendered.origHeight;

                    try (FileOutputStream fos = new FileOutputStream(cachedFile)) {
                        fos.write(jpegBytes);
                    } catch (IOException ignored) {
                    }
                }

                Map<String, Object> data = new HashMap<>();
                data.put("docId", docId);
                data.put("pageIndex", pageIndex);
                data.put("width", renderWidth);
                data.put("height", renderHeight);
                data.put("originalWidth", origWidth);
                data.put("originalHeight", origHeight);
                data.put("isThumbnail", isThumbnail);
                data.put("dataUrl", "data:image/jpeg;base64," + Base64.encodeToString(jpegBytes, Base64.NO_WRAP));

                dispatchResponse(requestId, true, data, null);
            } catch (Throwable t) {
                logError("renderPage failed (page " + pageIndex + ")", t);
                dispatchResponse(requestId, false, null, "Failed to render page " + (pageIndex + 1) + ": " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void exportPdfPageAsImage(String requestId, String docId, int pageIndex, int targetWidthPx) {
        pdfExecutor.execute(() -> {
            PdfSession session = openSessions.get(docId);
            if (session == null) {
                dispatchResponse(requestId, false, null, "PDF session is closed or invalid.");
                return;
            }
            try {
                int total = session.renderer.getPageCount();
                if (pageIndex < 0 || pageIndex >= total) {
                    dispatchResponse(requestId, false, null, "Page index out of range.");
                    return;
                }

                int clampedWidth = Math.max(400, Math.min(targetWidthPx, MAX_RENDER_WIDTH_PX));
                RenderResult rendered = renderPageInternal(session.renderer, pageIndex, clampedWidth, 92);

                File exportDir = new File(activity.getCacheDir(), "pdf_exports");
                if (!exportDir.exists()) {
                    //noinspection ResultOfMethodCallIgnored
                    exportDir.mkdirs();
                }
                File outFile = new File(exportDir, "page_" + (pageIndex + 1) + "_" + System.currentTimeMillis() + ".jpg");
                try (FileOutputStream fos = new FileOutputStream(outFile)) {
                    fos.write(rendered.jpegBytes);
                }

                Map<String, Object> data = new HashMap<>();
                data.put("docId", docId);
                data.put("pageIndex", pageIndex);
                data.put("path", outFile.getAbsolutePath());
                data.put("width", rendered.renderWidth);
                data.put("height", rendered.renderHeight);
                data.put("dataUrl", "data:image/jpeg;base64," + Base64.encodeToString(rendered.jpegBytes, Base64.NO_WRAP));
                dispatchResponse(requestId, true, data, null);
            } catch (Throwable t) {
                logError("exportPdfPageAsImage failed", t);
                dispatchResponse(requestId, false, null, "Failed to export page image: " + t.getMessage());
            }
        });
    }

    /**
     * Synchronous helper called from ScannerManager's background thread
     * to render a PDF page to a temporary high-res JPEG file for offline ML Kit OCR.
     */
    public File renderPageToTempFileSync(String docId, int pageIndex, int targetWidthPx) throws Exception {
        Future<File> future = pdfExecutor.submit(() -> {
            PdfSession session = openSessions.get(docId);
            if (session == null) {
                throw new IOException("PDF session not open");
            }
            int clampedWidth = Math.max(800, Math.min(targetWidthPx, MAX_RENDER_WIDTH_PX));
            RenderResult rendered = renderPageInternal(session.renderer, pageIndex, clampedWidth, 92);

            File ocrDir = new File(activity.getCacheDir(), "ocr_tmp");
            if (!ocrDir.exists()) {
                //noinspection ResultOfMethodCallIgnored
                ocrDir.mkdirs();
            }
            File tmp = new File(ocrDir, "pdf_p" + pageIndex + "_" + System.currentTimeMillis() + ".jpg");
            try (FileOutputStream fos = new FileOutputStream(tmp)) {
                fos.write(rendered.jpegBytes);
            }
            return tmp;
        });
        return future.get();
    }

    @JavascriptInterface
    public void closePdf(String requestId, String docId) {
        pdfExecutor.execute(() -> {
            closeSessionInternal(docId);
            dispatchResponse(requestId, true, Collections.singletonMap("closed", true), null);
        });
    }

    private void closeSessionInternal(String docId) {
        if (docId == null) return;
        PdfSession session = openSessions.remove(docId);
        if (session == null) return;

        closeQuietly(session.renderer);
        closeQuietly(session.pfd);
        if (session.tempStreamCopy != null) {
            //noinspection ResultOfMethodCallIgnored
            session.tempStreamCopy.delete();
        }
        deleteDirectoryRecursive(session.pageCacheDir);
    }
    // =========================================================================
    // Native Multi-Page PDF Creation from Images (Scan Studio / Slides / Photos)
    // =========================================================================

    @JavascriptInterface
    public void createPdfFromImages(String requestId, String imageSourcesJson,
                                    String outputTargetUri, String fileName, String pageSizeMode) {
        exportExecutor.execute(() -> {
            PdfDocument pdfDoc = new PdfDocument();
            File tempOut = null;
            try {
                String[] sources = GSON.fromJson(imageSourcesJson, String[].class);
                if (sources == null || sources.length == 0) {
                    throw new IOException("No images provided for PDF creation");
                }

                String mode = (pageSizeMode != null && !pageSizeMode.isEmpty())
                        ? pageSizeMode.toUpperCase(Locale.US) : "A4";
                int pageNum = 1;

                for (String source : sources) {
                    if (source == null || source.trim().isEmpty()) continue;

                    Bitmap bmp = decodeImageSourceSafe(source, 1800);
                    if (bmp == null) continue;

                    try {
                        int pageW;
                        int pageH;
                        if ("LETTER".equals(mode)) {
                            pageW = 612;
                            pageH = 792;
                        } else if ("FIT".equals(mode)) {
                            pageW = 595;
                            pageH = Math.max(200, Math.round(595f * ((float) bmp.getHeight() / (float) bmp.getWidth())));
                        } else {
                            if (bmp.getWidth() > bmp.getHeight() && "A4_AUTO".equals(mode)) {
                                pageW = 842;
                                pageH = 595;
                            } else {
                                pageW = 595;
                                pageH = 842;
                            }
                        }

                        PdfDocument.PageInfo pageInfo = new PdfDocument.PageInfo.Builder(pageW, pageH, pageNum++).create();
                        PdfDocument.Page page = pdfDoc.startPage(pageInfo);
                        Canvas canvas = page.getCanvas();
                        canvas.drawColor(Color.WHITE);

                        float scale = Math.min((float) pageW / (float) bmp.getWidth(),
                                (float) pageH / (float) bmp.getHeight());
                        int drawW = Math.round(bmp.getWidth() * scale);
                        int drawH = Math.round(bmp.getHeight() * scale);
                        int left = (pageW - drawW) / 2;
                        int top = (pageH - drawH) / 2;

                        Rect destRect = new Rect(left, top, left + drawW, top + drawH);
                        canvas.drawBitmap(bmp, null, destRect, null);
                        pdfDoc.finishPage(page);
                    } finally {
                        bmp.recycle();
                    }
                }

                if (pageNum == 1) {
                    throw new IOException("No valid images could be decoded for PDF export");
                }

                String safeName = (fileName != null && !fileName.trim().isEmpty())
                        ? fileName.replaceAll("[\\\\/:*?\"<>|]", "_")
                        : ("MICAH_Scan_" + System.currentTimeMillis() + ".pdf");
                if (!safeName.toLowerCase(Locale.US).endsWith(".pdf")) {
                    safeName += ".pdf";
                }

                File exportDir = new File(activity.getFilesDir(), "exports");
                if (!exportDir.exists() && !exportDir.mkdirs()) {
                    throw new IOException("Unable to create exports folder");
                }
                tempOut = new File(exportDir, safeName + ".tmp");
                try (OutputStream fos = new BufferedOutputStream(new FileOutputStream(tempOut), IO_BUFFER_SIZE)) {
                    pdfDoc.writeTo(fos);
                    fos.flush();
                }

                String finalUri;
                long finalSize = tempOut.length();

                if (outputTargetUri != null && !outputTargetUri.trim().isEmpty() && outputTargetUri.startsWith("content://")) {
                    Uri destUri = Uri.parse(outputTargetUri);
                    try (InputStream in = new BufferedInputStream(new FileInputStream(tempOut), IO_BUFFER_SIZE);
                         OutputStream out = new BufferedOutputStream(openTruncatingOutputStream(destUri), IO_BUFFER_SIZE)) {
                        copyStream(in, out);
                        out.flush();
                    }
                    finalUri = outputTargetUri;
                    //noinspection ResultOfMethodCallIgnored
                    tempOut.delete();
                } else {
                    File finalFile = new File(exportDir, safeName);
                    if (!tempOut.renameTo(finalFile)) {
                        try (InputStream in = new FileInputStream(tempOut);
                             OutputStream out = new FileOutputStream(finalFile)) {
                            copyStream(in, out);
                        }
                        //noinspection ResultOfMethodCallIgnored
                        tempOut.delete();
                    }
                    finalUri = finalFile.getAbsolutePath();
                }

                Map<String, Object> result = new HashMap<>();
                result.put("uri", finalUri);
                result.put("name", safeName);
                result.put("size", finalSize);
                result.put("pageCount", pageNum - 1);
                result.put("mimeType", "application/pdf");

                logInfo("Created PDF: " + safeName + " (" + (pageNum - 1) + " pages)");
                dispatchResponse(requestId, true, result, null);
            } catch (Throwable t) {
                if (tempOut != null) {
                    //noinspection ResultOfMethodCallIgnored
                    tempOut.delete();
                }
                logError("createPdfFromImages failed", t);
                dispatchResponse(requestId, false, null, "Failed to create PDF: " + t.getMessage());
            } finally {
                pdfDoc.close();
            }
        });
    }

    // =========================================================================
    // Native Streaming PDF Print & WebView HTML Print-to-PDF
    // =========================================================================

    @JavascriptInterface
    public void printPdfFile(String requestId, String uriOrPath, String jobName) {
        mainHandler.post(() -> {
            try {
                PrintManager printManager = (PrintManager) activity.getSystemService(Context.PRINT_SERVICE);
                if (printManager == null) {
                    dispatchResponse(requestId, false, null, "Print service is unavailable on this device.");
                    return;
                }
                String safeJob = (jobName != null && !jobName.trim().isEmpty()) ? jobName : "MICAH Document";
                PrintDocumentAdapter adapter = new StreamingPdfPrintAdapter(activity, uriOrPath, safeJob);
                printManager.print(safeJob, adapter, new PrintAttributes.Builder().build());
                dispatchResponse(requestId, true, Collections.singletonMap("started", true), null);
            } catch (Throwable t) {
                logError("printPdfFile failed", t);
                dispatchResponse(requestId, false, null, "Unable to print PDF: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void printCurrentWebView(String requestId, String jobName) {
        mainHandler.post(() -> {
            try {
                PrintManager printManager = (PrintManager) activity.getSystemService(Context.PRINT_SERVICE);
                if (printManager == null) {
                    dispatchResponse(requestId, false, null, "Print service is unavailable on this device.");
                    return;
                }
                String safeJob = (jobName != null && !jobName.trim().isEmpty()) ? jobName : "MICAH Office Document";
                PrintDocumentAdapter adapter = webView.createPrintDocumentAdapter(safeJob);
                printManager.print(safeJob, adapter, new PrintAttributes.Builder().build());
                dispatchResponse(requestId, true, Collections.singletonMap("started", true), null);
            } catch (Throwable t) {
                logError("printCurrentWebView failed", t);
                dispatchResponse(requestId, false, null, "Unable to start Print / Save as PDF: " + t.getMessage());
            }
        });
    }

    /**
     * Streams PDF bytes directly to Android's PrintManager in 64KB chunks (100MB+ safe).
     */
    private static final class StreamingPdfPrintAdapter extends PrintDocumentAdapter {
        private final Context context;
        private final String uriOrPath;
        private final String jobName;

        StreamingPdfPrintAdapter(Context context, String uriOrPath, String jobName) {
            this.context = context.getApplicationContext();
            this.uriOrPath = uriOrPath;
            this.jobName = jobName;
        }

        @Override
        public void onLayout(PrintAttributes oldAttributes, PrintAttributes newAttributes,
                             CancellationSignal cancellationSignal, LayoutResultCallback callback, Bundle extras) {
            if (cancellationSignal.isCanceled()) {
                callback.onLayoutCancelled();
                return;
            }
            PrintDocumentInfo info = new PrintDocumentInfo.Builder(jobName)
                    .setContentType(PrintDocumentInfo.CONTENT_TYPE_DOCUMENT)
                    .setPageCount(PrintDocumentInfo.PAGE_COUNT_UNKNOWN)
                    .build();
            callback.onLayoutFinished(info, true);
        }

        @Override
        public void onWrite(PageRange[] pages, ParcelFileDescriptor destination,
                            CancellationSignal cancellationSignal, WriteResultCallback callback) {
            InputStream in = null;
            OutputStream out = null;
            try {
                if (uriOrPath.startsWith("content://")) {
                    in = context.getContentResolver().openInputStream(Uri.parse(uriOrPath));
                } else {
                    in = new FileInputStream(FileBridge.resolveLocalFile(uriOrPath));
                }
                if (in == null) {
                    callback.onWriteFailed("Unable to open PDF source stream.");
                    return;
                }
                out = new BufferedOutputStream(new FileOutputStream(destination.getFileDescriptor()), IO_BUFFER_SIZE);
                byte[] buffer = new byte[IO_BUFFER_SIZE];
                int read;
                while ((read = in.read(buffer)) != -1) {
                    if (cancellationSignal.isCanceled()) {
                        callback.onWriteCancelled();
                        return;
                    }
                    out.write(buffer, 0, read);
                }
                out.flush();
                callback.onWriteFinished(new PageRange[]{PageRange.ALL_PAGES});
            } catch (Throwable t) {
                callback.onWriteFailed("Print failed: " + t.getMessage());
            } finally {
                closeQuietly(in);
                closeQuietly(out);
            }
        }
    }
    // =========================================================================
    // Internal Rendering, Decoding & Cache Management
    // =========================================================================

    private static final class RenderResult {
        final byte[] jpegBytes;
        final int renderWidth;
        final int renderHeight;
        final int origWidth;
        final int origHeight;

        RenderResult(byte[] jpegBytes, int renderWidth, int renderHeight, int origWidth, int origHeight) {
            this.jpegBytes = jpegBytes;
            this.renderWidth = renderWidth;
            this.renderHeight = renderHeight;
            this.origWidth = origWidth;
            this.origHeight = origHeight;
        }
    }

    private RenderResult renderPageInternal(PdfRenderer renderer, int pageIndex, int targetWidthPx, int quality) {
        try (PdfRenderer.Page page = renderer.openPage(pageIndex)) {
            int origW = Math.max(1, page.getWidth());
            int origH = Math.max(1, page.getHeight());

            float aspect = (float) origH / (float) origW;
            int outW = targetWidthPx;
            int outH = Math.max(1, Math.round(outW * aspect));

            int maxHeightPx = 3600;
            if (outH > maxHeightPx) {
                outH = maxHeightPx;
                outW = Math.max(1, Math.round(outH / aspect));
            }

            Bitmap bitmap = Bitmap.createBitmap(outW, outH, Bitmap.Config.ARGB_8888);
            try {
                Canvas canvas = new Canvas(bitmap);
                canvas.drawColor(Color.WHITE);
                page.render(bitmap, null, null, PdfRenderer.Page.RENDER_MODE_FOR_DISPLAY);

                ByteArrayOutputStream baos = new ByteArrayOutputStream();
                bitmap.compress(Bitmap.CompressFormat.JPEG, quality, baos);
                return new RenderResult(baos.toByteArray(), outW, outH, origW, origH);
            } finally {
                bitmap.recycle();
            }
        }
    }

    private Bitmap decodeImageSourceSafe(String source, int maxDim) throws IOException {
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
            return scaleDownIfNeeded(bmp, maxDim, 0);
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
            return scaleDownIfNeeded(bmp, maxDim, rotation);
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
            return scaleDownIfNeeded(bmp, maxDim, rotation);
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

    private static Bitmap scaleDownIfNeeded(Bitmap bmp, int maxDim, int rotation) {
        if (bmp == null) return null;
        float scale = 1f;
        int curMax = Math.max(bmp.getWidth(), bmp.getHeight());
        if (curMax > maxDim) {
            scale = (float) maxDim / (float) curMax;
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

    private File streamUriToTempPdf(Uri uri) throws IOException {
        File dir = new File(activity.getCacheDir(), "pdf_streams");
        if (!dir.exists() && !dir.mkdirs()) {
            throw new IOException("Unable to create PDF stream cache directory");
        }
        File temp = new File(dir, "stream_" + UUID.randomUUID() + ".pdf");
        try (InputStream in = activity.getContentResolver().openInputStream(uri);
             OutputStream out = new BufferedOutputStream(new FileOutputStream(temp), IO_BUFFER_SIZE)) {
            if (in == null) {
                throw new IOException("Unable to open PDF input stream");
            }
            copyStream(in, out);
            out.flush();
        }
        return temp;
    }

    private OutputStream openTruncatingOutputStream(Uri uri) throws IOException {
        ContentResolver cr = activity.getContentResolver();
        try {
            OutputStream os = cr.openOutputStream(uri, "wt");
            if (os != null) return os;
        } catch (Exception ignored) {
        }
        OutputStream os = cr.openOutputStream(uri);
        if (os == null) {
            throw new IOException("Unable to open output stream for PDF destination");
        }
        return os;
    }

    private String queryDisplayName(Uri uri) {
        try (android.database.Cursor c = activity.getContentResolver().query(
                uri, new String[]{android.provider.OpenableColumns.DISPLAY_NAME}, null, null, null)) {
            if (c != null && c.moveToFirst()) {
                String name = c.getString(0);
                if (name != null && !name.isEmpty()) return name;
            }
        } catch (Exception ignored) {
        }
        String seg = uri.getLastPathSegment();
        return (seg != null && !seg.isEmpty()) ? seg : "document.pdf";
    }

    private void pruneDiskCacheIfNeeded() {
        File root = new File(activity.getCacheDir(), "pdf_pages");
        if (!root.exists()) return;

        List<File> allFiles = new ArrayList<>();
        collectFiles(root, allFiles);
        long total = 0L;
        for (File f : allFiles) total += f.length();

        if (total <= MAX_DISK_CACHE_BYTES) return;

        allFiles.sort(Comparator.comparingLong(File::lastModified));
        long target = (MAX_DISK_CACHE_BYTES * 7) / 10;
        for (File f : allFiles) {
            if (total <= target) break;
            long len = f.length();
            if (f.delete()) {
                total -= len;
            }
        }
    }

    private static void collectFiles(File dir, List<File> out) {
        File[] list = dir.listFiles();
        if (list == null) return;
        for (File f : list) {
            if (f.isDirectory()) collectFiles(f, out);
            else out.add(f);
        }
    }

    private static void deleteDirectoryRecursive(File dir) {
        if (dir == null || !dir.exists()) return;
        File[] children = dir.listFiles();
        if (children != null) {
            for (File c : children) {
                if (c.isDirectory()) deleteDirectoryRecursive(c);
                else //noinspection ResultOfMethodCallIgnored
                    c.delete();
            }
        }
        //noinspection ResultOfMethodCallIgnored
        dir.delete();
    }

    private static byte[] readFileBytes(File file) throws IOException {
        ByteArrayOutputStream baos = new ByteArrayOutputStream((int) file.length());
        try (InputStream is = new BufferedInputStream(new FileInputStream(file), IO_BUFFER_SIZE)) {
            copyStream(is, baos);
        }
        return baos.toByteArray();
    }

    private static void copyStream(InputStream in, OutputStream out) throws IOException {
        byte[] buf = new byte[IO_BUFFER_SIZE];
        int len;
        while ((len = in.read(buf)) != -1) {
            out.write(buf, 0, len);
        }
    }

    private static void closeQuietly(AutoCloseable closeable) {
        if (closeable != null) {
            try {
                closeable.close();
            } catch (Exception ignored) {
            }
        }
    }

    public void destroy() {
        List<String> ids = new ArrayList<>(openSessions.keySet());
        for (String id : ids) {
            closeSessionInternal(id);
        }
        pdfExecutor.shutdownNow();
        exportExecutor.shutdownNow();
    }
}
