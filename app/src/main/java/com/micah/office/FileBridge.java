package com.micah.office;

import android.app.Activity;
import android.content.ClipData;
import android.content.ContentResolver;
import android.content.Context;
import android.content.Intent;
import android.content.SharedPreferences;
import android.database.Cursor;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Matrix;
import android.net.Uri;
import android.os.Build;
import android.os.Handler;
import android.os.Looper;
import android.os.ParcelFileDescriptor;
import android.provider.OpenableColumns;
import android.util.Base64;
import android.util.Log;
import android.webkit.JavascriptInterface;
import android.webkit.MimeTypeMap;
import android.webkit.WebView;

import androidx.activity.ComponentActivity;
import androidx.activity.result.ActivityResult;
import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.contract.ActivityResultContracts;
import androidx.core.content.FileProvider;
import androidx.documentfile.provider.DocumentFile;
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
import java.nio.channels.FileChannel;
import java.nio.charset.StandardCharsets;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.Collections;
import java.util.Date;
import java.util.HashMap;
import java.util.Iterator;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.ConcurrentHashMap;
import java.util.concurrent.CopyOnWriteArrayList;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

/**
 * Modular Native File & System Bridge for MICAH Office Next.
 * Handles SAF Open/Save/Save As, chunked 100MB+ streaming, auto-save drafts,
 * recent file history, single & batch gallery image import with EXIF correction,
 * FileProvider sharing, Open-With intents, and unified native error logging.
 */
public class FileBridge {

    private static final String TAG = "MicahFileBridge";
    private static final String PREFS_NAME = "micah_office_prefs";
    private static final String KEY_RECENT_FILES = "recent_files_v1";
    private static final int MAX_RECENT_FILES = 30;
    private static final int MAX_DIRECT_READ_BYTES = 16 * 1024 * 1024;
    private static final int IO_BUFFER_SIZE = 64 * 1024;
    private static final int MAX_LOG_ENTRIES = 300;

    /**
     * Single-level map alias used in collections and Gson deserialization
     * to avoid nested generic signatures in source files.
     */
    public static class RecordMap extends HashMap<String, Object> {
        public RecordMap() {
            super();
        }
    }

    private static final Gson GSON = new GsonBuilder().disableHtmlEscaping().create();
    private static final CopyOnWriteArrayList<RecordMap> NATIVE_LOGS = new CopyOnWriteArrayList<>();

    private final ComponentActivity activity;
    private final WebView webView;
    private final Handler mainHandler = new Handler(Looper.getMainLooper());
    private final ExecutorService ioExecutor = Executors.newFixedThreadPool(3);
    private final SharedPreferences prefs;

    private final ConcurrentHashMap<String, WriteSession> writeSessions = new ConcurrentHashMap<>();

    private volatile String pendingOpenRequestId;
    private volatile String pendingCreateRequestId;
    private volatile String pendingCreateMimeType;
    private volatile String pendingImageRequestId;
    private volatile int pendingImageMaxDim = 1600;

    private volatile Map<String, Object> pendingExternalFile;
    private volatile boolean webShellReady = false;

    private final ActivityResultLauncher<Intent> openDocumentLauncher;
    private final ActivityResultLauncher<Intent> createDocumentLauncher;
    private final ActivityResultLauncher<Intent> pickImageLauncher;
    private final GalleryBatchImporter galleryBatchImporter;

    private static final class WriteSession {
        final String sessionId;
        final File tempFile;
        final String targetUri;
        final String fileName;
        final String mimeType;
        long bytesWritten;

        WriteSession(String sessionId, File tempFile, String targetUri, String fileName, String mimeType) {
            this.sessionId = sessionId;
            this.tempFile = tempFile;
            this.targetUri = targetUri;
            this.fileName = fileName;
            this.mimeType = mimeType;
            this.bytesWritten = 0L;
        }
    }

    public FileBridge(ComponentActivity activity, WebView webView) {
        this.activity = activity;
        this.webView = webView;
        this.prefs = activity.getSharedPreferences(PREFS_NAME, Context.MODE_PRIVATE);

        this.openDocumentLauncher = activity.registerForActivityResult(
                new ActivityResultContracts.StartActivityForResult(),
                this::onOpenDocumentResult
        );

        this.createDocumentLauncher = activity.registerForActivityResult(
                new ActivityResultContracts.StartActivityForResult(),
                this::onCreateDocumentResult
        );

        this.pickImageLauncher = activity.registerForActivityResult(
                new ActivityResultContracts.StartActivityForResult(),
                this::onPickImageResult
        );

        this.galleryBatchImporter = new GalleryBatchImporter(activity, this, ioExecutor);
    }

    // =========================================================================
    // Unified JS Callback, Event Dispatch & In-App Diagnostic Logger
    // =========================================================================

    public static void recordNativeLog(WebView webView, Handler mainHandler, String level, String tag, String message) {
        if ("ERROR".equals(level)) {
            Log.e(tag, message);
        } else if ("WARN".equals(level)) {
            Log.w(tag, message);
        } else {
            Log.i(tag, message);
        }

        RecordMap entry = new RecordMap();
        entry.put("time", new SimpleDateFormat("HH:mm:ss.SSS", Locale.US).format(new Date()));
        entry.put("level", level);
        entry.put("tag", tag);
        entry.put("message", message != null ? message : "");

        NATIVE_LOGS.add(entry);
        while (NATIVE_LOGS.size() > MAX_LOG_ENTRIES) {
            NATIVE_LOGS.remove(0);
        }

        if (webView != null && mainHandler != null) {
            String json = sanitizeForJs(GSON.toJson(entry));
            String js = "if(window.__micahNativeEvent){window.__micahNativeEvent('nativeLog'," + json + ");}";
            mainHandler.post(() -> {
                try {
                    webView.evaluateJavascript(js, null);
                } catch (Throwable ignored) {
                }
            });
        }
    }

    private void logInfo(String message) {
        recordNativeLog(webView, mainHandler, "INFO", TAG, message);
    }

    private void logError(String message, Throwable t) {
        String full = t != null ? (message + " | " + t.getClass().getSimpleName() + ": " + t.getMessage()) : message;
        recordNativeLog(webView, mainHandler, "ERROR", TAG, full);
    }

    private static String sanitizeForJs(String json) {
        return json.replace("\u2028", "\\u2028").replace("\u2029", "\\u2029");
    }

    public void dispatchResponse(String requestId, boolean success, Object data, String error) {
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
        String payloadJson = sanitizeForJs(GSON.toJson(payload));
        String js = "if(window.__micahNativeCallback){window.__micahNativeCallback(" + reqJson + "," + payloadJson + ");}";
        mainHandler.post(() -> {
            try {
                webView.evaluateJavascript(js, null);
            } catch (Throwable t) {
                Log.e(TAG, "Failed to dispatch JS callback: " + t.getMessage());
            }
        });
    }

    public void dispatchEvent(String eventName, Object data) {
        String nameJson = GSON.toJson(eventName);
        String dataJson = sanitizeForJs(GSON.toJson(data));
        String js = "if(window.__micahNativeEvent){window.__micahNativeEvent(" + nameJson + "," + dataJson + ");}";
        mainHandler.post(() -> {
            try {
                webView.evaluateJavascript(js, null);
            } catch (Throwable t) {
                Log.e(TAG, "Failed to dispatch JS event: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public String getNativeLogsJson() {
        return GSON.toJson(new ArrayList<>(NATIVE_LOGS));
    }

    @JavascriptInterface
    public void clearNativeLogs() {
        NATIVE_LOGS.clear();
    }

    @JavascriptInterface
    public String getAppInfoJson() {
        Map<String, Object> info = new HashMap<>();
        info.put("appName", "MICAH Office Next");
        info.put("applicationId", BuildConfig.APPLICATION_ID);
        info.put("versionName", BuildConfig.VERSION_NAME);
        info.put("versionCode", BuildConfig.VERSION_CODE);
        info.put("sdkInt", Build.VERSION.SDK_INT);
        info.put("deviceModel", Build.MANUFACTURER + " " + Build.MODEL);
        info.put("maxHeapMb", Runtime.getRuntime().maxMemory() / (1024 * 1024));
        return GSON.toJson(info);
    }
    // =========================================================================
    // External "Open With" Intent Handling
    // =========================================================================

    @SuppressWarnings("deprecation")
    private static Uri extractStreamUri(Intent intent) {
        if (Build.VERSION.SDK_INT >= Build.VERSION_CODES.TIRAMISU) {
            return intent.getParcelableExtra(Intent.EXTRA_STREAM, Uri.class);
        }
        return intent.getParcelableExtra(Intent.EXTRA_STREAM);
    }

    public void handleIncomingIntent(Intent intent) {
        if (intent == null) {
            return;
        }
        String action = intent.getAction();
        Uri incomingUri = null;
        if (Intent.ACTION_VIEW.equals(action)) {
            incomingUri = intent.getData();
        } else if (Intent.ACTION_SEND.equals(action)) {
            incomingUri = extractStreamUri(intent);
        }

        if (incomingUri == null) {
            return;
        }

        final Uri finalUri = incomingUri;
        final String intentMime = intent.getType();
        ioExecutor.execute(() -> {
            try {
                Map<String, Object> meta = inspectUriOrPath(finalUri.toString(), intentMime);
                if ("content".equals(finalUri.getScheme())) {
                    try {
                        activity.getContentResolver().takePersistableUriPermission(
                                finalUri, Intent.FLAG_GRANT_READ_URI_PERMISSION
                        );
                    } catch (SecurityException ignored) {
                    }
                }
                addRecentFileInternal(meta, detectModuleFromExtension((String) meta.get("extension")));
                pendingExternalFile = meta;
                logInfo("Incoming file intent received: " + meta.get("name"));

                if (webShellReady) {
                    Map<String, Object> toSend = pendingExternalFile;
                    pendingExternalFile = null;
                    if (toSend != null) {
                        dispatchEvent("openExternalFile", toSend);
                    }
                }
            } catch (Throwable t) {
                logError("Failed to inspect incoming intent URI: " + finalUri, t);
            }
        });
    }

    @JavascriptInterface
    public void notifyWebShellReady() {
        webShellReady = true;
        Map<String, Object> toSend = pendingExternalFile;
        pendingExternalFile = null;
        if (toSend != null) {
            dispatchEvent("openExternalFile", toSend);
        }
    }

    @JavascriptInterface
    public void consumePendingExternalFile(String requestId) {
        Map<String, Object> toSend = pendingExternalFile;
        pendingExternalFile = null;
        dispatchResponse(requestId, true, toSend, null);
    }

    // =========================================================================
    // Storage Access Framework (SAF): Open, Save As, Single & Batch Gallery Picker
    // =========================================================================

    @JavascriptInterface
    public void openFilePicker(String requestId, String mimeTypesJson) {
        mainHandler.post(() -> {
            try {
                pendingOpenRequestId = requestId;
                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION
                        | Intent.FLAG_GRANT_WRITE_URI_PERMISSION
                        | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);

                String[] mimes = parseStringArray(mimeTypesJson);
                if (mimes != null && mimes.length > 0) {
                    intent.setType("*/*");
                    intent.putExtra(Intent.EXTRA_MIME_TYPES, mimes);
                } else {
                    intent.setType("*/*");
                }
                openDocumentLauncher.launch(intent);
            } catch (Throwable t) {
                pendingOpenRequestId = null;
                logError("Failed to open SAF file picker", t);
                dispatchResponse(requestId, false, null, "Unable to open file picker: " + t.getMessage());
            }
        });
    }

    private void onOpenDocumentResult(ActivityResult result) {
        final String reqId = pendingOpenRequestId;
        pendingOpenRequestId = null;
        if (reqId == null) {
            return;
        }
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null || result.getData().getData() == null) {
            Map<String, Object> cancelled = new HashMap<>();
            cancelled.put("cancelled", true);
            dispatchResponse(reqId, true, cancelled, null);
            return;
        }

        final Uri uri = result.getData().getData();
        ioExecutor.execute(() -> {
            try {
                int takeFlags = result.getData().getFlags()
                        & (Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION);
                if (takeFlags == 0) {
                    takeFlags = Intent.FLAG_GRANT_READ_URI_PERMISSION;
                }
                try {
                    activity.getContentResolver().takePersistableUriPermission(uri, takeFlags);
                } catch (SecurityException ignored) {
                }

                Map<String, Object> meta = inspectUriOrPath(uri.toString(), null);
                meta.put("cancelled", false);
                addRecentFileInternal(meta, detectModuleFromExtension((String) meta.get("extension")));
                dispatchResponse(reqId, true, meta, null);
            } catch (Throwable t) {
                logError("Failed to inspect selected document", t);
                dispatchResponse(reqId, false, null, "Failed to read file metadata: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void createDocumentPicker(String requestId, String suggestedName, String mimeType) {
        mainHandler.post(() -> {
            try {
                pendingCreateRequestId = requestId;
                pendingCreateMimeType = (mimeType != null && !mimeType.isEmpty()) ? mimeType : "application/octet-stream";

                Intent intent = new Intent(Intent.ACTION_CREATE_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType(pendingCreateMimeType);
                intent.putExtra(Intent.EXTRA_TITLE, (suggestedName != null && !suggestedName.isEmpty()) ? suggestedName : "Untitled");
                intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION
                        | Intent.FLAG_GRANT_WRITE_URI_PERMISSION
                        | Intent.FLAG_GRANT_PERSISTABLE_URI_PERMISSION);

                createDocumentLauncher.launch(intent);
            } catch (Throwable t) {
                pendingCreateRequestId = null;
                logError("Failed to open SAF Save-As picker", t);
                dispatchResponse(requestId, false, null, "Unable to open Save As dialog: " + t.getMessage());
            }
        });
    }

    private void onCreateDocumentResult(ActivityResult result) {
        final String reqId = pendingCreateRequestId;
        final String mime = pendingCreateMimeType;
        pendingCreateRequestId = null;
        if (reqId == null) {
            return;
        }
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null || result.getData().getData() == null) {
            Map<String, Object> cancelled = new HashMap<>();
            cancelled.put("cancelled", true);
            dispatchResponse(reqId, true, cancelled, null);
            return;
        }

        final Uri uri = result.getData().getData();
        ioExecutor.execute(() -> {
            try {
                try {
                    activity.getContentResolver().takePersistableUriPermission(
                            uri,
                            Intent.FLAG_GRANT_READ_URI_PERMISSION | Intent.FLAG_GRANT_WRITE_URI_PERMISSION
                    );
                } catch (SecurityException ignored) {
                }

                Map<String, Object> meta = inspectUriOrPath(uri.toString(), mime);
                meta.put("cancelled", false);
                dispatchResponse(reqId, true, meta, null);
            } catch (Throwable t) {
                logError("Failed to prepare created document URI", t);
                dispatchResponse(reqId, false, null, "Failed to prepare target file: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void pickImageFromGallery(String requestId, int maxDimension) {
        mainHandler.post(() -> {
            try {
                pendingImageRequestId = requestId;
                pendingImageMaxDim = maxDimension > 0 ? Math.min(maxDimension, 3000) : 1600;

                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("image/*");
                intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                pickImageLauncher.launch(intent);
            } catch (Throwable t) {
                pendingImageRequestId = null;
                logError("Failed to open gallery image picker", t);
                dispatchResponse(requestId, false, null, "Unable to open image picker: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void pickMultipleImagesFromGallery(String requestId, int maxDimension, int maxCount) {
        galleryBatchImporter.pickMultipleImages(requestId, maxDimension, maxCount);
    }

    private void onPickImageResult(ActivityResult result) {
        final String reqId = pendingImageRequestId;
        final int maxDim = pendingImageMaxDim;
        pendingImageRequestId = null;
        if (reqId == null) {
            return;
        }
        if (result.getResultCode() != Activity.RESULT_OK || result.getData() == null || result.getData().getData() == null) {
            Map<String, Object> cancelled = new HashMap<>();
            cancelled.put("cancelled", true);
            dispatchResponse(reqId, true, cancelled, null);
            return;
        }

        final Uri uri = result.getData().getData();
        ioExecutor.execute(() -> {
            try {
                Map<String, Object> imagePayload = loadNormalizedImage(uri, maxDim);
                imagePayload.put("cancelled", false);
                dispatchResponse(reqId, true, imagePayload, null);
            } catch (Throwable t) {
                logError("Failed to decode gallery image", t);
                dispatchResponse(reqId, false, null, "Failed to load image: " + t.getMessage());
            }
        });
    }
    // =========================================================================
    // File Inspection & Chunked / Direct Reading (100MB+ Safe)
    // =========================================================================

    @JavascriptInterface
    public void getFileInfo(String requestId, String uriOrPath) {
        ioExecutor.execute(() -> {
            try {
                Map<String, Object> info = inspectUriOrPath(uriOrPath, null);
                dispatchResponse(requestId, true, info, null);
            } catch (Throwable t) {
                logError("getFileInfo failed for " + uriOrPath, t);
                dispatchResponse(requestId, false, null, "Failed to inspect file: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void readFileAsBase64(String requestId, String uriOrPath) {
        ioExecutor.execute(() -> {
            try {
                Map<String, Object> meta = inspectUriOrPath(uriOrPath, null);
                long size = ((Number) meta.get("size")).longValue();
                if (size > MAX_DIRECT_READ_BYTES) {
                    dispatchResponse(requestId, false, meta,
                            "File exceeds direct read limit (" + (size / (1024 * 1024)) + " MB). Use readFileChunk.");
                    return;
                }

                ByteArrayOutputStream baos = new ByteArrayOutputStream(size > 0 ? (int) size : 32768);
                try (InputStream is = openInputStreamFor(uriOrPath)) {
                    byte[] buffer = new byte[IO_BUFFER_SIZE];
                    int read;
                    long total = 0;
                    while ((read = is.read(buffer)) != -1) {
                        total += read;
                        if (total > MAX_DIRECT_READ_BYTES) {
                            dispatchResponse(requestId, false, meta,
                                    "File exceeds direct read limit (16 MB). Use readFileChunk.");
                            return;
                        }
                        baos.write(buffer, 0, read);
                    }
                }

                byte[] bytes = baos.toByteArray();
                Map<String, Object> result = new HashMap<>(meta);
                result.put("size", bytes.length);
                result.put("base64", Base64.encodeToString(bytes, Base64.NO_WRAP));
                dispatchResponse(requestId, true, result, null);
            } catch (Throwable t) {
                logError("readFileAsBase64 failed for " + uriOrPath, t);
                dispatchResponse(requestId, false, null, "Failed to read file: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void readFileChunk(String requestId, String uriOrPath, long offset, int length) {
        ioExecutor.execute(() -> {
            int safeLength = Math.max(4096, Math.min(length, 2 * 1024 * 1024));
            long safeOffset = Math.max(0L, offset);

            ParcelFileDescriptor pfd = null;
            InputStream is = null;
            try {
                Map<String, Object> meta = inspectUriOrPath(uriOrPath, null);
                long totalSize = ((Number) meta.get("size")).longValue();

                byte[] chunkBuf = new byte[safeLength];
                int bytesRead = 0;

                if (uriOrPath.startsWith("content://")) {
                    Uri uri = Uri.parse(uriOrPath);
                    pfd = activity.getContentResolver().openFileDescriptor(uri, "r");
                    if (pfd != null) {
                        FileInputStream fis = new FileInputStream(pfd.getFileDescriptor());
                        is = fis;
                        seekOrSkip(fis, safeOffset);
                        bytesRead = readFully(fis, chunkBuf, safeLength);
                    } else {
                        is = activity.getContentResolver().openInputStream(uri);
                        if (is == null) {
                            throw new IOException("Unable to open input stream for URI");
                        }
                        skipFully(is, safeOffset);
                        bytesRead = readFully(is, chunkBuf, safeLength);
                    }
                } else {
                    File file = resolveLocalFile(uriOrPath);
                    totalSize = file.length();
                    FileInputStream fis = new FileInputStream(file);
                    is = fis;
                    seekOrSkip(fis, safeOffset);
                    bytesRead = readFully(fis, chunkBuf, safeLength);
                }

                String b64 = bytesRead > 0
                        ? Base64.encodeToString(chunkBuf, 0, bytesRead, Base64.NO_WRAP)
                        : "";
                boolean eof = bytesRead < safeLength || (totalSize > 0 && (safeOffset + bytesRead) >= totalSize);

                Map<String, Object> result = new HashMap<>();
                result.put("base64", b64);
                result.put("offset", safeOffset);
                result.put("bytesRead", bytesRead);
                result.put("totalSize", totalSize);
                result.put("eof", eof);
                dispatchResponse(requestId, true, result, null);
            } catch (Throwable t) {
                logError("readFileChunk failed at offset " + safeOffset + " for " + uriOrPath, t);
                dispatchResponse(requestId, false, null, "Chunk read failed: " + t.getMessage());
            } finally {
                closeQuietly(is);
                closeQuietly(pfd);
            }
        });
    }

    // =========================================================================
    // Chunked & Direct File Writing (Saves 100MB+ Documents Without Binder Crash)
    // =========================================================================

    @JavascriptInterface
    public void beginWriteSession(String requestId, String targetUri, String fileName, String mimeType) {
        ioExecutor.execute(() -> {
            try {
                File stagingDir = new File(activity.getCacheDir(), "staging");
                if (!stagingDir.exists() && !stagingDir.mkdirs()) {
                    throw new IOException("Could not create staging directory");
                }
                String sessionId = UUID.randomUUID().toString();
                File tempFile = new File(stagingDir, "stage_" + sessionId + ".tmp");
                if (tempFile.exists()) {
                    //noinspection ResultOfMethodCallIgnored
                    tempFile.delete();
                }
                if (!tempFile.createNewFile()) {
                    throw new IOException("Could not initialize staging file");
                }

                String safeName = sanitizeFileName(fileName != null && !fileName.isEmpty() ? fileName : "document.bin");
                String safeMime = (mimeType != null && !mimeType.isEmpty()) ? mimeType : guessMimeType(safeName);
                WriteSession session = new WriteSession(sessionId, tempFile, targetUri, safeName, safeMime);
                writeSessions.put(sessionId, session);

                Map<String, Object> data = new HashMap<>();
                data.put("sessionId", sessionId);
                dispatchResponse(requestId, true, data, null);
            } catch (Throwable t) {
                logError("beginWriteSession failed", t);
                dispatchResponse(requestId, false, null, "Failed to start write session: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void appendWriteChunk(String requestId, String sessionId, String base64Chunk) {
        ioExecutor.execute(() -> {
            WriteSession session = writeSessions.get(sessionId);
            if (session == null) {
                dispatchResponse(requestId, false, null, "Write session not found or already closed.");
                return;
            }
            synchronized (session) {
                try {
                    byte[] decoded = Base64.decode(base64Chunk, Base64.DEFAULT);
                    try (FileOutputStream fos = new FileOutputStream(session.tempFile, true)) {
                        fos.write(decoded);
                        fos.flush();
                    }
                    session.bytesWritten += decoded.length;

                    Map<String, Object> data = new HashMap<>();
                    data.put("sessionId", sessionId);
                    data.put("bytesWritten", session.bytesWritten);
                    dispatchResponse(requestId, true, data, null);
                } catch (Throwable t) {
                    logError("appendWriteChunk failed for session " + sessionId, t);
                    dispatchResponse(requestId, false, null, "Failed to write chunk: " + t.getMessage());
                }
            }
        });
    }

    @JavascriptInterface
    public void commitWriteSession(String requestId, String sessionId, boolean addToRecent) {
        ioExecutor.execute(() -> {
            WriteSession session = writeSessions.remove(sessionId);
            if (session == null) {
                dispatchResponse(requestId, false, null, "Write session not found.");
                return;
            }
            synchronized (session) {
                try {
                    Map<String, Object> savedMeta = finalizeStagedFile(
                            session.tempFile, session.targetUri, session.fileName, session.mimeType, addToRecent
                    );
                    dispatchResponse(requestId, true, savedMeta, null);
                } catch (Throwable t) {
                    logError("commitWriteSession failed for " + session.fileName, t);
                    dispatchResponse(requestId, false, null, "Failed to save file: " + t.getMessage());
                } finally {
                    //noinspection ResultOfMethodCallIgnored
                    session.tempFile.delete();
                }
            }
        });
    }

    @JavascriptInterface
    public void abortWriteSession(String requestId, String sessionId) {
        ioExecutor.execute(() -> {
            WriteSession session = writeSessions.remove(sessionId);
            if (session != null) {
                synchronized (session) {
                    //noinspection ResultOfMethodCallIgnored
                    session.tempFile.delete();
                }
            }
            dispatchResponse(requestId, true, Collections.singletonMap("aborted", true), null);
        });
    }

    @JavascriptInterface
    public void writeSmallFileBase64(String requestId, String targetUri, String fileName,
                                     String mimeType, String base64Data, boolean addToRecent) {
        ioExecutor.execute(() -> {
            File tempFile = null;
            try {
                File stagingDir = new File(activity.getCacheDir(), "staging");
                if (!stagingDir.exists()) {
                    //noinspection ResultOfMethodCallIgnored
                    stagingDir.mkdirs();
                }
                tempFile = new File(stagingDir, "small_" + UUID.randomUUID() + ".tmp");
                byte[] decoded = Base64.decode(base64Data, Base64.DEFAULT);
                try (FileOutputStream fos = new FileOutputStream(tempFile)) {
                    fos.write(decoded);
                    fos.flush();
                }

                String safeName = sanitizeFileName(fileName != null && !fileName.isEmpty() ? fileName : "document.bin");
                String safeMime = (mimeType != null && !mimeType.isEmpty()) ? mimeType : guessMimeType(safeName);
                Map<String, Object> savedMeta = finalizeStagedFile(tempFile, targetUri, safeName, safeMime, addToRecent);
                dispatchResponse(requestId, true, savedMeta, null);
            } catch (Throwable t) {
                logError("writeSmallFileBase64 failed for " + fileName, t);
                dispatchResponse(requestId, false, null, "Save failed: " + t.getMessage());
            } finally {
                if (tempFile != null) {
                    //noinspection ResultOfMethodCallIgnored
                    tempFile.delete();
                }
            }
        });
    }

    private Map<String, Object> finalizeStagedFile(File stagedFile, String targetUri, String fileName,
                                                   String mimeType, boolean addToRecent) throws IOException {
        String finalUriString;
        long finalSize = stagedFile.length();

        if (targetUri != null && !targetUri.trim().isEmpty()) {
            if (targetUri.startsWith("content://")) {
                Uri uri = Uri.parse(targetUri);
                try (InputStream in = new BufferedInputStream(new FileInputStream(stagedFile), IO_BUFFER_SIZE);
                     OutputStream out = new BufferedOutputStream(openTruncatingOutputStream(uri), IO_BUFFER_SIZE)) {
                    copyStream(in, out);
                    out.flush();
                }
                finalUriString = targetUri;
            } else {
                File dest = resolveLocalFile(targetUri);
                File parent = dest.getParentFile();
                if (parent != null && !parent.exists()) {
                    //noinspection ResultOfMethodCallIgnored
                    parent.mkdirs();
                }
                copyFileAtomic(stagedFile, dest);
                finalUriString = dest.getAbsolutePath();
            }
        } else {
            File docsDir = new File(activity.getFilesDir(), "documents");
            if (!docsDir.exists() && !docsDir.mkdirs()) {
                throw new IOException("Unable to create internal documents folder");
            }
            File dest = new File(docsDir, fileName);
            copyFileAtomic(stagedFile, dest);
            finalUriString = dest.getAbsolutePath();
        }

        Map<String, Object> meta = inspectUriOrPath(finalUriString, mimeType);
        meta.put("size", finalSize);
        if (meta.get("name") == null || String.valueOf(meta.get("name")).isEmpty()) {
            meta.put("name", fileName);
        }
        if (addToRecent) {
            addRecentFileInternal(meta, detectModuleFromExtension((String) meta.get("extension")));
        }
        logInfo("Saved file: " + meta.get("name") + " (" + finalSize + " bytes)");
        return meta;
    }
    // =========================================================================
    // Auto-Save Drafts (Atomic Local Persistence)
    // =========================================================================

    @JavascriptInterface
    public void saveDraft(String requestId, String moduleName, String draftId, String jsonContent) {
        ioExecutor.execute(() -> {
            try {
                File draftFile = resolveDraftFile(moduleName, draftId);
                File tempFile = new File(draftFile.getParentFile(), draftFile.getName() + ".tmp");
                try (FileOutputStream fos = new FileOutputStream(tempFile)) {
                    fos.write(jsonContent.getBytes(StandardCharsets.UTF_8));
                    fos.flush();
                }
                if (!tempFile.renameTo(draftFile)) {
                    copyFile(tempFile, draftFile);
                    //noinspection ResultOfMethodCallIgnored
                    tempFile.delete();
                }
                Map<String, Object> data = new HashMap<>();
                data.put("draftId", draftId);
                data.put("module", moduleName);
                data.put("savedAt", System.currentTimeMillis());
                data.put("size", draftFile.length());
                dispatchResponse(requestId, true, data, null);
            } catch (Throwable t) {
                logError("saveDraft failed (" + moduleName + "/" + draftId + ")", t);
                dispatchResponse(requestId, false, null, "Draft save failed: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void loadDraft(String requestId, String moduleName, String draftId) {
        ioExecutor.execute(() -> {
            try {
                File draftFile = resolveDraftFile(moduleName, draftId);
                if (!draftFile.exists()) {
                    Map<String, Object> empty = new HashMap<>();
                    empty.put("exists", false);
                    dispatchResponse(requestId, true, empty, null);
                    return;
                }
                byte[] bytes = readAllBytes(draftFile);
                Map<String, Object> data = new HashMap<>();
                data.put("exists", true);
                data.put("content", new String(bytes, StandardCharsets.UTF_8));
                data.put("lastModified", draftFile.lastModified());
                dispatchResponse(requestId, true, data, null);
            } catch (Throwable t) {
                logError("loadDraft failed (" + moduleName + "/" + draftId + ")", t);
                dispatchResponse(requestId, false, null, "Draft load failed: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void listDrafts(String requestId, String moduleName) {
        ioExecutor.execute(() -> {
            try {
                File draftsDir = new File(activity.getFilesDir(), "drafts");
                List<RecordMap> list = new ArrayList<>();
                if (draftsDir.exists()) {
                    String prefix = (moduleName != null && !moduleName.isEmpty())
                            ? sanitizeToken(moduleName) + "__" : "";
                    File[] files = draftsDir.listFiles();
                    if (files != null) {
                        for (File f : files) {
                            if (!f.isFile() || !f.getName().endsWith(".json")) {
                                continue;
                            }
                            if (!prefix.isEmpty() && !f.getName().startsWith(prefix)) {
                                continue;
                            }
                            String base = f.getName().substring(0, f.getName().length() - 5);
                            String[] parts = base.split("__", 2);
                            RecordMap item = new RecordMap();
                            item.put("module", parts.length > 0 ? parts[0] : "unknown");
                            item.put("draftId", parts.length > 1 ? parts[1] : base);
                            item.put("size", f.length());
                            item.put("lastModified", f.lastModified());
                            list.add(item);
                        }
                    }
                }
                list.sort((a, b) -> Long.compare(
                        ((Number) b.get("lastModified")).longValue(),
                        ((Number) a.get("lastModified")).longValue()
                ));
                dispatchResponse(requestId, true, list, null);
            } catch (Throwable t) {
                logError("listDrafts failed", t);
                dispatchResponse(requestId, false, null, "Failed to list drafts: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void deleteDraft(String requestId, String moduleName, String draftId) {
        ioExecutor.execute(() -> {
            try {
                File draftFile = resolveDraftFile(moduleName, draftId);
                boolean deleted = !draftFile.exists() || draftFile.delete();
                dispatchResponse(requestId, true, Collections.singletonMap("deleted", deleted), null);
            } catch (Throwable t) {
                logError("deleteDraft failed", t);
                dispatchResponse(requestId, false, null, "Failed to delete draft: " + t.getMessage());
            }
        });
    }

    // =========================================================================
    // Recent Files History & User Preferences
    // =========================================================================

    @JavascriptInterface
    public void getRecentFiles(String requestId) {
        ioExecutor.execute(() -> {
            List<RecordMap> recent = loadRecentFilesList();
            dispatchResponse(requestId, true, recent, null);
        });
    }

    @JavascriptInterface
    public void addRecentFile(String uri, String name, String mimeType, long size, String module) {
        ioExecutor.execute(() -> {
            Map<String, Object> meta = new HashMap<>();
            meta.put("uri", uri);
            meta.put("name", name);
            meta.put("mimeType", mimeType);
            meta.put("size", size);
            meta.put("extension", extractExtension(name));
            addRecentFileInternal(meta, module);
        });
    }

    @JavascriptInterface
    public void removeRecentFile(String requestId, String uri) {
        ioExecutor.execute(() -> {
            synchronized (PREFS_NAME) {
                List<RecordMap> list = loadRecentFilesList();
                Iterator<RecordMap> it = list.iterator();
                while (it.hasNext()) {
                    RecordMap item = it.next();
                    if (uri != null && uri.equals(item.get("uri"))) {
                        it.remove();
                    }
                }
                prefs.edit().putString(KEY_RECENT_FILES, GSON.toJson(list)).apply();
            }
            dispatchResponse(requestId, true, Collections.singletonMap("removed", true), null);
        });
    }

    @JavascriptInterface
    public void clearRecentFiles(String requestId) {
        ioExecutor.execute(() -> {
            synchronized (PREFS_NAME) {
                prefs.edit().remove(KEY_RECENT_FILES).apply();
            }
            dispatchResponse(requestId, true, Collections.singletonMap("cleared", true), null);
        });
    }

    @JavascriptInterface
    public String getPreference(String key, String defaultValue) {
        return prefs.getString("pref_" + key, defaultValue);
    }

    @JavascriptInterface
    public void setPreference(String key, String value) {
        prefs.edit().putString("pref_" + key, value).apply();
    }

    // =========================================================================
    // Sharing (FileProvider)
    // =========================================================================

    @JavascriptInterface
    public void shareFile(String requestId, String uriOrPath, String fileName, String mimeType) {
        ioExecutor.execute(() -> {
            try {
                File shareDir = new File(activity.getCacheDir(), "share");
                if (!shareDir.exists() && !shareDir.mkdirs()) {
                    throw new IOException("Unable to create share cache directory");
                }

                String safeName = sanitizeFileName(
                        (fileName != null && !fileName.isEmpty()) ? fileName : extractNameFromPath(uriOrPath)
                );
                String safeMime = (mimeType != null && !mimeType.isEmpty()) ? mimeType : guessMimeType(safeName);

                File shareFile = new File(shareDir, safeName);
                try (InputStream in = openInputStreamFor(uriOrPath);
                     OutputStream out = new BufferedOutputStream(new FileOutputStream(shareFile), IO_BUFFER_SIZE)) {
                    copyStream(in, out);
                    out.flush();
                }

                launchShareChooser(shareFile, safeName, safeMime);
                dispatchResponse(requestId, true, Collections.singletonMap("shared", true), null);
            } catch (Throwable t) {
                logError("shareFile failed for " + uriOrPath, t);
                dispatchResponse(requestId, false, null, "Share failed: " + t.getMessage());
            }
        });
    }

    @JavascriptInterface
    public void shareWriteSession(String requestId, String sessionId, String fileName, String mimeType) {
        ioExecutor.execute(() -> {
            WriteSession session = writeSessions.remove(sessionId);
            if (session == null) {
                dispatchResponse(requestId, false, null, "Write session not found.");
                return;
            }
            synchronized (session) {
                try {
                    File shareDir = new File(activity.getCacheDir(), "share");
                    if (!shareDir.exists()) {
                        //noinspection ResultOfMethodCallIgnored
                        shareDir.mkdirs();
                    }
                    String safeName = sanitizeFileName(
                            (fileName != null && !fileName.isEmpty()) ? fileName : session.fileName
                    );
                    String safeMime = (mimeType != null && !mimeType.isEmpty()) ? mimeType : session.mimeType;
                    File shareFile = new File(shareDir, safeName);
                    copyFileAtomic(session.tempFile, shareFile);
                    launchShareChooser(shareFile, safeName, safeMime);
                    dispatchResponse(requestId, true, Collections.singletonMap("shared", true), null);
                } catch (Throwable t) {
                    logError("shareWriteSession failed", t);
                    dispatchResponse(requestId, false, null, "Share failed: " + t.getMessage());
                } finally {
                    //noinspection ResultOfMethodCallIgnored
                    session.tempFile.delete();
                }
            }
        });
    }

    private void launchShareChooser(File shareFile, String title, String mimeType) {
        Uri contentUri = FileProvider.getUriForFile(
                activity,
                BuildConfig.APPLICATION_ID + ".fileprovider",
                shareFile
        );
        Intent sendIntent = new Intent(Intent.ACTION_SEND);
        sendIntent.setType(mimeType);
        sendIntent.putExtra(Intent.EXTRA_STREAM, contentUri);
        sendIntent.putExtra(Intent.EXTRA_SUBJECT, title);
        sendIntent.setClipData(ClipData.newRawUri(title, contentUri));
        sendIntent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);

        Intent chooser = Intent.createChooser(sendIntent, "Share " + title);
        chooser.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
        mainHandler.post(() -> activity.startActivity(chooser));
    }
    // =========================================================================
    // Internal Utilities
    // =========================================================================

    public Map<String, Object> inspectUriOrPath(String uriOrPath, String fallbackMime) throws IOException {
        if (uriOrPath == null || uriOrPath.trim().isEmpty()) {
            throw new IOException("Empty file path or URI");
        }
        Map<String, Object> meta = new HashMap<>();
        meta.put("uri", uriOrPath);

        if (uriOrPath.startsWith("content://")) {
            Uri uri = Uri.parse(uriOrPath);
            ContentResolver cr = activity.getContentResolver();
            String displayName = null;
            long size = -1L;

            try (Cursor cursor = cr.query(uri, new String[]{OpenableColumns.DISPLAY_NAME, OpenableColumns.SIZE},
                    null, null, null)) {
                if (cursor != null && cursor.moveToFirst()) {
                    int nameIdx = cursor.getColumnIndex(OpenableColumns.DISPLAY_NAME);
                    int sizeIdx = cursor.getColumnIndex(OpenableColumns.SIZE);
                    if (nameIdx >= 0 && !cursor.isNull(nameIdx)) {
                        displayName = cursor.getString(nameIdx);
                    }
                    if (sizeIdx >= 0 && !cursor.isNull(sizeIdx)) {
                        size = cursor.getLong(sizeIdx);
                    }
                }
            } catch (Exception ignored) {
            }

            if (displayName == null || displayName.isEmpty()) {
                DocumentFile df = DocumentFile.fromSingleUri(activity, uri);
                if (df != null && df.getName() != null) {
                    displayName = df.getName();
                }
            }
            if (displayName == null || displayName.isEmpty()) {
                displayName = extractNameFromPath(uri.getLastPathSegment());
            }

            String mime = cr.getType(uri);
            if (mime == null || mime.isEmpty() || "application/octet-stream".equals(mime)) {
                mime = (fallbackMime != null && !fallbackMime.isEmpty()) ? fallbackMime : guessMimeType(displayName);
            }

            DocumentFile docFile = DocumentFile.fromSingleUri(activity, uri);
            boolean canWrite = docFile != null && docFile.canWrite();
            long lastModified = docFile != null ? docFile.lastModified() : System.currentTimeMillis();

            meta.put("name", displayName);
            meta.put("size", Math.max(size, 0L));
            meta.put("mimeType", mime);
            meta.put("extension", extractExtension(displayName));
            meta.put("canWrite", canWrite);
            meta.put("lastModified", lastModified);
        } else {
            File file = resolveLocalFile(uriOrPath);
            if (!file.exists()) {
                throw new IOException("File does not exist: " + file.getName());
            }
            String name = file.getName();
            String mime = (fallbackMime != null && !fallbackMime.isEmpty()) ? fallbackMime : guessMimeType(name);
            meta.put("uri", file.getAbsolutePath());
            meta.put("name", name);
            meta.put("size", file.length());
            meta.put("mimeType", mime);
            meta.put("extension", extractExtension(name));
            meta.put("canWrite", file.canWrite());
            meta.put("lastModified", file.lastModified());
        }

        return meta;
    }

    private Map<String, Object> loadNormalizedImage(Uri uri, int maxDim) throws IOException {
        ContentResolver cr = activity.getContentResolver();

        int rotationDegrees = 0;
        try (InputStream exifStream = cr.openInputStream(uri)) {
            if (exifStream != null) {
                ExifInterface exif = new ExifInterface(exifStream);
                int orientation = exif.getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL);
                if (orientation == ExifInterface.ORIENTATION_ROTATE_90) rotationDegrees = 90;
                else if (orientation == ExifInterface.ORIENTATION_ROTATE_180) rotationDegrees = 180;
                else if (orientation == ExifInterface.ORIENTATION_ROTATE_270) rotationDegrees = 270;
            }
        } catch (Exception ignored) {
        }

        BitmapFactory.Options bounds = new BitmapFactory.Options();
        bounds.inJustDecodeBounds = true;
        try (InputStream is = cr.openInputStream(uri)) {
            if (is == null) throw new IOException("Cannot open image stream");
            BitmapFactory.decodeStream(is, null, bounds);
        }

        int inSampleSize = 1;
        int longest = Math.max(bounds.outWidth, bounds.outHeight);
        while (longest / inSampleSize > maxDim * 2) {
            inSampleSize *= 2;
        }

        BitmapFactory.Options opts = new BitmapFactory.Options();
        opts.inSampleSize = inSampleSize;
        Bitmap decoded;
        try (InputStream is = cr.openInputStream(uri)) {
            if (is == null) throw new IOException("Cannot open image stream");
            decoded = BitmapFactory.decodeStream(is, null, opts);
        }
        if (decoded == null) {
            throw new IOException("Unsupported or corrupted image file");
        }

        Bitmap processed = decoded;
        float scale = 1f;
        int curMax = Math.max(decoded.getWidth(), decoded.getHeight());
        if (curMax > maxDim) {
            scale = (float) maxDim / (float) curMax;
        }
        if (rotationDegrees != 0 || scale < 1f) {
            Matrix matrix = new Matrix();
            if (scale < 1f) {
                matrix.postScale(scale, scale);
            }
            if (rotationDegrees != 0) {
                matrix.postRotate(rotationDegrees);
            }
            Bitmap transformed = Bitmap.createBitmap(
                    decoded, 0, 0, decoded.getWidth(), decoded.getHeight(), matrix, true
            );
            if (transformed != decoded) {
                decoded.recycle();
            }
            processed = transformed;
        }

        File imgDir = new File(activity.getCacheDir(), "imported_images");
        if (!imgDir.exists()) {
            //noinspection ResultOfMethodCallIgnored
            imgDir.mkdirs();
        }
        File cachedFile = new File(imgDir, "img_" + System.currentTimeMillis() + ".jpg");
        ByteArrayOutputStream baos = new ByteArrayOutputStream();
        try {
            processed.compress(Bitmap.CompressFormat.JPEG, 90, baos);
            byte[] jpegBytes = baos.toByteArray();
            try (FileOutputStream fos = new FileOutputStream(cachedFile)) {
                fos.write(jpegBytes);
            }

            Map<String, Object> result = new HashMap<>();
            result.put("uri", uri.toString());
            result.put("cachedPath", cachedFile.getAbsolutePath());
            result.put("width", processed.getWidth());
            result.put("height", processed.getHeight());
            result.put("dataUrl", "data:image/jpeg;base64," + Base64.encodeToString(jpegBytes, Base64.NO_WRAP));
            return result;
        } finally {
            processed.recycle();
        }
    }

    private OutputStream openTruncatingOutputStream(Uri uri) throws IOException {
        ContentResolver cr = activity.getContentResolver();
        try {
            OutputStream os = cr.openOutputStream(uri, "wt");
            if (os != null) return os;
        } catch (Exception ignored) {
        }
        try {
            OutputStream os = cr.openOutputStream(uri, "w");
            if (os != null) return os;
        } catch (Exception ignored) {
        }
        OutputStream os = cr.openOutputStream(uri);
        if (os == null) {
            throw new IOException("Unable to open output stream for target URI");
        }
        return os;
    }

    private InputStream openInputStreamFor(String uriOrPath) throws IOException {
        if (uriOrPath.startsWith("content://")) {
            InputStream is = activity.getContentResolver().openInputStream(Uri.parse(uriOrPath));
            if (is == null) {
                throw new IOException("Unable to open content URI stream");
            }
            return is;
        }
        return new FileInputStream(resolveLocalFile(uriOrPath));
    }

    public static File resolveLocalFile(String uriOrPath) {
        if (uriOrPath.startsWith("file://")) {
            return new File(Uri.parse(uriOrPath).getPath());
        }
        return new File(uriOrPath);
    }

    private File resolveDraftFile(String moduleName, String draftId) throws IOException {
        File draftsDir = new File(activity.getFilesDir(), "drafts");
        if (!draftsDir.exists() && !draftsDir.mkdirs()) {
            throw new IOException("Unable to create drafts directory");
        }
        String fileName = sanitizeToken(moduleName) + "__" + sanitizeToken(draftId) + ".json";
        return new File(draftsDir, fileName);
    }

    private void addRecentFileInternal(Map<String, Object> meta, String module) {
        String uri = meta.get("uri") != null ? String.valueOf(meta.get("uri")) : null;
        if (uri == null || uri.isEmpty()) {
            return;
        }
        synchronized (PREFS_NAME) {
            List<RecordMap> list = loadRecentFilesList();
            list.removeIf(item -> uri.equals(item.get("uri")));

            RecordMap entry = new RecordMap();
            entry.put("uri", uri);
            entry.put("name", meta.get("name") != null ? meta.get("name") : extractNameFromPath(uri));
            entry.put("mimeType", meta.get("mimeType") != null ? meta.get("mimeType") : "application/octet-stream");
            entry.put("extension", meta.get("extension") != null ? meta.get("extension") : extractExtension(String.valueOf(entry.get("name"))));
            entry.put("size", meta.get("size") != null ? meta.get("size") : 0L);
            entry.put("module", module != null ? module : "viewer");
            entry.put("lastOpened", System.currentTimeMillis());

            list.add(0, entry);
            if (list.size() > MAX_RECENT_FILES) {
                list = new ArrayList<>(list.subList(0, MAX_RECENT_FILES));
            }
            prefs.edit().putString(KEY_RECENT_FILES, GSON.toJson(list)).apply();
        }
    }

    private List<RecordMap> loadRecentFilesList() {
        String raw = prefs.getString(KEY_RECENT_FILES, null);
        if (raw == null || raw.isEmpty()) {
            return new ArrayList<>();
        }
        try {
            RecordMap[] parsed = GSON.fromJson(raw, RecordMap[].class);
            return parsed != null ? new ArrayList<>(Arrays.asList(parsed)) : new ArrayList<>();
        } catch (Exception e) {
            return new ArrayList<>();
        }
    }

    private static String detectModuleFromExtension(String ext) {
        if (ext == null) return "viewer";
        switch (ext.toLowerCase(Locale.US)) {
            case "docx":
            case "doc":
            case "txt":
                return "word";
            case "xlsx":
            case "xls":
            case "csv":
                return "excel";
            case "pptx":
            case "ppt":
                return "slides";
            case "pdf":
                return "pdf";
            case "jpg":
            case "jpeg":
            case "png":
            case "webp":
                return "scan";
            default:
                return "viewer";
        }
    }

    private static String[] parseStringArray(String json) {
        if (json == null || json.trim().isEmpty()) {
            return null;
        }
        try {
            return GSON.fromJson(json, String[].class);
        } catch (Exception e) {
            return null;
        }
    }

    private static void seekOrSkip(FileInputStream fis, long offset) throws IOException {
        if (offset <= 0L) return;
        try {
            FileChannel channel = fis.getChannel();
            channel.position(offset);
        } catch (IOException nonSeekable) {
            skipFully(fis, offset);
        }
    }

    private static void skipFully(InputStream is, long toSkip) throws IOException {
        long remaining = toSkip;
        byte[] discard = new byte[8192];
        while (remaining > 0) {
            long skipped = is.skip(remaining);
            if (skipped > 0) {
                remaining -= skipped;
            } else {
                int r = is.read(discard, 0, (int) Math.min(discard.length, remaining));
                if (r < 0) break;
                remaining -= r;
            }
        }
    }

    private static int readFully(InputStream is, byte[] buffer, int maxBytes) throws IOException {
        int total = 0;
        while (total < maxBytes) {
            int r = is.read(buffer, total, maxBytes - total);
            if (r == -1) break;
            total += r;
        }
        return total;
    }

    private static byte[] readAllBytes(File file) throws IOException {
        ByteArrayOutputStream baos = new ByteArrayOutputStream((int) Math.min(file.length(), Integer.MAX_VALUE));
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

    private static void copyFile(File src, File dst) throws IOException {
        try (InputStream in = new BufferedInputStream(new FileInputStream(src), IO_BUFFER_SIZE);
             OutputStream out = new BufferedOutputStream(new FileOutputStream(dst), IO_BUFFER_SIZE)) {
            copyStream(in, out);
            out.flush();
        }
    }

    private static void copyFileAtomic(File src, File dst) throws IOException {
        File tmp = new File(dst.getParentFile(), dst.getName() + ".writing");
        copyFile(src, tmp);
        if (!tmp.renameTo(dst)) {
            copyFile(tmp, dst);
            //noinspection ResultOfMethodCallIgnored
            tmp.delete();
        }
    }

    private static String extractExtension(String fileName) {
        if (fileName == null) return "";
        int dot = fileName.lastIndexOf('.');
        if (dot < 0 || dot == fileName.length() - 1) return "";
        return fileName.substring(dot + 1).toLowerCase(Locale.US);
    }

    private static String extractNameFromPath(String path) {
        if (path == null || path.isEmpty()) return "Untitled";
        int slash = Math.max(path.lastIndexOf('/'), path.lastIndexOf(':'));
        String candidate = slash >= 0 ? path.substring(slash + 1) : path;
        return candidate.isEmpty() ? "Untitled" : candidate;
    }

    private static String sanitizeFileName(String name) {
        return name.replaceAll("[\\\\/:*?\"<>|]", "_").trim();
    }

    private static String sanitizeToken(String token) {
        if (token == null || token.isEmpty()) return "default";
        return token.replaceAll("[^a-zA-Z0-9_-]", "_");
    }

    private static String guessMimeType(String fileName) {
        String ext = extractExtension(fileName);
        switch (ext) {
            case "docx":
                return "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
            case "xlsx":
                return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
            case "pptx":
                return "application/vnd.openxmlformats-officedocument.presentationml.presentation";
            case "pdf":
                return "application/pdf";
            case "csv":
                return "text/csv";
            case "txt":
                return "text/plain";
            case "jpg":
            case "jpeg":
                return "image/jpeg";
            case "png":
                return "image/png";
            case "webp":
                return "image/webp";
            default:
                String guessed = MimeTypeMap.getSingleton().getMimeTypeFromExtension(ext);
                return guessed != null ? guessed : "application/octet-stream";
        }
    }

    private static void closeQuietly(java.io.Closeable closeable) {
        if (closeable != null) {
            try {
                closeable.close();
            } catch (IOException ignored) {
            }
        }
    }

    public void destroy() {
        for (WriteSession session : writeSessions.values()) {
            //noinspection ResultOfMethodCallIgnored
            session.tempFile.delete();
        }
        writeSessions.clear();
        ioExecutor.shutdownNow();
    }
}
