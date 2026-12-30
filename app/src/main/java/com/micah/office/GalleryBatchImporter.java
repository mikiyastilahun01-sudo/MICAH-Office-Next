package com.micah.office;

import android.app.Activity;
import android.content.ClipData;
import android.content.ContentResolver;
import android.content.Intent;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Matrix;
import android.net.Uri;
import android.os.Handler;
import android.os.Looper;
import android.util.Base64;

import androidx.activity.ComponentActivity;
import androidx.activity.result.ActivityResult;
import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.contract.ActivityResultContracts;
import androidx.exifinterface.media.ExifInterface;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.UUID;
import java.util.concurrent.ExecutorService;

/**
 * Multi-photo batch importer for Scan Studio.
 * Allows selecting up to 50 gallery images at once, saves normalized high-res JPEGs
 * to app storage, and sends lightweight previews to WebView with live progress events.
 */
public class GalleryBatchImporter {

    private static final int PREVIEW_MAX_DIM = 720;

    private final ComponentActivity activity;
    private final FileBridge fileBridge;
    private final ExecutorService executor;
    private final Handler mainHandler = new Handler(Looper.getMainLooper());

    private volatile String pendingRequestId;
    private volatile int pendingMaxDim = 2000;
    private volatile int pendingMaxCount = 50;

    private final ActivityResultLauncher<Intent> multiImageLauncher;

    public GalleryBatchImporter(ComponentActivity activity, FileBridge fileBridge, ExecutorService executor) {
        this.activity = activity;
        this.fileBridge = fileBridge;
        this.executor = executor;

        this.multiImageLauncher = activity.registerForActivityResult(
                new ActivityResultContracts.StartActivityForResult(),
                this::onMultiImageResult
        );
    }

    public void pickMultipleImages(String requestId, int maxDimension, int maxCount) {
        mainHandler.post(() -> {
            try {
                pendingRequestId = requestId;
                pendingMaxDim = maxDimension > 0 ? Math.min(maxDimension, 2400) : 2000;
                pendingMaxCount = maxCount > 0 ? Math.min(maxCount, 50) : 50;

                Intent intent = new Intent(Intent.ACTION_OPEN_DOCUMENT);
                intent.addCategory(Intent.CATEGORY_OPENABLE);
                intent.setType("image/*");
                intent.putExtra(Intent.EXTRA_ALLOW_MULTIPLE, true);
                intent.addFlags(Intent.FLAG_GRANT_READ_URI_PERMISSION);
                multiImageLauncher.launch(intent);
            } catch (Throwable t) {
                pendingRequestId = null;
                fileBridge.dispatchResponse(requestId, false, null,
                        "Unable to open multi-image picker: " + t.getMessage());
            }
        });
    }

    private void onMultiImageResult(ActivityResult result) {
        final String reqId = pendingRequestId;
        final int maxDim = pendingMaxDim;
        final int maxCount = pendingMaxCount;
        pendingRequestId = null;

        if (reqId == null) return;

        Intent data = result.getData();
        if (result.getResultCode() != Activity.RESULT_OK || data == null) {
            Map<String, Object> cancelled = new HashMap<>();
            cancelled.put("cancelled", true);
            fileBridge.dispatchResponse(reqId, true, cancelled, null);
            return;
        }

        final List<Uri> uris = new ArrayList<>();
        ClipData clip = data.getClipData();
        if (clip != null && clip.getItemCount() > 0) {
            int limit = Math.min(clip.getItemCount(), maxCount);
            for (int i = 0; i < limit; i++) {
                Uri u = clip.getItemAt(i).getUri();
                if (u != null) uris.add(u);
            }
        } else if (data.getData() != null) {
            uris.add(data.getData());
        }

        if (uris.isEmpty()) {
            Map<String, Object> cancelled = new HashMap<>();
            cancelled.put("cancelled", true);
            fileBridge.dispatchResponse(reqId, true, cancelled, null);
            return;
        }

        executor.execute(() -> processSelectedUris(reqId, uris, maxDim));
    }

    private void processSelectedUris(String reqId, List<Uri> uris, int maxDim) {
        try {
            File scansRoot = new File(activity.getFilesDir(), "scans");
            File batchDir = new File(scansRoot, "gallery_" + System.currentTimeMillis());
            if (!batchDir.exists() && !batchDir.mkdirs()) {
                throw new IOException("Unable to create gallery scan directory");
            }

            int total = uris.size();
            int skipped = 0;
            List<Object> pages = new ArrayList<>(total);

            for (int i = 0; i < total; i++) {
                Map<String, Object> progress = new HashMap<>();
                progress.put("current", i + 1);
                progress.put("total", total);
                progress.put("percent", Math.round(((i + 1) * 100f) / total));
                fileBridge.dispatchEvent("galleryImportProgress", progress);

                try {
                    FileBridge.RecordMap page = saveNormalizedGalleryImage(uris.get(i), batchDir, i + 1, maxDim);
                    pages.add(page);
                } catch (Throwable perImageErr) {
                    skipped++;
                }
            }

            if (pages.isEmpty()) {
                fileBridge.dispatchResponse(reqId, false, null, "Unable to decode the selected image(s).");
                return;
            }

            Map<String, Object> payload = new HashMap<>();
            payload.put("cancelled", false);
            payload.put("count", pages.size());
            payload.put("skipped", skipped);
            payload.put("pages", pages);
            fileBridge.dispatchResponse(reqId, true, payload, null);
        } catch (Throwable t) {
            fileBridge.dispatchResponse(reqId, false, null,
                    "Batch gallery import failed: " + t.getMessage());
        }
    }

    private FileBridge.RecordMap saveNormalizedGalleryImage(Uri uri, File batchDir, int index, int maxDim)
            throws IOException {
        ContentResolver cr = activity.getContentResolver();

        int rotation = 0;
        try (InputStream exifIn = cr.openInputStream(uri)) {
            if (exifIn != null) {
                ExifInterface exif = new ExifInterface(exifIn);
                int ori = exif.getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL);
                if (ori == ExifInterface.ORIENTATION_ROTATE_90) rotation = 90;
                else if (ori == ExifInterface.ORIENTATION_ROTATE_180) rotation = 180;
                else if (ori == ExifInterface.ORIENTATION_ROTATE_270) rotation = 270;
            }
        } catch (Exception ignored) {
        }

        BitmapFactory.Options bounds = new BitmapFactory.Options();
        bounds.inJustDecodeBounds = true;
        try (InputStream is = cr.openInputStream(uri)) {
            if (is == null) throw new IOException("Cannot open image stream");
            BitmapFactory.decodeStream(is, null, bounds);
        }

        int sample = 1;
        int longest = Math.max(bounds.outWidth, bounds.outHeight);
        while (longest / sample > maxDim * 2) {
            sample *= 2;
        }

        BitmapFactory.Options opts = new BitmapFactory.Options();
        opts.inSampleSize = sample;
        Bitmap decoded;
        try (InputStream is = cr.openInputStream(uri)) {
            if (is == null) throw new IOException("Cannot open image stream");
            decoded = BitmapFactory.decodeStream(is, null, opts);
        }
        if (decoded == null) {
            throw new IOException("Unsupported or corrupted image");
        }

        Bitmap finalBmp = decoded;
        float scale = 1f;
        int curMax = Math.max(decoded.getWidth(), decoded.getHeight());
        if (curMax > maxDim) {
            scale = (float) maxDim / (float) curMax;
        }
        if (rotation != 0 || scale < 1f) {
            Matrix m = new Matrix();
            if (scale < 1f) m.postScale(scale, scale);
            if (rotation != 0) m.postRotate(rotation);
            Bitmap transformed = Bitmap.createBitmap(
                    decoded, 0, 0, decoded.getWidth(), decoded.getHeight(), m, true
            );
            if (transformed != decoded) decoded.recycle();
            finalBmp = transformed;
        }

        String fileName = "Gallery_" + index + "_" + UUID.randomUUID().toString().substring(0, 6) + ".jpg";
        File destFile = new File(batchDir, fileName);

        try {
            try (FileOutputStream fos = new FileOutputStream(destFile)) {
                finalBmp.compress(Bitmap.CompressFormat.JPEG, 90, fos);
                fos.flush();
            }

            String previewUrl = buildPreviewDataUrl(finalBmp, PREVIEW_MAX_DIM);

            FileBridge.RecordMap page = new FileBridge.RecordMap();
            page.put("path", destFile.getAbsolutePath());
            page.put("name", fileName);
            page.put("size", destFile.length());
            page.put("width", finalBmp.getWidth());
            page.put("height", finalBmp.getHeight());
            page.put("previewDataUrl", previewUrl);
            return page;
        } finally {
            finalBmp.recycle();
        }
    }

    private static String buildPreviewDataUrl(Bitmap bmp, int maxPreviewDim) {
        int w = bmp.getWidth();
        int h = bmp.getHeight();
        int longest = Math.max(w, h);
        Bitmap preview = bmp;
        if (longest > maxPreviewDim) {
            float s = (float) maxPreviewDim / (float) longest;
            preview = Bitmap.createScaledBitmap(
                    bmp,
                    Math.max(1, Math.round(w * s)),
                    Math.max(1, Math.round(h * s)),
                    true
            );
        }
        try {
            ByteArrayOutputStream baos = new ByteArrayOutputStream();
            preview.compress(Bitmap.CompressFormat.JPEG, 78, baos);
            return "data:image/jpeg;base64," + Base64.encodeToString(baos.toByteArray(), Base64.NO_WRAP);
        } finally {
            if (preview != bmp) {
                preview.recycle();
            }
        }
    }
}
