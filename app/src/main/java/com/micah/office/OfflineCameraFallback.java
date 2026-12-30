package com.micah.office;

import android.Manifest;
import android.app.Activity;
import android.content.Intent;
import android.content.pm.PackageInfo;
import android.content.pm.PackageManager;
import android.graphics.Bitmap;
import android.graphics.BitmapFactory;
import android.graphics.Matrix;
import android.net.Uri;
import android.os.Handler;
import android.os.Looper;
import android.provider.MediaStore;
import android.util.Base64;

import androidx.activity.ComponentActivity;
import androidx.activity.result.ActivityResult;
import androidx.activity.result.ActivityResultLauncher;
import androidx.activity.result.contract.ActivityResultContracts;
import androidx.core.content.ContextCompat;
import androidx.core.content.FileProvider;
import androidx.exifinterface.media.ExifInterface;

import java.io.ByteArrayOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;
import java.util.concurrent.ExecutorService;

/**
 * 100% Offline Camera Fallback for Scan Studio.
 * Automatically activates when Google ML Kit Document Scanner cannot run offline
 * on first launch (before Play Services downloads the ML Kit scanner module).
 */
public class OfflineCameraFallback {

    private final ComponentActivity activity;
    private final FileBridge fileBridge;
    private final ExecutorService executor;
    private final Handler mainHandler = new Handler(Looper.getMainLooper());

    private volatile String pendingRequestId;
    private volatile File pendingCaptureFile;

    private final ActivityResultLauncher<Intent> cameraLauncher;
    private final ActivityResultLauncher<String> cameraPermLauncher;

    public OfflineCameraFallback(ComponentActivity activity, FileBridge fileBridge, ExecutorService executor) {
        this.activity = activity;
        this.fileBridge = fileBridge;
        this.executor = executor;

        this.cameraLauncher = activity.registerForActivityResult(
                new ActivityResultContracts.StartActivityForResult(),
                this::onCameraResult
        );

        this.cameraPermLauncher = activity.registerForActivityResult(
                new ActivityResultContracts.RequestPermission(),
                granted -> {
                    String reqId = pendingRequestId;
                    if (reqId == null) return;
                    if (Boolean.TRUE.equals(granted)) {
                        launchSystemCamera(reqId);
                    } else {
                        pendingRequestId = null;
                        fileBridge.dispatchResponse(reqId, false, null,
                                "Camera permission denied. Enable camera access to scan documents offline.");
                    }
                }
        );
    }

    public void startOfflineCameraCapture(String requestId) {
        mainHandler.post(() -> {
            pendingRequestId = requestId;
            if (isCameraPermissionDeclaredInManifest()
                    && ContextCompat.checkSelfPermission(activity, Manifest.permission.CAMERA)
                    != PackageManager.PERMISSION_GRANTED) {
                cameraPermLauncher.launch(Manifest.permission.CAMERA);
                return;
            }
            launchSystemCamera(requestId);
        });
    }

    private void launchSystemCamera(String requestId) {
        try {
            File targetFile = createCaptureFile();
            Uri outputUri = resolveFileProviderUri(targetFile);

            Intent intent = new Intent(MediaStore.ACTION_IMAGE_CAPTURE);
            intent.putExtra(MediaStore.EXTRA_OUTPUT, outputUri);
            intent.addFlags(Intent.FLAG_GRANT_WRITE_URI_PERMISSION | Intent.FLAG_GRANT_READ_URI_PERMISSION);

            pendingCaptureFile = targetFile;
            cameraLauncher.launch(intent);
        } catch (Throwable t) {
            pendingRequestId = null;
            pendingCaptureFile = null;
            fileBridge.dispatchResponse(requestId, false, null,
                    "Offline camera unavailable: " + t.getMessage());
        }
    }

    private void onCameraResult(ActivityResult result) {
        final String reqId = pendingRequestId;
        final File captured = pendingCaptureFile;
        pendingRequestId = null;
        pendingCaptureFile = null;

        if (reqId == null) return;

        if (result.getResultCode() != Activity.RESULT_OK || captured == null || !captured.exists() || captured.length() == 0) {
            if (captured != null && captured.exists()) {
                //noinspection ResultOfMethodCallIgnored
                captured.delete();
            }
            Map<String, Object> cancelled = new HashMap<>();
            cancelled.put("cancelled", true);
            fileBridge.dispatchResponse(reqId, true, cancelled, null);
            return;
        }

        executor.execute(() -> {
            try {
                FileBridge.RecordMap pageInfo = normalizeCapturedScan(captured);
                List<FileBridge.RecordMap> pages = new ArrayList<>();
                pages.add(pageInfo);

                Map<String, Object> payload = new HashMap<>();
                payload.put("cancelled", false);
                payload.put("fallbackCamera", true);
                payload.put("pages", pages);
                fileBridge.dispatchResponse(reqId, true, payload, null);
            } catch (Throwable t) {
                fileBridge.dispatchResponse(reqId, false, null,
                        "Failed to process captured photo: " + t.getMessage());
            }
        });
    }

    private File createCaptureFile() throws IOException {
        File dir = new File(activity.getCacheDir(), "share");
        if (!dir.exists() && !dir.mkdirs()) {
            throw new IOException("Unable to create camera capture directory");
        }
        return new File(dir, "cam_raw_" + System.currentTimeMillis() + ".jpg");
    }

    private Uri resolveFileProviderUri(File file) {
        return FileProvider.getUriForFile(
                activity,
                BuildConfig.APPLICATION_ID + ".fileprovider",
                file
        );
    }

    private FileBridge.RecordMap normalizeCapturedScan(File rawFile) throws IOException {
        int rotation = 0;
        try {
            ExifInterface exif = new ExifInterface(rawFile.getAbsolutePath());
            int ori = exif.getAttributeInt(ExifInterface.TAG_ORIENTATION, ExifInterface.ORIENTATION_NORMAL);
            if (ori == ExifInterface.ORIENTATION_ROTATE_90) rotation = 90;
            else if (ori == ExifInterface.ORIENTATION_ROTATE_180) rotation = 180;
            else if (ori == ExifInterface.ORIENTATION_ROTATE_270) rotation = 270;
        } catch (Exception ignored) {
        }

        BitmapFactory.Options bounds = new BitmapFactory.Options();
        bounds.inJustDecodeBounds = true;
        BitmapFactory.decodeFile(rawFile.getAbsolutePath(), bounds);

        int maxDim = 2000;
        int sample = 1;
        int longest = Math.max(bounds.outWidth, bounds.outHeight);
        while (longest / sample > maxDim * 2) {
            sample *= 2;
        }

        BitmapFactory.Options opts = new BitmapFactory.Options();
        opts.inSampleSize = sample;
        Bitmap decoded = BitmapFactory.decodeFile(rawFile.getAbsolutePath(), opts);
        if (decoded == null) {
            throw new IOException("Unable to decode captured camera photo");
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
            Bitmap rotated = Bitmap.createBitmap(decoded, 0, 0, decoded.getWidth(), decoded.getHeight(), m, true);
            if (rotated != decoded) decoded.recycle();
            finalBmp = rotated;
        }

        File scansDir = new File(activity.getFilesDir(), "scans");
        if (!scansDir.exists()) {
            //noinspection ResultOfMethodCallIgnored
            scansDir.mkdirs();
        }
        String fileName = "Scan_" + System.currentTimeMillis() + ".jpg";
        File savedFile = new File(scansDir, fileName);

        try {
            try (FileOutputStream fos = new FileOutputStream(savedFile)) {
                finalBmp.compress(Bitmap.CompressFormat.JPEG, 92, fos);
                fos.flush();
            }

            // Build lightweight preview Data URL (max 900px)
            String previewUrl = buildPreviewDataUrl(finalBmp, 900);

            FileBridge.RecordMap page = new FileBridge.RecordMap();
            page.put("path", savedFile.getAbsolutePath());
            page.put("name", fileName);
            page.put("previewDataUrl", previewUrl);
            page.put("width", finalBmp.getWidth());
            page.put("height", finalBmp.getHeight());
            return page;
        } finally {
            finalBmp.recycle();
            //noinspection ResultOfMethodCallIgnored
            rawFile.delete();
        }
    }

    private static String buildPreviewDataUrl(Bitmap bmp, int maxPreviewDim) {
        int w = bmp.getWidth();
        int h = bmp.getHeight();
        int longest = Math.max(w, h);
        Bitmap preview = bmp;
        if (longest > maxPreviewDim) {
            float s = (float) maxPreviewDim / (float) longest;
            preview = Bitmap.createScaledBitmap(bmp, Math.max(1, Math.round(w * s)), Math.max(1, Math.round(h * s)), true);
        }
        try {
            ByteArrayOutputStream baos = new ByteArrayOutputStream();
            preview.compress(Bitmap.CompressFormat.JPEG, 82, baos);
            return "data:image/jpeg;base64," + Base64.encodeToString(baos.toByteArray(), Base64.NO_WRAP);
        } finally {
            if (preview != bmp) {
                preview.recycle();
            }
        }
    }

    private boolean isCameraPermissionDeclaredInManifest() {
        try {
            PackageInfo info = activity.getPackageManager().getPackageInfo(
                    activity.getPackageName(),
                    PackageManager.GET_PERMISSIONS
            );
            if (info.requestedPermissions != null) {
                for (String p : info.requestedPermissions) {
                    if (Manifest.permission.CAMERA.equals(p)) {
                        return true;
                    }
                }
            }
        } catch (Exception ignored) {
        }
        return false;
    }
}
