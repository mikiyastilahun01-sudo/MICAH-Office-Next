# =========================================================================
# MICAH Office Next — R8 / ProGuard Keep Rules (Release Build)
# =========================================================================

# Preserve annotations, generics, and JavaScript bridge metadata
-keepattributes *Annotation*, Signature, InnerClasses, EnclosingMethod, JavascriptInterface

# Keep all WebView @JavascriptInterface methods across the app
-keepclassmembers class * {
    @android.webkit.JavascriptInterface <methods>;
}

# Keep our entire native bridge & OCR package intact
-keep class com.micah.office.** { *; }

# Gson serialization / deserialization rules
-keep class com.google.gson.** { *; }
-keep class * extends com.google.gson.TypeAdapter
-keep class * extends com.google.gson.TypeAdapterFactory
-keep class * extends com.google.gson.JsonSerializer
-keep class * extends com.google.gson.JsonDeserializer

# Tesseract4Android & Leptonica JNI native bindings (Ethiopic + English OCR)
-keep class com.googlecode.tesseract.android.** { *; }
-keep class com.googlecode.leptonica.android.** { *; }
-keepclassmembers class com.googlecode.tesseract.android.** { *; }
-keepclassmembers class com.googlecode.leptonica.android.** { *; }

# Google ML Kit Document Scanner & Text Recognition
-keep class com.google.mlkit.** { *; }
-dontwarn com.google.mlkit.**
-dontwarn com.google.android.gms.**

# AndroidX WebView & Print/Document helpers
-keep class androidx.webkit.** { *; }
-dontwarn javax.annotation.**
-dontwarn org.slf4j.**
