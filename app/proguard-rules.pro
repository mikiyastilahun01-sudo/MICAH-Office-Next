# Keep WebView JavascriptInterface methods intact
-keepclassmembers class * {
    @android.webkit.JavascriptInterface <methods>;
}

# Keep MICAH Office Native Bridge classes
-keep class com.micah.office.** { *; }

# Keep Gson serialization models
-keepattributes Signature
-keepattributes *Annotation*
-keep class com.google.gson.** { *; }
