plugins {
    id("com.android.application")
    id("org.jetbrains.kotlin.android")
}

android {
    namespace = "com.myapps.docreader"
    compileSdk = 35

    defaultConfig {
        applicationId = "com.myapps.docreader"
        minSdk = 24
        targetSdk = 34
        versionCode = (System.getenv("VERSION_CODE") ?: "1").toInt()
        versionName = "1.0." + (System.getenv("VERSION_CODE") ?: "0")
    }

    // Personal sideloaded app: the signing key lives in the (private) repo so every
    // CI build has the same signature and updates install over the previous version.
    signingConfigs {
        create("release") {
            val ks = System.getenv("KEYSTORE_FILE")?.takeIf { file(it).exists() }
            if (ks != null) {
                storeFile = file(ks)
                storePassword = System.getenv("KEYSTORE_PASSWORD")
                keyAlias = System.getenv("KEY_ALIAS")
                keyPassword = System.getenv("KEY_PASSWORD")
            } else {
                storeFile = file("signing.keystore")
                storePassword = "android"
                keyAlias = "docreader"
                keyPassword = "android"
            }
        }
    }

    buildTypes {
        release {
            isMinifyEnabled = false
            signingConfig = signingConfigs.getByName("release")
        }
    }

    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }
    kotlinOptions { jvmTarget = "17" }
    buildFeatures { viewBinding = true }
    packaging {
        resources {
            excludes += listOf("META-INF/versions/**", "META-INF/DEPENDENCIES", "META-INF/LICENSE*", "META-INF/NOTICE*", "META-INF/*.md", "module-info.class")
        }
    }
    androidResources {
        // keep pdf.js font files and scripts uncompressed-safe
        noCompress += listOf("pfb")
    }
}

dependencies {
    implementation("androidx.core:core-ktx:1.13.1")
    implementation("androidx.appcompat:appcompat:1.7.0")
    implementation("androidx.activity:activity-ktx:1.9.3")
    implementation("androidx.recyclerview:recyclerview:1.3.2")
    implementation("androidx.webkit:webkit:1.12.1")
    implementation("androidx.exifinterface:exifinterface:1.3.7")
    implementation("com.google.android.material:material:1.12.0")
    implementation("androidx.lifecycle:lifecycle-runtime-ktx:2.8.7")
    implementation("org.jetbrains.kotlinx:kotlinx-coroutines-android:1.9.0")
    // Word 97-2003 (.doc) with its layout (tables, right-to-left, fonts); math is only for Excel formulas
    implementation("org.apache.poi:poi-scratchpad:5.4.1") {
        exclude(group = "org.apache.commons", module = "commons-math3")
    }
}
