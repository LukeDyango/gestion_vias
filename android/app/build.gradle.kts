plugins {
    id("com.android.application")
}

// URL de la web app: se toma de -PappUrl (workflow) o del archivo android/app_url.txt
val appUrl: String = (project.findProperty("appUrl") as String?)?.trim()?.takeIf { it.isNotEmpty() }
    ?: rootProject.file("app_url.txt").readText().trim()
val verCode: Int = (project.findProperty("versionCode") as String?)?.toIntOrNull() ?: 1
val releaseKeystore = rootProject.file("release.jks")

android {
    namespace = "cl.sacyr.gestionvias"
    compileSdk = 35

    defaultConfig {
        applicationId = "cl.sacyr.gestionvias"
        minSdk = 24
        targetSdk = 35
        versionCode = verCode
        versionName = "1.0.$verCode"
        buildConfigField("String", "APP_URL", "\"$appUrl\"")
    }

    buildFeatures {
        buildConfig = true
    }

    signingConfigs {
        create("release") {
            if (releaseKeystore.exists()) {
                storeFile = releaseKeystore
                storePassword = System.getenv("KEYSTORE_PASSWORD")
                keyAlias = System.getenv("KEY_ALIAS")
                keyPassword = System.getenv("KEY_PASSWORD")
            }
        }
    }

    buildTypes {
        release {
            isMinifyEnabled = false
            // Con llave propia (secret de GitHub) las actualizaciones se instalan encima;
            // sin ella se firma con la llave debug.
            signingConfig = if (releaseKeystore.exists()) signingConfigs.getByName("release")
                            else signingConfigs.getByName("debug")
        }
    }

    lint {
        checkReleaseBuilds = false
    }

    compileOptions {
        sourceCompatibility = JavaVersion.VERSION_17
        targetCompatibility = JavaVersion.VERSION_17
    }
}

dependencies {
    implementation("androidx.webkit:webkit:1.12.1")
}
