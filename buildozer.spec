[app]

# (str) Title of your application
title = SmartSavingsPro

# (str) Package name
package.name = smartsavingspro

# (str) Package domain (needed for android/ios packaging)
package.domain = org.adiputra

# (str) Source code where the main.py live
source.dir = .

# (list) Source files to include (let empty to include all the files)
source.include_exts = py,png,jpg,kv,atlas,json,csv

# (str) Application versioning (method 1)
version = 1.0.0

# (list) Application requirements
# Catatan: aplikasi Tkinter bawaan Windows tidak bisa langsung di-bundle di Buildozer;
# gunakan Kivy / KivyMD untuk UI Android.
requirements = python3,kivy

# (str) Supported orientation (one of landscape, sensorLandscape, portrait or all)
orientation = portrait

# (bool) Indicate if the application should be fullscreen or not
fullscreen = 0

# (list) Permissions
android.permissions = INTERNET

# (int) Target Android API, should be as high as possible.
android.api = 33

# (int) Minimum API your APK will support.
android.minapi = 21

# (int) Android SDK version to use
android.sdk = 33

# (str) Android NDK version to use
android.ndk = 25b

# (bool) Use --private data storage (True) or --dir public storage (False)
android.private_storage = True

# (str) Android entry point, default is ok for Kivy-based app
# android.entrypoint = org.kivy.android.PythonActivity

# (list) List of Java .jar files to add to the libs so that they can be accessed from main.py
# android.add_jars = foo.jar,bar.jar

# (list) List of Java files to add to the android project (can bejar or a directory containing jars)
# android.add_src =

# (list) Android indefatigable services
# services =

# (bool) copy library instead of adding as reference
# android.copy_libs = 1

# (list) The Android archs to deploy for, choices: armeabi-v7a, arm64-v8a, x86, x86_64
android.archs = arm64-v8a, armeabi-v7a

# (bool) enables Android backup feature (Android API >= 23)
android.allow_backup = True

# (str) XML file for custom backup rules (see android.allow_backup)
# android.backup_rules =

# (str) If you need to insert variables into your AndroidManifest.xml
# android.manifest_placeholders =

# (bool) skip source code compilation (for faster debug builds)
android.skip_update = False

# (bool) If True, then automatic SDK license acceptance will be enforced.
android.accept_sdk_license = True

# (str) python-for-android branch to use, defaults to master
p4a.branch = master

# (str) OUString for p4a bootstrap
# p4a.bootstrap = sdl2

# (int) port number to specify an explicit port to send logs to
# android.logcat_port = 5009

# (str) Presplash of the application
# presplash.filename = %(source.dir)s/data/presplash.png

# (str) Icon of the application
# icon.filename = %(source.dir)s/data/icon.png

# (str) XML file to replace default android manifest (do not use unless you know what you're doing)
# android.manifest =

# (str) Python for android extra arguments
# p4a.extra_args =

# (bool) Use AndroidX support libraries (True is recommended)
android.enable_androidx = True

# (list) Android additional libraries to copy into libs/armeabi
# android.add_libs_armeabi = libs/android/*.so
# android.add_libs_arm64_v8a = libs/android/*.so
# android.add_libs_armeabi_v7a = libs/android/*.so
# android.add_libs_x86 = libs/android/*.so
# android.add_libs_mips = libs/android/*.so

# (bool) Indicate whether the screen should stay on
# wakelock = False

# (list) Android application meta-data to set (key=value format)
# android.meta_data =

# (list) Android library project to add (will be added as a
# project.properties reference.)
# android.library_references =

# (list) Android shared libraries which will be added to lib/rslibs/
# android.add_aars =

# (list) Gradle dependencies to add
# android.gradle_dependencies =

# (bool) Enable AndroidX for gradle
# android.gradle_enable_androidx = True

# (str) Path to custom keystore
# android.release_artifact = aab

# (str) Path to custom keystore for release builds
# android.keystore =

# (str) The format used to package the application for release mode (aab or apk or aar)
# android.release_artifact = apk

# (str) The Android archs to deploy for release builds
# android.release_archs = arm64-v8a

# (bool) Whether to force compile the application on first run
# android.force_compile = False

# (str) The buildozer log level (0 = error only, 1 = info, 2 = debug)
log_level = 2

# (int) Display warning if buildozer is run as root (0 = False, 1 = True)
warn_on_root = 1

# (str) Path to custom build directory (useful for caching in CI)
# build_dir = ./.buildozer

# (str) Path to custom bin directory (useful for caching in CI)
# bin_dir = ./bin

[buildozer]

# (int) Log level (0 = error only, 1 = info, 2 = debug)
log_level = 2

# (int) Display warning if buildozer is run as root (0 = False, 1 = True)
warn_on_root = 1