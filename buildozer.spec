[app]
title = Azzam Office
package.name = azzamoffice
package.domain = com.azzam
source.dir = .
source.include_exts = py
source.exclude_patterns = test_*.py
version = 1.0
requirements = python3,sqlite3,pyjnius,android
orientation = portrait
fullscreen = 0
android.permissions = INTERNET
android.api = 33
android.minapi = 24
android.archs = arm64-v8a, armeabi-v7a
android.accept_sdk_license = True
p4a.bootstrap = webview
p4a.port = 8765

[buildozer]
log_level = 2
warn_on_root = 1
