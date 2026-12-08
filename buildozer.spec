[app]
title = مكتبة مدرسية أشبال الأمة الشهيد ڨورين محمد بالأغواط 
package.name = schoollibrary
package.domain = dz.schoollibrary
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,ttf
version = 1.0.0
requirements = python3,kivy,openpyxl,arabic-reshaper,python-bidi
orientation = portrait
fullscreen = 0
android.minapi = 24
android.api = 35
android.archs = arm64-v8a, armeabi-v7a
icon.filename = %(source.dir)s/assets/School_Library_V1_Icon.ico
p4a.branch = develop
android.accept_sdk_license = True
android.permissions =

[buildozer]
log_level = 2
warn_on_root = 1
