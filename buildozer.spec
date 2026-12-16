[app]
title = Kademe Derece
package.name = kademederece
package.domain = org.kademederece.app
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,json,xlsx
version = 1.0.0
requirements = python3,kivy==2.3.0,openpyxl,et_xmlfile,pypdf
orientation = portrait
fullscreen = 0
android.permissions = READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE
android.api = 33
android.minapi = 24
android.ndk = 25b
android.accept_sdk_license = True
android.archs = arm64-v8a,armeabi-v7a
android.allow_backup = True

[buildozer]
log_level = 2
warn_on_root = 1
