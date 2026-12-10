[app]

title = Boodes
package.name = boodes
package.domain = org.boodes

source.dir = .
source.include_exts = py,ttf,png,jpg,kv,atlas

version = 1.0.0

requirements = python3==3.11.9,hostpython3==3.11.9,kivy,arabic-reshaper,python-bidi,openpyxl

p4a.branch = master

orientation = portrait
fullscreen = 0

android.api = 35
android.minapi = 23
android.ndk = 25b
android.archs = arm64-v8a
android.accept_sdk_license = True

android.add_src = android_src
android.permissions = USE_BIOMETRIC

[buildozer]
log_level = 2
warn_on_root = 1
