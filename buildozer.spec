[app]

title = SMSReminder

package.name = smsreminder
package.domain = org.icdschool

source.dir = .
source.include_exts = py,kv,json,png,jpg

version = 1.0

requirements = python3==3.12.10,hostpython3==3.12.10,kivy==2.3.0,pyjnius,openpyxl,et_xmlfile

orientation = portrait
fullscreen = 0

android.permissions = SEND_SMS

android.archs = arm64-v8a

android.api = 33
android.minapi = 24
android.ndk = 25b

android.accept_sdk_license = True

p4a.branch = master

[buildozer]

log_level = 2
warn_on_root = 1
