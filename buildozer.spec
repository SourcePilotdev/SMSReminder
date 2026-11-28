[app]
title = SMSReminder
package.name = smsreminder
package.domain = org.icdschool
source.dir = .
source.include_exts = py
version = 1.0
requirements = python3,kivy==2.3.0,sqlite3,pyjnius,openpyxl,et_xmlfile
orientation = portrait
android.permissions = SEND_SMS
android.archs = arm64-v8a
android.accept_sdk_license = True

[buildozer]
log_level = 2
