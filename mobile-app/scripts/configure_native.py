#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
自动修补 Capacitor 生成的 Android / iOS 原生工程配置：
1. Android:
   - 开启 android:usesCleartextTraffic="true"（允许直连 http://211.142.110.42:9874 明文 SOAP 接口）
   - 确保声明 android.permission.INTERNET 权限
   - 注入固定 PKCS12 签名（keystore/kaifeng-air.p12），确保每次云端打包生成的正式版 APK 签名一致，支持手机直接覆盖升级不丢本地缓存
2. iOS:
   - Info.plist 开启 NSAppTransportSecurity -> NSAllowsArbitraryLoads = True（允许直连明文 HTTP 接口）
   - 开启 UIFileSharingEnabled 与 LSSupportsOpeningDocumentsInPlace（可在 iPhone「文件」App 中直接查看导出的 Excel）
"""
import os
import plistlib
import re
import sys

APP_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def patch_android():
    manifest_path = os.path.join(APP_DIR, "android", "app", "src", "main", "AndroidManifest.xml")
    if os.path.exists(manifest_path):
        with open(manifest_path, "r", encoding="utf-8") as f:
            xml = f.read()

        if "android.permission.INTERNET" not in xml:
            xml = xml.replace(
                "</manifest>",
                '    <uses-permission android:name="android.permission.INTERNET" />\n</manifest>',
            )

        if "usesCleartextTraffic" not in xml:
            xml = re.sub(
                r"<application\b",
                '<application android:usesCleartextTraffic="true"',
                xml,
                count=1,
            )
        else:
            xml = re.sub(
                r'android:usesCleartextTraffic="false"',
                'android:usesCleartextTraffic="true"',
                xml,
            )

        with open(manifest_path, "w", encoding="utf-8") as f:
            f.write(xml)
        print("[configure_native] Patched AndroidManifest.xml (cleartext HTTP + INTERNET)")

    gradle_path = os.path.join(APP_DIR, "android", "app", "build.gradle")
    keystore_path = os.path.join(APP_DIR, "keystore", "kaifeng-air.p12")
    if os.path.exists(gradle_path) and os.path.exists(keystore_path):
        with open(gradle_path, "r", encoding="utf-8") as f:
            gradle = f.read()

        if "kaifeng-air.p12" not in gradle:
            signing_block = """
    signingConfigs {
        release {
            storeFile file("../../keystore/kaifeng-air.p12")
            storePassword "kaifeng853"
            keyAlias "kaifengair"
            keyPassword "kaifeng853"
            storeType "PKCS12"
        }
    }
"""
            # 在 buildTypes 之前插入 signingConfigs，并在 release 中引用 signingConfigs.release
            if "buildTypes {" in gradle:
                gradle = gradle.replace("    buildTypes {", signing_block + "    buildTypes {", 1)
                gradle = re.sub(
                    r"(buildTypes\s*\{\s*release\s*\{)",
                    r"\1\n            signingConfig signingConfigs.release",
                    gradle,
                    count=1,
                )
            with open(gradle_path, "w", encoding="utf-8") as f:
                f.write(gradle)
            print("[configure_native] Patched android/app/build.gradle (persistent PKCS12 release signing)")


def patch_ios():
    plist_path = os.path.join(APP_DIR, "ios", "App", "App", "Info.plist")
    if not os.path.exists(plist_path):
        return
    with open(plist_path, "rb") as f:
        pl = plistlib.load(f)

    pl["CFBundleDisplayName"] = "开封空气统计"
    ats = pl.get("NSAppTransportSecurity")
    if not isinstance(ats, dict):
        ats = {}
    ats["NSAllowsArbitraryLoads"] = True
    pl["NSAppTransportSecurity"] = ats
    pl["UIFileSharingEnabled"] = True
    pl["LSSupportsOpeningDocumentsInPlace"] = True

    with open(plist_path, "wb") as f:
        plistlib.dump(pl, f)
    print("[configure_native] Patched iOS Info.plist (ATS cleartext HTTP + Files sharing)")


if __name__ == "__main__":
    target = sys.argv[1] if len(sys.argv) > 1 else "all"
    if target in ("all", "android"):
        patch_android()
    if target in ("all", "ios"):
        patch_ios()
