# 开封空气统计（5合1 独立手机 App）云端打包与安装教程

本工程已将原来的两个网站（8088 通许24小时+实时盯盘、8090 全市71乡镇日报+周月排名）合并为**一个完全脱离旧手机服务器与 cpolar 的独立跨平台 App**（`mobile-app/`），装在安卓或苹果手机上即可直接联网查数、本地永久缓存、一键生成带动态公式的 `.xlsx` 并分享到微信 / WPS。

---

## 一、先在 Mac 上双击预览体验（可选）
直接双击项目目录下的 **`本机预览App.command`**，浏览器会自动打开 `http://127.0.0.1:8095/`，按 `Option + Cmd + I` 切换手机视图即可在电脑上直接测试 5 个底部页签与 Excel 导出。

---

## 二、推送到 GitHub 自动云端编译（免装几十 G 编译环境）

因为你当前的 `origin` 绑定在 Gitee，我们保留 Gitee 不动，额外加一个 `github` 远程地址来触发 GitHub Actions 免费云端编译：

### 第 1 步：在 GitHub 新建一个仓库
1. 打开 https://github.com/new （若无账号先免费注册一个）。
2. Repository name 填：`air-stats`。
3. 选 **Public**（公开仓库可无限免费使用 GitHub Actions macOS + Linux 云端打包；仓库里不含你的本地缓存数据），不要勾选 Initialize with README，直接点 **Create repository**。
4. 若尚未生成过 GitHub Token，点右上角头像 → **Settings** → 最下方 **Developer settings** → **Personal access tokens** → **Tokens (classic)** → **Generate new token (classic)**，勾选 **`repo`** 和 **`workflow`** 两个权限生成 Token（推送密码填这个 Token）。

### 第 2 步：在 Mac 终端执行一键提交并推送到 GitHub
把下面命令里的 `你的GitHub用户名` 换成你自己的用户名后，在终端执行：

```bash
cd ~/Desktop/空气质量统计
git add .
git commit -m "新增5合1独立跨平台手机App与GitHub云端自动打包"
git remote remove github 2>/dev/null || true
git remote add github https://github.com/你的GitHub用户名/air-stats.git
git push -u github main
```

---

## 三、下载编译好的安卓 `.apk` 与苹果 `.ipa`

1. 推送成功后，打开你的 GitHub 仓库页面，点击顶部的 **`Actions`** 标签页。
2. 你会看到 **`Build Android APK & iOS IPA`** 正在运行（黄色圆圈转圈），大约 **3 ~ 5 分钟**全部变成绿色对勾 ✅。
3. 变绿后，回到仓库首页右侧点击 **`Releases` → `开封空气统计 App 最新安装包 (Android + iOS)`**（或者点进刚才那次 Actions 最底部的 `Artifacts`），即可直接下载两个安装包：
   - **`开封空气统计-Android.apk`**（安卓正式签名安装包）
   - **`开封空气统计-iOS自签包.ipa`**（苹果 iPhone / iPad 安装包）

---

## 四、手机安装方法

### 1. 安卓手机（永久有效，点开即装）
- 把 **`开封空气统计-Android.apk`** 发到微信/QQ 或手机浏览器直接下载，点击安装即可。
- 已内置固定签名证书（`mobile-app/keystore/kaifeng-air.p12`），以后每次在 GitHub 更新代码重新打包后，新 APK **可以直接覆盖安装**，手机里已缓存的历史日报和小时数据不会丢失。

### 2. 苹果 iPhone / iPad（免费个人 Apple ID 自签安装）
因为你的 Mac 是 macOS 13.7，最省心且支持最新 iOS 17 / 18+ 的免费安装方式是使用 **Sideloadly**：
1. 在你的 Mac（或任意 Windows 电脑）下载安装免费工具 **Sideloadly**：https://sideloadly.io/
2. 用数据线把 iPhone 连上电脑，在 iPhone 上点「信任此电脑」。
   - 若是 iOS 16 及以上，首次自签需在 iPhone 打开：**设置 → 隐私与安全性 → 滑到最底部开启「开发者模式」** 并重启一次手机。
3. 打开 Sideloadly：
   - 把下载好的 **`开封空气统计-iOS自签包.ipa`** 拖进左侧 IPA 图标框；
   - 在 `Apple Account` 填入你自己的普通 Apple ID 邮箱，点击 **`Start`**（首次会让你输入 Apple ID 密码及双重验证码，仅直接发往苹果官方服务器申请个人免费开发证书）。
4. 进度走到 `Done!` 后，iPhone 桌面上就会出现 **「开封空气统计」** App！
5. 首次打开前，去 iPhone **设置 → 通用 → VPN与设备管理 → 开发者App**，点击你的 Apple ID 选择 **「信任」**，之后即可直接点开全屏独立运行！
   - *注：苹果对免费个人 Apple ID 自签限制 7 天有效期，到期前连一下电脑点 Sideloadly 重签（或勾选 Sideloadly 的 Wi-Fi 自动续签）即可，App 内缓存数据在重签时完整保留。*
