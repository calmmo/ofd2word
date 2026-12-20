# 如何拿到 Windows exe（无需 Win 电脑）

你已经有了云端自动打包配置，只需要用浏览器在 GitHub 上操作几步，**约 5 分钟**就能下载到 exe。全程免费，不需要你有 Windows 电脑。

---

## 原理（一句话）

GitHub 提供免费的 Windows 云主机。把代码传上去，它会按我写好的 `build.yml` 配置自动在 Windows 上打包成 exe，打包好后你去网页下载即可。

---

## 第一步：注册 GitHub（已有账号可跳过）

打开 https://github.com ，用邮箱注册一个账号。

---

## 第二步：新建一个仓库（Repo）

1. 登录后，点右上角 **「+」→「New repository」**。
2. 填写：
   - Repository name：随便填，例如 `ofd2word`
   - 选 **Public**（私有也行，但 Public 更简单）
   - **不要**勾选 "Add a README file" 等任何初始化选项（保持空仓库）
3. 点 **「Create repository」**。

---

## 第三步：上传文件

创建好后页面会显示 "Quick setup"。点 **「uploading an existing file」**（上传已有文件）这个链接。

然后：
1. 解压我给你的 `ofd2word-upload.zip`。
2. 把解压出来的 **`ofd2word-upload` 文件夹里的全部内容**选中（注意：是文件夹**里面**的文件，包括隐藏的 `.github` 文件夹）。
   - ⚠️ 关键：`.github` 是隐藏文件夹，Mac 上按 `Command + Shift + .` 显示隐藏文件，务必把它一起传上去，否则自动打包不会触发。
3. 把选中的文件拖到网页的上传区域。
4. 点 **「Commit changes」** 提交。

---

## 第四步：等打包完成并下载 exe

1. 提交后，点仓库顶部的 **「Actions」** 标签页。
2. 左侧会看到一个名为「打包 OFD转Word 工具为 Windows exe」的任务，点进去。
3. 等它跑完（通常 1–3 分钟），状态变绿 ✅。
4. 拉到页面最下方 **「Artifacts」** 区域，点 **「OFD转Word工具」** 下载。
5. 下载得到的是 zip，解压后就是 **`OFD转Word工具.exe`**。

---

## 第五步：使用

把 `OFD转Word工具.exe` 拷到任意 Windows 电脑，**双击即可运行**，无需安装 Python。

---

## 如果没看到 Actions 任务

- 确认 `.github/workflows/build.yml` 这个文件路径没传错（必须是仓库根目录下的 `.github/workflows/` 里）。
- 或者进入 Actions 页面后，点「Run workflow」手动触发一次。

---

## 常见问题

| 问题 | 处理 |
|---|---|
| 上传后 Actions 没反应 | 检查 `.github` 隐藏文件夹是否传了；或手动点 Run workflow |
| 打包任务失败（红色 ❌） | 点进去看日志，把报错截图发给我 |
| 下载需要登录 | 用注册账号登录即可 |
| exe 被杀毒软件报毒 | PyInstaller 打包的程序常被误报，加白名单即可（这是正常现象） |

---

## 备选方案

如果不想用 GitHub，也可以：
- 找任意一台有 Windows 电脑的朋友，把 `ofd2word-upload` 文件夹发给他，让他双击 `打包exe.bat`（会自动装依赖并打包），把 `dist\OFD转Word工具.exe` 发回给你。
- 但 GitHub 方式完全免费自助，推荐优先用。
