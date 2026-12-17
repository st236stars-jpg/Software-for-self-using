# 知图 Mindmap

本仓库当前包含知图 MVP 0.1.0 桌面应用源码与 Windows 云端构建流水线。

## 重要状态说明

这个版本是 MVP 原型，不是完整需求已经全部实现的最终版本。已具备基础节点/文本/图片编辑、线条类型和锚点调整、画布平移缩放、项目文件保存/读取、本地文件与网页链接的基础能力。仍需继续完善多选/框选与组合、撤销/重做、吸附对齐、图片鼠标式裁剪、图层管理、资源目录与相对路径/失效检查、性能测试和 Windows 安装回归测试。

## Windows 云端构建

推送到 main 后，GitHub Actions 自动：
1. 从 source-archive-v3 的两个 base64 分片重组源码 tar.gz；
2. 在 windows-latest 环境配置 Node.js、Rust 和 NSIS；
3. 安装 npm 依赖并构建 Tauri 桌面应用；
4. 上传 NSIS 安装程序，Artifact 保留 30 天。

也可以从仓库的 Actions 页面手动运行 “Windows installer (MVP)”。

## 下载测试安装包

进入仓库 Actions，打开最新一次 “Windows installer (MVP)” 运行记录，在页面底部下载 `zhitu-windows-x64-mvp-installer`，解压后得到 `.exe`。

**注意：即使构建成功，该安装包也只是 MVP 测试版，不能称为你提出的完整功能正式版。**
