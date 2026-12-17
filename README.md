# 知图 Mindmap

本仓库由 ChatGPT 协助整理。当前工程是 **知图 MVP 预览版**，不是已经完成全部原始需求的最终产品。

## 当前已纳入的功能

- 可编辑节点、文字和图片的基础画布；
- 节点外观、字体、颜色、尺寸和位置的基础编辑；
- 多类型连接线与连接锚点；
- 画布平移、缩放；
- 图片插入、旋转、缩放和数值式裁剪区域调整；
- 本地文件和网页链接；
- 项目文件保存/读取、PNG 导出；
- 基础撤销/重做、多选、框选、对齐/分布和图层前后排序（MVP 实现）。

## 仍未达到“完整功能版”的部分

- 更完善的多选拖动与变换体验；
- 鼠标拖拽裁剪框和图片裁剪预览；
- 更完整的图层管理、对象锁定和分组；
- 项目资源目录、相对路径、失效链接修复和附件打包；
- 完整快捷键、持久化历史、异常恢复；
- 大规模画布性能和 Windows 安装/升级/卸载回归测试。

因此 GitHub Actions 生成的 EXE 只用于 MVP 预览与构建验证，不应当当作完成全部需求的正式版本。

## Windows 云端构建

推送到 main 后，GitHub Actions 会：
1. 将 `source-archive-v4` 下的四个 Base64 分片拼回源码 tar.gz；
2. 在 `windows-latest` 环境设置 Node.js、Rust 和 NSIS；
3. 安装前端依赖并运行 Tauri NSIS 构建；
4. 将安装程序作为 GitHub Actions Artifact 保存 30 天。

也可以在仓库的 Actions 页面手动运行 “Windows installer (MVP preview)”。

## 下载预览安装包

进入仓库的 Actions，打开最新一次 “Windows installer (MVP preview)” 运行记录，在页面底部下载 `zhitu-windows-x64-mvp-preview`，解压后得到 `.exe`。

正式交付前还需要继续开发缺失功能并完成实际 Windows 测试。
