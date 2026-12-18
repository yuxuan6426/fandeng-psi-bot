[English](README.en.md) · [在线产品页](https://yuxuan6426.github.io/fandeng-psi-bot/)

# 樊登书店门店月结助手

[![下载 Windows 安装包 v1.0.0](https://img.shields.io/badge/Windows-v1.0.0-2f6f54?style=for-the-badge)](https://github.com/yuxuan6426/fandeng-psi-bot/releases/latest/download/fandeng-psi-bot-setup-1.0.0.exe)

樊登书店月结分两步走。先从资料生成复核底稿，留出确认时间；人工核对后，再生成定稿和经确认的经验。这样可以先把需要判断的项目摊开，再完成最终交付。

## 以前与现在

- 以前，底稿整理、人工复核和定稿容易挤在同一轮处理里。
- 现在，先整理复核底稿，确认后再生成定稿，复核过程更清楚。

## 开始使用

下载安装包并启动。首次打开会载入樊登书店月结协作团队。配置自己的模型服务后，选择本月资料文件夹并先运行第一阶段。检查底稿与待确认事项后，再运行第二阶段生成定稿。原始文件保留在本机，结果写入同级的产出文件夹。

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/architecture-zh-dark.svg">
  <img alt="樊登书店两阶段月结工作流" src="assets/architecture-zh-light.svg" width="100%">
</picture>

## 相关项目

- [樊登书店 ASC 工作流](https://github.com/yuxuan6426/fandeng-bookstore-psi)
- [茉莉奶白 ASC 工作流](https://github.com/yuxuan6426/molly-store-psi)
- [巴黎贝甜 ASC 工作流](https://github.com/yuxuan6426/paris-baguette-psi)
- [茉莉奶白月结助手](https://github.com/yuxuan6426/molly-psi-bot) · [巴黎贝甜月结助手](https://github.com/yuxuan6426/paris-baguette-psi-bot)

Apache-2.0。仓库保留上游 LICENSE 与 NOTICE。

<details>
<summary>开发者说明</summary>

源码基于 OpenMausBot v0.1.209。需要 Node.js 24 与 pnpm 10。运行 pnpm install 后使用 pnpm dev 启动。

</details>
