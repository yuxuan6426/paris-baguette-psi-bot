[English](README.en.md) · [在线产品页](https://yuxuan6426.github.io/paris-baguette-psi-bot/)

# 巴黎贝甜门店月结助手

[![下载 Windows 安装包 v1.0.0](https://img.shields.io/badge/Windows-v1.0.0-2f6f54?style=for-the-badge)](https://github.com/yuxuan6426/paris-baguette-psi-bot/releases/latest/download/paris-baguette-psi-bot-setup-1.0.0.exe)

巴黎贝甜门店的月结需要对齐营收、盘点和采购记录，周期跨越上月 26 日至本月 25 日。助手按这段周期读取资料文件夹，整理月结结果与待核对项目，让店员能沿着同一口径完成复核。

## 以前与现在

- 以前，跨月资料需要人工逐份归集，容易遗漏日期和采购差异。
- 现在，按门店周期集中整理资料，并把需要人工确认的事项放到结果中。

## 开始使用

下载安装包并启动。首次打开会载入巴黎贝甜月结协作团队。配置自己的模型服务后，选择本月资料文件夹。原始文件保留在本机，结果写入同级的产出文件夹。

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="assets/architecture-zh-dark.svg">
  <img alt="巴黎贝甜月结工作流" src="assets/architecture-zh-light.svg" width="100%">
</picture>

## 相关项目

- [巴黎贝甜 ASC 工作流](https://github.com/yuxuan6426/paris-baguette-psi)
- [茉莉奶白 ASC 工作流](https://github.com/yuxuan6426/molly-store-psi)
- [樊登书店 ASC 工作流](https://github.com/yuxuan6426/fandeng-bookstore-psi)
- [茉莉奶白月结助手](https://github.com/yuxuan6426/molly-psi-bot) · [樊登书店月结助手](https://github.com/yuxuan6426/fandeng-psi-bot)

Apache-2.0。仓库保留上游 LICENSE 与 NOTICE。

<details>
<summary>开发者说明</summary>

源码基于 OpenMausBot v0.1.209。需要 Node.js 24 与 pnpm 10。运行 pnpm install 后使用 pnpm dev 启动。

</details>
