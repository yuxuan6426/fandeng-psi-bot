---
name: repair
description: 检查和恢复本套件的宿主入口与本地依赖，诊断候选规则发布失败。
---

在套件根运行 node asc.mjs audit。用 node asc.mjs pulse 修复已登记的宿主入口、清理残留任务临时目录、按已选配置重装损坏的依赖并复验。检查 .local/last-pulse.json 和进程退出码。
要明确选择重建版本，执行 node asc.mjs rebuild --ref <commit>，再运行 audit。安装失败时检查该提交的 package-lock.json、上游可用性及错误。修订配置后重新验收。
遇到外部入口归属冲突时先核对原文件。规则失败候选留在 .local/inbox，核对来源与预期后修正重试。
