# ASC 2 套件

先读 [本套件用法](domain/guide.md)，需要具体经验时读 [OKF 索引](domain/okf/index.md)。在用户项目中记录问题和准备调用的能力。以本文件目录下的 asc.mjs 为入口，路径有空格时加引号。领域专用命令以用法文档为准。

通用任务使用项目内的相对输入、输出路径。选择新任务名和新输出路径。

    node <suite>/asc.mjs plan --project . --task demo --goal "任务目标" --input input.txt --output result.json
    node <suite>/asc.mjs run --project . --task demo
    node <suite>/asc.mjs status --project . --task demo
    node <suite>/asc.mjs resume --project . --task demo

中断后先核对项目 .asc/tasks/demo/task.json 中的目标、已完成步骤和版本。成功以 delivered、输出内容与 SHA-256 为准。把项目用途和交付记录留在项目。可复用的方法写入套件自己的 OKF，规则变更需经领域验收。

收录经验时在临时 JSON 中填写 id、title、problem、method、evidence、harness 和 model，描述可复用的现象、做法与验证结果。使用 node asc.mjs learn --file <json> 将独立主题和索引提交到本仓库。提交中断时使用原文件重试。以返回的 source 作为规则提案的依据，规则格式按领域文档约定。

维护时读 [自修复入口](repair/SKILL.md)。

分发前从目标项目核对宿主的原生 Skill 列表。同一发现范围内，目标名称只留一个入口。Codex 个人入口使用 ~/.agents/skills。其他宿主有多个发现目录时，将该范围的绝对路径写成 JSON 数组，传给 bind 的 --discovery-roots。安装后刷新原生列表，核对名称和路径。
