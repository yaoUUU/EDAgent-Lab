# EDAgent-Lab

这里用真实工程资料探索 EDAgent 的表模板制作能力。先由 Codex 执行任务，再将可复现的工具、验证过的流程和测试样本逐步迁移到 EDAgent。

已完成 EXP-001 单规范实验。参阅 [能力清单](docs/capability-inventory.md)、[命令行工具](tools/README.md) 和 [回归测试](benchmarks/README.md)。

## 目录

| 路径 | 用途 |
| --- | --- |
| `experiments/` | 每次实验的输入、输出、脚本和过程记录 |
| `tools/` | 可独立复用的确定性工具 |
| `.agents/skills/` | 经过验证的 Agent Skills |
| `experience/` | 成功经验、失败案例和待验证规则 |
| `schemas/` | 中间数据结构定义 |
| `benchmarks/` | 测试数据和评估程序 |
| `docs/` | 研究目标、实验协议和技术文档 |

## 开始实验

1. 阅读 [工作原则](AGENTS.md) 和 [研究目标](docs/research-goals.md)。
2. 按 [实验协议](docs/experiment-protocol.md) 建立独立目录，记录来源与验收依据。
3. 验证交付文件，将有证据的结论写入 [经验记录](experience/lessons-learned.md)，将仍需检验的假设写入 [待验证规则](experience/pending-rules.md)。
