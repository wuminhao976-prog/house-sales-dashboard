# Skills & MCP 学习记录

记录在使用 AI 工具过程中学习和配置的 Skill（技能）和 MCP（Model Context Protocol）服务。

## 已使用的 Skill

| Skill | 用途 | 学习收获 |
|-------|------|---------|
| schedule | 创建定时任务（如每日 AI 新闻摘要） | 掌握 cron 表达式配置、任务 prompt 编写 |
| consolidate-memory | 整理 AI 记忆文件 | 理解 AI 持久化记忆的管理方式 |

## 已配置的 MCP

| MCP | 用途 | 配置要点 |
|-----|------|---------|
| 飞书文档 MCP | 读取飞书文档/Wiki 内容 | API 鉴权、rawContent 接口限制（丢失表格） |
| Playwright | 浏览器自动化操作 BI 系统 | 用于自动导出 BI 报表数据 |

## 定时任务配置

### AI 新闻日报

```yaml
任务ID: ai-news-daily
触发: 每天 12:08
功能: 搜索当日 AI 领域新闻 → 筛选摘要 → 格式化输出
扩展: 对接钉钉 Webhook 自动推送到群（开发完成，待上线）
```

## 学习心得

### Skill 的价值
- Skill 本质是"预置 prompt + 工具组合"，把复杂流程封装成一键触发
- 自定义 Skill 可以把反复使用的分析框架固化下来（如诊断树）

### MCP 的价值
- MCP 让 AI 能直接操作外部系统（飞书、BI、钉钉），不需要人工中转数据
- 关键是理解每个 MCP 的能力边界（如飞书 rawContent 丢表格数据）

### 记忆系统
- AI 的文件记忆系统支持跨会话持久化
- 分类存储（user/feedback/project/reference）便于检索
- 定期整理（consolidate-memory）避免记忆膨胀和过时
