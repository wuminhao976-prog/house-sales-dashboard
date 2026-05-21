# 钉钉机器人自动推送

## 项目概述

将 AI 定时任务（如每日新闻摘要）的产出自动推送到钉钉群，实现从"手动查看"到"被动接收"的升级。

## 技术方案

- **推送方式**：钉钉自定义机器人 Webhook + 加签安全验证
- **语言**：Python 3
- **依赖**：requests、hmac、hashlib（标准库为主）

## 文件结构

```
dingtalk-push/
├── README.md
├── dingtalk_push.py      # 通用推送模块（加签+发送）
└── push_news.py          # 新闻推送脚本（格式化+调用推送）
```

## 核心逻辑

```python
# dingtalk_push.py 核心流程
1. 读取 Webhook URL 和 Secret
2. 生成时间戳 + HMAC-SHA256 签名
3. 构造 Markdown 格式消息体
4. POST 到钉钉 Webhook 接口
5. 返回发送状态
```

## 使用方式

```bash
# 单独测试推送
python dingtalk_push.py --title "测试" --text "## 推送测试"

# 配合定时任务
# Cowork 定时任务生成报告后调用 push_news.py 推送到群
```

## 安全设计

- 采用"加签"模式（非 IP 白名单），密钥存本地 .env 文件
- Webhook URL 和 Secret 不入代码仓库
