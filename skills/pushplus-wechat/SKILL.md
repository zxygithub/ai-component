---
name: pushplus-wechat
description: 通过 pushplus 公众号平台将消息推送到微信。当用户说"pushplus""微信通知我""pushplus 推送""微信推送""发微信"等意图，或需要把文本/链接/代码片段发送到微信时触发。
agent_created: true
---

# Pushplus 微信推送

## Overview

调用 pushplus（推送加）HTTP API，把文本内容实时发送到绑定的微信个人号或微信群。Skill 会自动读取 `PUSHPLUS_TOKEN` 环境变量，构造 JSON 请求并发送，返回发送结果。

## Quick Start

1. 在 pushplus 官网获取 Token：http://www.pushplus.plus
2. 设置环境变量：`export PUSHPLUS_TOKEN="你的Token"`
3. 对助手说：“微信通知我：任务已完成”

## Workflow

1. 从用户输入中提取**标题**和**正文**
   - 标题默认“WorkBuddy 通知”，用户可指定
   - 正文为要发送的内容
2. 读取 `PUSHPLUS_TOKEN` 环境变量作为发送 Token
3. 调用 `scripts/push.py` 发送请求
4. 向用户返回成功/失败状态

## Usage Examples

| 用户说法 | 行为 |
|---|---|
| 微信通知我：任务完成 | 标题默认，正文“任务完成” |
| pushplus 推送，标题构建成功，正文部署完成 | 标题“构建成功”，正文“部署完成” |
| 把这段日志发微信：xxx | 正文为日志内容 |
| 发微信给“我”，内容是晚上好 | 发送内容“晚上好” |

## Parameters

- `title`（可选）：消息标题，默认“WorkBuddy 通知”
- `content`（必需）：消息正文，支持纯文本、HTML、Markdown
- `token`（可选）：pushplus Token；未提供时读取 `PUSHPLUS_TOKEN` 环境变量
- `topic`（可选）：一对多推送场景下的 topic，默认空
- `template`（可选）：消息模板，可选 `html`、`txt`、`markdown`、`json`，默认 `html`

## Error Handling

- Token 缺失：提示用户设置 `PUSHPLUS_TOKEN` 环境变量
- 网络失败或 API 返回非 0 code：打印响应内容并告知用户

## Resources

- `scripts/push.py`: 发送 pushplus 消息的 Python 脚本，可直接调用
