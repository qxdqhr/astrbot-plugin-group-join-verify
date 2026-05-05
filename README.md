# astrbot-plugin-group-join-verify

AstrBot 插件：在 **OneBot V11（aiocqhttp / NapCat / Lagrange 等）** 下，根据 Excel 中「QQ + 核销码」同一行与加群申请中的 `user_id`、附言进行匹配，自动同意或拒绝入群申请。

## 功能概要

- 读取 `codes.xlsx`（路径见 `config.yaml`）中的 QQ 列与核销码列。
- 监听加群申请事件（`request` / `group` / `sub_type=add`）。
- 附言支持整段、分行、分词，以及「答案：」「核销码：」等标签后的内容提取。

## 部署

将本目录作为 AstrBot 插件目录下的子目录使用，安装依赖：

```bash
pip install -r requirements.txt
```

在 `config.yaml` 中配置 Excel 路径、表头、群白名单等。`codes.xlsx` 含敏感信息时请勿提交到 Git（已列入 `.gitignore`）。

## 版本

与 `metadata.yaml` 中 `version` 字段一致。
