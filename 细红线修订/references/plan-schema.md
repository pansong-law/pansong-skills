# 细红线计划 schema

本文件定义 `word_redline.py preflight/apply` 的 JSON 输入。默认按原子化、事务式模式执行。

## 顶层结构

```json
{
  "source": "/path/to/file.docx",
  "document_kind": "non_contract",
  "review_policy": "auto_minimal",
  "author": "示例修订人",
  "operations": []
}
```

- `source`：必填，原始 `.docx` 路径
- `document_kind`：必填。普通单方文件填 `non_contract`；合同附件、模板或条款清单填 `contract_attachment`
- `user_confirmed_document_kind`：使用 `contract_attachment` 时必须为 `true`，确认本任务不是按甲乙方立场开放式审查合同正文；该布尔值不能覆盖文件名和正文特征校验
- `review_policy`：默认 `auto_minimal`；一般不要填写
- `output`：可选；只有用户明确要求另存副本时填写
- `in_place`：可选；默认 `true`。设为 `false` 时必须提供 `output`
- `author`：可选；省略时使用 `profile_config.py init` 已初始化的默认修订人
- `initials`：可选，通常由作者自动生成
- `creator`：可选；不填则保留原始文档作者
- `confirmed_business_terms`：用户明确提供的新金额、期限等事实参数
- `operations`：必填，非空数组

不要填写 `start_time`、`time_step_seconds` 或 `time_step_minutes`。脚本使用实际执行时间，不模拟审阅时长。

文件名含“合同”“协议”或“契约”时，不能使用 `non_contract`。使用 `contract_attachment` 时，文件名应有“附件、附表、清单、模板、技术要求、采购需求”等可核验标志；文件名或正文明显属于合同正文时，即使自行填写确认字段也会被拒绝。开放式合同正文必须改用 `合同修订`。

## 默认原子化

`auto_minimal` 下：

- 禁止 `replace_paragraph`
- 禁止 `allow_non_atomic: true`
- 一个 operation 只表达一个连续差异
- 纯新增使用 `insert_before` / `insert_after`
- 纯删除使用 `delete_text`
- 同一句多处变化拆成多条 operation
- 书签、跨 run 或定位困难不构成整句重写理由
- 全部锚点必须来自修订前原文
- 脚本按段落模拟最终净文本，改动比例和相似度仅供复核，不作为拒绝条件；必要的实质修改按实际连续差异执行

只有用户明确要求重写具体句段时，才可使用：

```json
{
  "review_policy": "interactive",
  "user_authorized_non_atomic": true,
  "non_atomic_authorization_note": "用户明确要求重写第三段",
  "operations": []
}
```

缺少用户明确授权时，脚本拒绝整段或非原子重写。

`allow_non_atomic` 只适用于脚本计算后确有多个不连续差异的局部重写。若实际只有一个连续差异，脚本拒绝把原子修改伪装成重写任务。`interactive` 也不放宽段落索引、唯一锚点和稳定定位要求。

## operation

### replace_text

```json
{
  "type": "replace_text",
  "locator": {
    "paragraph_index": 12,
    "paragraph_hint": "应当在收到材料后",
    "occurrence": 1
  },
  "old_text": "五个工作日",
  "new_text": "三个工作日"
}
```

### delete_text

```json
{
  "type": "delete_text",
  "locator": {"paragraph_index": 12},
  "target_text": "原则上"
}
```

### insert_before / insert_after

```json
{
  "type": "insert_after",
  "locator": {"paragraph_index": 12},
  "anchor_text": "提交书面申请",
  "text": "及完整材料"
}
```

### add_comment

```json
{
  "type": "add_comment",
  "locator": {"paragraph_index": 12},
  "target_text": "相关材料",
  "comment_text": "请明确材料清单。"
}
```

批注一句话说清，原则上不超过 40 字。普通占位符、签署栏、账户信息和可由文件直接判断的问题不批注。

## 定位规则

- 先使用 `paragraph_index`
- 同一目标在段落中出现多次时，必须显式填写 `occurrence`
- 多次命中时同时提供覆盖目标位置的稳定 `paragraph_hint`
- 同一段多条 operation 的 hint 不得被前序修改改变
- 自动模式不允许脚本把 operation 静默迁移到其他段落

## 事实参数

不得猜测金额、日期、期限、主体名称或规范效力。用户已明确提供的新参数，放入 `confirmed_business_terms`；原文已有或可唯一验证的算术纠错无需重复确认。

## 事务执行

先运行：

```bash
python3 scripts/word_redline.py preflight < '/tmp/redline-plan.json'
```

预检成功后再运行：

```bash
python3 scripts/word_redline.py apply < '/tmp/redline-plan.json'
```

脚本只在临时文件中执行全部 operation 和校验。全部通过后才原子更新目标；失败时源文件保持不变，不留下半成品。

另存副本时，`output` 的父目录必须已经存在；脚本不为失败任务创建目录。
