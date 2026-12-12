# 脚本输入 schema 参考

本文件仅作为 `word_redline.py apply` 的 JSON 输入格式参考，不是 skill 主流程要求先生成的“修订方案”或“计划文件”。

## 顶层结构

```json
{
  "source": "/path/to/contract.docx",
  "document_kind": "contract",
  "review_policy": "auto_minimal",
  "author": "张律师",
  "start_time": "2026-08-04T09:30:00+08:00",
  "time_step_seconds": 90,
  "operations": []
}
```

字段说明：
- `source`：原始 `.docx` 路径，必填
- `document_kind`：可选，合同入口固定为 `contract`；填写其他值时拒绝
- `review_policy`：`interactive` 或 `auto_minimal`，默认 `auto_minimal`。自动合同审查不得降级为 `interactive`
- `output`：可选；通常不要填写。只有用户明确要求另存修订稿时才填写新的 `.docx` 路径
- `in_place`：可选；默认即为 `true`。设为 `false` 时必须同时提供 `output`
- `author`：可选；不填则读取首次初始化配置中的 `default_author`，未初始化时拒绝执行
- `initials`：可选；通常不必手填
- `start_time`：可选；修订起始时间。支持带时区的 ISO 8601 时间；不带时区时按北京时间 `+08:00` 处理。不填则使用执行 `apply` 时的当前北京时间
- `time_step_seconds`：可选；每个修订标记之间的基础间隔秒数
- `time_step_minutes`：可选；兼容旧参数。未设置间隔时，脚本按合同段落数和修订数量自动估算
- `operations`：操作数组，必填

`auto_minimal` 强制原子化：

- 禁止 `allow_non_atomic: true`
- 禁止 `replace_paragraph`
- 同一句有多处变化时，必须拆成多条短语级 operation，并复用同一 `risk_id`
- 书签、跨 run 或定位困难不构成整句重写理由

`interactive` 仅用于用户明确要求重写具体句款的场景。计划包含 `replace_paragraph` 或 `allow_non_atomic: true` 时，必须同时填写：

```json
{
  "review_policy": "interactive",
  "user_authorized_non_atomic": true,
  "non_atomic_authorization_note": "用户明确要求重写第六条第一款"
}
```

缺少上述显式授权时，脚本拒绝执行。

`allow_non_atomic` 只适用于脚本计算后确有多个不连续差异的局部重写。若实际只有一个连续差异，即使填写用户授权和 `atomic_reason`，脚本仍会拒绝。`interactive` 不放宽段落索引、唯一锚点、`occurrence` 或 `paragraph_hint` 的定位要求。

## 最小化审查记录与安全闸门

`auto_minimal` 下，`apply` 会记录：

- 正文风险组数量，同一风险的多条原子 operation 只计一个 `risk_id`
- 锚点解析后的实际受影响段落数，禁止静默迁移段落
- 按段落模拟全部 operation 后的最终净差异规模
- 整段重写和非原子局部重写数量，供复核修改是否仍然克制
- 批注数量及总字数
- 正文是否引入原文和已确认事实中不存在的金额、期限、发票类型、报价或保证金等商业条件
- 新金额是否属于可由原文“总金额 × 付款比例”唯一验证的算术纠错
- 批注是否针对低价值占位符、行政信息或常规不可抗力通知期限，以及是否超过 40 字

上述数量只用于复核，不设机械停止阈值。修改范围由模型结合合同类型、风险敞口、交易结构和删除测试判断。脚本仍会拒绝无法稳定定位、可能破坏复杂 OOXML 结构或正文引入未经原文、用户确认的商业参数等确定性风险；拒绝某一操作时不得据此放弃其他可安全内容。

## operation 风险元数据

`auto_minimal` 的每条 operation 必须包含：

```json
{
  "risk_id": "R1",
  "risk_category": "payment",
  "necessity": "原文要求签约即全额付款，付款与任何履约节点脱钩"
}
```

- `risk_id`：同一法律风险的多个原子 operation 使用同一个编号
- `risk_category`：允许 `service_scope`、`payment`、`delivery_acceptance`、`liability`、`termination`、`dispute`、`confidentiality_data`、`intellectual_property`、`compliance`、`irrelevant_clause`、`commercial_confirmation`、`other_core`
- `necessity`：正文修改简要说明已有正文、附件或法律保护仍不足的具体原因、修改增加的实质保护，以及为何值得客户付出修改成本；同一风险的多条原子 operation 可复用同一判断。不要求逐项列举全部成本，不以“防止争议”“更明确”“更公平”“更对等”“更完善”替代具体理由。有利条款的风险批注说明保留条款的利益、法律风险及适用条件。涉及新增委托方义务或限缩其权利时，还须说明用户要求或实现其核心权利不可缺少的理由

所有 `old_text`、`target_text`、`anchor_text` 必须来自修订前原文。`auto_minimal` 模式不允许让后续 operation 依赖前一步新插入的文字作为锚点。

脚本逐条检查 operation，并按段落模拟最终净文本。改动比例、相似度和修改数量只用于复核记录，不作为拒绝条件；短段落的必要修改或多个原子操作累计改动较大，均不能仅因此被拒绝。必要性由实质审查判断，执行层仍检查连续差异、稳定定位、事实参数和 OOXML 安全。`minimality_budget.paragraph_changes` 记录各段改动情况。不要把未变化文字包装进删除和插入来制造粗颗粒红线，也不要为避开改动比例而切换 `interactive`。

同一目标文字在段落内出现多次时，必须显式填写 `occurrence`，并提供包含目标位置的 `paragraph_hint`。两者既可写在 operation 顶层，也可写入 `locator`；同一计划应保持一种写法。脚本会核对所选 occurrence 是否实际落在 hint 范围内；`paragraph_hint` 还应避开同批次前序 operation 会删除或改写的文字。

如用户已确认新增商业参数，可在顶层填写 `confirmed_business_terms` 字符串数组；不得自行填写未经用户或原文确认的值。

总价乘付款比例等可唯一验证的明显计算错误由脚本自动识别，无需写入 `confirmed_business_terms`。例如原文同时存在“总价 88750 元”和“70%”，将错误的 `65125元` 改为 `62125元`属于算术纠错。

## 输出与临时文件

默认不生成额外修订稿：

- 脚本先把 `source` 复制到同目录隐藏临时文件
- 所有 operation、增量校验和结构校验都在临时文件中完成
- 全部通过后，使用原子替换更新 `source`
- 任一步失败时删除临时文件，`source` 保持不变
- 计划 JSON 优先通过 stdin 输入；确需临时计划文件时，放系统临时目录并在执行后删除

只有用户明确要求保留原文件并另存修订稿时，才填写 `output`。此时 `output` 必须是尚不存在的新 `.docx` 路径，且父目录必须已经存在。

正式应用前使用同一计划运行：

```bash
python3 scripts/word_redline.py preflight < '/tmp/contract-redline-ops.json'
```

预检会完整模拟定位、写入和校验，但不修改源文件，也不保留模拟输出。

预检返回 `text_preview`，每项包括：

- `paragraph_index`
- `operation_indices`
- `original_text`
- `final_text`

正式 apply 前必须复读全部 `final_text`。调整计划后必须重新预检，不能复用旧预览。

## 修订时间

默认不手动填写时间参数，由脚本生成北京时间 `+08:00` 的自然间隔：

- 默认起始时间为执行 `apply` 时的当前北京时间
- 各处修订和批注按实际写入顺序使用依次递增、带自然浮动的时间戳
- 按整秒检查本次新增记录：不得同秒重复，相邻标记至少间隔30秒；微秒不同不算通过
- `replace_text` 对应的删除和插入属于两个修订标记，分别取得相邻时间戳
- 短合同整体约 22 分 30 秒；中等合同约 33 分 45 秒；长合同约 45 分钟；极长或修订很多的合同约 56 分 15 秒
- 不要把简单合同机械拉长到 45 分钟以上

只有用户明确指定起始时间或要求更密集、更稀疏时，才填写 `start_time`、`time_step_seconds` 或兼容参数 `time_step_minutes`。

禁止在写入后把自然间隔压缩到几秒、统一改成当前时间，或为消除未来标记而重排。自动生成的标记时间不代表实际逐条编辑耗时；未来标记单独报告，不得混同为时间格式错误或以压缩间隔消除。

最终交付前以修订前副本为基线执行：

```bash
python3 scripts/word_redline.py verify --source '/path/to/contract.docx' --baseline '/tmp/review-source.docx' --require-natural-interval
```

要求 `timestamp_scope` 为 `new_records`，`timestamp_spacing_ok`、`timestamp_scope_timezone_ok`、`existing_timestamp_metadata_unchanged` 均为 true。`ok` 或 ZIP/XML 通过不能替代时间间隔校验。`apply` 还会在提交前核对实际写入时间与生成器时间逐一一致，失败不更新源文件。

`verify --author '修订人' --require-natural-interval` 可用于已确认该作者全部记录均属于待核验批次的情形；同一作者还有历史记录时，优先使用 `--baseline`，不得改动历史时间以凑齐间隔。

## 支持的操作

### 1. replace_text
默认优先动作，适用于改几个字、一个短语、半句话、句末补充等精细修订。

`replace_text` 必须保持原子化：一条操作只表达一个连续差异。若同一句中有两处相隔较远的变化，应拆成多条操作；纯新增用 `insert_before` / `insert_after`，纯删除用 `delete_text`。

```json
{
  "type": "replace_text",
  "locator": {
    "paragraph_index": 12
  },
  "old_text": "15日内确认",
  "new_text": "30日内确认",
  "occurrence": 1
}
```

脚本会默认拦截包含多个不连续变化的 `replace_text`。`allow_non_atomic` 仅供 `interactive` 且用户明确要求局部重写的特殊任务使用，`auto_minimal` 一律拒绝：

```json
{
  "type": "replace_text",
  "locator": {"paragraph_index": 12},
  "old_text": "原连续片段",
  "new_text": "重写后的连续片段",
  "allow_non_atomic": true,
  "atomic_reason": "拆分后会破坏本句责任结构，需要作为一个连续局部重写处理"
}
```

不要把该例外用于一般错字、数字、期限或新增限定语。

### 2. add_comment
当某点需要依据、提醒或待用户确认，但不适合直接改正文时，使用批注。

`auto_minimal` 下，批注适用于有利于委托方但存在实质法律风险、应保留正文的条款，也适用于会实质改变核心权利义务的未知事实或待选方案。正文无需修改时，可以只提交 `add_comment`，不必配套正文修订。

批注原则上不超过 40 字，说明风险的适用条件及后果，不写泛泛的“建议合法合规”或把决定外包为“请自行咨询律师”。已核实的风险应明确提示，未知事实应作条件限定；不因需要批注而将对方权利或委托方义务补入正文。不得批注不可抗力通知日、合同份数、签署日期、税号、账户空项或其他常规填表事项。

```json
{
  "type": "add_comment",
  "locator": {
    "paragraph_index": 18
  },
  "target_text": "收到第三方款项后付款",
  "comment_text": "如适用中小企业付款保护，本条可能无效，并有逾期利息风险。",
  "occurrence": 1,
  "risk_id": "R1",
  "risk_category": "payment",
  "necessity": "保留有利于委托方采购人的回款条件，同时提示特定企业规模条件下的条款效力和付款责任风险"
}
```

### 3. replace_paragraph
仅在用户明确要求重写且使用 `interactive` 时使用。`auto_minimal` 禁止。

除 operation 外，计划顶层还必须填写 `user_authorized_non_atomic: true` 和 `non_atomic_authorization_note`。

```json
{
  "type": "replace_paragraph",
  "locator": {
    "paragraph_index": 26
  },
  "new_text": "甲方有权在乙方严重违约且经催告后五个工作日内未改正时解除合同。"
}
```

## 原子化示例

不推荐：

```json
{
  "type": "replace_text",
  "locator": {"paragraph_index": 14},
  "old_text": "的原则协商一致签定",
  "new_text": "、诚实信用的原则协商一致签订"
}
```

推荐拆分：

```json
[
  {
    "type": "insert_after",
    "locator": {"paragraph_index": 14},
    "anchor_text": "平等互惠",
    "text": "、诚实信用",
    "paragraph_hint": "双方本着平等互惠"
  },
  {
    "type": "replace_text",
    "locator": {"paragraph_index": 14},
    "old_text": "签定",
    "new_text": "签订",
    "paragraph_hint": "协商一致签定本合同"
  }
]
```

## 计划生成建议

生成计划前，先通过：

```bash
python3 scripts/word_redline.py inspect --source '/path/to/contract.docx' --start 1 --limit 80
```

拿到段落索引后，再写计划。不要凭主观猜段落号。

## 多 operation 执行规则

`apply --plan plan.json` 可以一次执行多个 operation。脚本会按 `operations` 数组中的原始顺序逐条写入修订，并基于上一条操作后的文档继续处理下一条操作。

默认事务式原地修改，省略 `output`：
```json
{
  "source": "/path/to/contract.docx",
  "operations": [
    {"type": "replace_text", "...": "..."},
    {"type": "insert_after", "...": "..."}
  ]
}
```

用户明确要求另存时，`output` 必须是尚不存在的新路径，且父目录必须已经存在：
```json
{
  "source": "/path/to/contract.docx",
  "output": "/path/to/contract-修订稿.docx",
  "operations": [
    {"type": "replace_text", "...": "..."},
    {"type": "add_comment", "...": "..."}
  ]
}
```

如果显式设置 `"in_place": true`，则 `output` 应省略或与 `source` 相同；如果设置 `"in_place": false`，则必须提供 `output`。
