# pansong Skills

面向律师实务的 AI Agent Skills 仓库，用于沉淀可复用、可验证、可持续迭代的法律工作流。

仓库目前处于私有整理阶段，暂收录 1 个 Skill。后续新增技能时，继续按“一项技能一个独立目录”的方式维护。

> 免责声明：本仓库提供的是法律工作流与辅助工具，不构成正式法律意见，也不能替代律师结合具体事实、现行法律和执业规范进行专业判断。任何对外文件均应由律师复核后使用。

## 当前 Skills

| Skill | 用途 | 状态 |
| --- | --- | --- |
| [`contract-redline`](合同修订/) | 直接在 `.docx` 合同中完成审查、Word 原生修订、批注和结构校验 | 可用，已配套自动化测试 |

## `contract-redline`

该 Skill 面向合同红线审查场景，重点包括：

- 代表用户指定的合同一方进行审查；
- 以必要、原子、闭环为原则筛选和生成修订；
- 保留原合同版式及既有修订，写入 Word/WPS 可识别的原生 tracked changes；
- 先预检、再正式写入，并校验 OOXML 结构、修订、批注和最终可见文本；
- 默认事务化原地更新，失败时不污染源文件。

详细规则见 [`合同修订/SKILL.md`](合同修订/SKILL.md)。

## 仓库结构

```text
.
├── README.md
├── requirements-dev.txt
└── 合同修订/
    ├── SKILL.md
    ├── agents/
    ├── references/
    ├── scripts/
    └── tests/
```

单个 Skill 通常包含：

- `SKILL.md`：触发条件、执行流程和交付标准；
- `agents/`：Agent 界面元数据；
- `references/`：方法、规则、计划格式和异常处理说明；
- `scripts/`：确定性执行与校验脚本；
- `tests/`：自动化测试。

## 安装

以 Codex 为例，将完整 Skill 目录复制到个人 Skills 目录：

```bash
cp -R "合同修订" ~/.codex/skills/
```

安装时应保留 Skill 目录内的全部文件和相对路径。其他支持 Agent Skills 的工具，可复制到其约定的 Skills 目录。

首次使用 `contract-redline` 时，按 `SKILL.md` 的提示初始化默认修订人和个性化偏好。个人配置默认保存在用户配置目录，不应提交到本仓库。

## 开发与测试

```bash
python3 -m pip install -r requirements-dev.txt
python3 -m unittest discover -s "合同修订/tests" -v
```

当前测试覆盖用户配置、修订计划约束、DOCX 原生修订、批注、事务化写入、时间戳和结构校验等关键行为。

## 安全与隐私

- 不要提交客户合同、案件材料、个人信息、密钥、Cookie 或账号凭据；
- 示例文件应去标识化，并确认不存在保密信息或受限内容；
- 对外发布前应再次检查许可证、第三方依赖、示例材料和法律免责声明。

## 许可证

本仓库目前为私有仓库，尚未授予开源许可证，保留全部权利。准备公开分享时再统一确定授权方式。
