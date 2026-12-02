# THIRD-PARTY-NOTICES

本文件登记本项目（工程标书生成器 / 作者：黑超人）内**所有第三方 Skill 内容的来源、许可与修改情况**。
依据：SkillHub 服务协议 §2.3（开源合规：保留原始版权声明与许可证文件）与 MIT 许可条款。

校验方式（任一登记缺失即失败）：

```bash
python tools/check_third_party_notices.py
```

---

## 1. bid-document-generator（SkillHub 展示名：标书流程化）

| 项 | 值 |
|---|---|
| 来源 | SkillHub `user_047fa56e/xxxx0000-888` ／ https://skillhub.cn/skills/user_047fa56e/xxxx0000-888 |
| 获取方式 | 官方下载地址 2026-09-18 获取：`https://api.skillhub.cn/api/v1/download?slug=%40user_047fa56e%2Fxxxx0000-888` |
| 作者 | yuanye |
| 原始许可 | **MIT**（原包仅在 SKILL.md frontmatter 声明 `license: MIT`，未附许可全文） |
| 许可全文 | 本仓库补齐：[`third_party/flow-bid-document-generator/LICENSE`](third_party/flow-bid-document-generator/LICENSE)（版权行 `Copyright (c) 2026 yuanye`，年份取首次发布 2026-06-08） |
| 原始版权声明 | 见 [`third_party/flow-bid-document-generator/SKILL.md`](third_party/flow-bid-document-generator/SKILL.md) frontmatter（`author: yuanye`） |
| 本地留存位置 | `third_party/flow-bid-document-generator/` |
| 修改情况 | **未修改**，全部原样留存 |
| 使用方式 | 仅作**引用与对照**（校验我方章节完整性／检查项比对／参考实现阅读），不在产品管线中 import 或复制函数体 |

### 登记文件（每一个文件都必须在下方列出）

| # | 文件 | 原始大小 | SHA-256 |
|---|---|---|---|
| 1 | `third_party/flow-bid-document-generator/LICENSE` | 补齐（非原始文件） | 见下注 |
| 2 | `third_party/flow-bid-document-generator/SOURCE.md` | 本方编写（非原始文件） | 见下注 |
| 3 | `third_party/flow-bid-document-generator/SKILL.md` | 9,879 B | `4014F776EA87ACC0D46EF1605FE6BC817D63FAE60AE60CBBCF54820BEC3FE1CD` |
| 4 | `third_party/flow-bid-document-generator/templates/bid-template.md` | 10,380 B | `DC4B3DAF46AFF5739CB682A150094F859F6E589D22D3249E599403689E94A03F` |
| 5 | `third_party/flow-bid-document-generator/references/review-checklist.md` | 4,427 B | `C6FA83998CE2C8406131F955E1F4264F72B1F88E0EAE77122E501AE5A9B86854` |
| 6 | `third_party/flow-bid-document-generator/scripts/generate_docx.py` | 6,125 B | `FB6CEB26AB891E5895C762C12C6EF28E59262D9B5C02F0D652DAE2CF3D848B28` |
| 7 | `third_party/flow-bid-document-generator/scripts/upload_and_screenshot.py` | 4,828 B | `F22EEEE463DA20CE82E3FBB8DEA53B75D517D3BC8D55C904E7E85B25DEE64592` |

> 第 1、2 项为**本方补齐/编写**的文件（非原包文件），不适用原包哈希；
> 其余 5 项为原包原样文件，哈希可与 `SOURCE.md` 对照复核。

---

## 2. 明确**未纳入**的第三方包（功能参考，不搬内容）

以下包经核查**授权链不成立或未授权**，因此**不复制任何具体表达**（含模板文本、清单文本、提示词、脚本），仅作 clean-room 功能参考（不复制表达、只复刻功能方向，实现独立编写）。

| 组件 | 来源 | 未纳入原因 | 处置 |
|---|---|---|---|
| davtime `bid-studio`（标书全流程助手） | SkillHub `davtime/biaoshuzhizuoshengchengshenchachachong`，`_meta.json.ownerId=631743` | 包内 frontmatter 声明 `license: MIT`，但 `author` 写作「WorkBuddy 本地整合（基于招投标实务方法论）」、`based_on` 为「公开方法论与标书实务经验（本地整合）」，**未给出可追溯的内容权利来源**；且其 6 个 `references/` 文件与另一账号的包**字节级完全相同**（见下） | **降级为功能参考**：不搬任何文件、不复制其文本；如需同类能力，按 clean-room 方式独立实现 |
| `bid-tender-master`（标书大师） | SkillHub `user_14f6c691/bid-tender-master`，`_meta.json.ownerId=517177` | 与 davtime 的同名 `references/` 文件**哈希全等**（同一批内容在两个账号发布），授权链存在缺失，无法确认其对内容的处分权 | 同上 |
| 百炼®标书（知了标讯系） | SkillHub `org-32m5yxyy/biaoshu-bailian` | **无任何许可声明**（默认保留所有权利） | 仅可参考公开字段设计思路，**不得复制任何具体表达**（含模板与清单文本）；如需同类能力，clean-room 复刻功能 |
| 世舶科技系列 6 个 Skill（含「本地隐私版标书」） | SkillHub `org-mbvufw6y/*` | **无任何许可声明** | 同上 |
| 招投标超级大师 | SkillHub `org-ffjpn5v1/bidding-super-master` | **无许可声明**；且为 **Pay Skill（¥5/次）**，接入即成本倒挂且违反平台知识产权条款 | 不接入、不复制；仅作**产品设计**参考 |
| 标书技术方案撰写（弱电垂直） | SkillHub `user_7a5540f4/bid-tech-writer-skillhub` | **无许可声明**；且其内容依赖作者自有 IMA 知识库（ID 不可复用） | 不复制；仅参考「知识库强制检索 + 出处标注 + 拒答」的**做法** |

### 哈希证据（davtime vs bid-tender-master 的 `references/` 全等）

| 文件 | SHA-256（前 16 位） | 相同 |
|---|---|---|
| `工程类标书模板.md` | `F57C785EE96FEC62` | ✅ |
| `服务类标书模板.md` | `88850C422DF72B89` | ✅ |
| `标书修改常用指令清单.md` | `5EE7827A621E4865` | ✅ |
| `测试用例.md` | `E952E183C4504FB1` | ✅ |
| `货物采购类标书模板.md` | `78D8278431B06F58` | ✅ |
| `铁规则清单.md` | `55C7F59105EE9098` | ✅ |

> 复现命令（PowerShell）：
> `Get-ChildItem <包A>\references,<包B>\references | Get-FileHash -Algorithm SHA256`
> 结论：6/6 文件全等 → 两包 `references/` 系同一批内容，权利来源无法通过 SkillHub 上架信息自证。

---

## 3. 维护规则（强制）

1. 向 `third_party/` 新增任何文件后，**必须**同时在本文件登记（路径 + 来源 + 许可 + 修改情况），否则 `tools/check_third_party_notices.py` 会失败。
2. 修改 `third_party/` 内任何文件，必须在文件头注明修改人/摘要，并更新本文件「修改情况」列。
3. 新增的第三方组件若**未声明许可**，一律不得进入 `third_party/`（也不得复制其表达）；先在「第 2 节」登记为「功能参考」。
4. 本文件与 SKILL.md 的版本号同步递增；上架 SkillHub 前必须复核本文件与 `third_party/` 一致。

---

*最后更新：2026-09-18*
