# 工程标书工作台 v12.0.0

<p align="center">
  <img src="icon.jpg" width="120" alt="icon">
</p>

<p align="center">
  <strong>不只是生成标书，生成完还要体检——封标前看清还差什么</strong><br>
  丢入招标文件(PDF/Word/扫描件) → 解析评分项与废标红线 → 按分值分配篇幅生成技术标<br>
  → <strong>交付前四项机检</strong>：空洞扫描 / 页数实测 / 附表表头逐字核对 / 事实台账<br>
  <a href="#功能特性">特性</a> ·
  <a href="#快速开始">开始使用</a> ·
  <a href="#架构">架构</a> ·
  <a href="CHANGELOG.md">更新日志</a>
</p>

---

## 功能特性

### 核心能力

| 模块 | 版本 | 说明 |
|------|------|------|
| **招标文件解析** | parser.py v3.7 | 自动提取评分项、废标红线条款、资质要求；**准确率有基线守护**（11 项/50 分人工核对，篡改即 FAIL） |
| **章节智能规划** | planner.py v2.1 | 基于评分项权重分配页数，高分项最高2x增强；**篇幅按分值加权**（10 分项 147.7 页 vs 3 分项 44.3 页） |
| **ScoringStrategy 引擎** | v1.0 | must_have / bonus / common_omissions 三维度策略；含**招标用词复用率**与**模拟评委盲评** |
| **EvaluatorCheck 自检** | v1.0 | 评标专家视角：覆盖率 / 废标风险 / 得分预测 |
| **5级深度控制** | L1-L5 | 10-35页/章，根据评分项权重自动匹配 |
| **格式引擎** | NormalFormatter v7.0 | 封面 / 目录 / 三线表 / 分节符 / 注意事项框 |
| **暗标适配** | DarkFormatter | 清除页眉页脚 / 过滤身份信息 / 统一格式；**四盲区补齐**：图片 EXIF、批注修订、文本框、文件名 |
| **合规风控** | checker.py v3.3 + repair | check→repair→check 自动修复循环(最多3轮) |

### 交付前机检（v11.1 新增，FAIL 就别封标）

| 检查 | 判据 |
|------|------|
| **空洞扫描** | 「待核实／待定／XX／TODO」必须为 0（实测某真实项目终稿检出 **342 处**） |
| **页数闭环** | 生成后 COM **实测** → 偏差 >15% 自动补偿一次 → 再实测（100 页目标：69 → 99 页） |
| **交付前六项** | 页数 / 清单双向（含终稿唯一性）/ 占位符 / 承诺句↔图件 / 参数一致 / 附表表头 |
| **事实台账** | 每个数字有来源；人员年限／设备型号／证书号／业绩**取不到来源不改写具体数字** |

### 支持工程类型

- 施工类（15章标准模板）
- 服务类（7章模板）
- 装饰装修专项
- 外立面排危专项
- 商务标 / 资格标

### 📄 想先看「做出来长什么样」？

`SKILL.md` 的 **「📄 输出样例（真实产物节选）」** 一节给出三份**真实产物**节选，可直接用来判断产出是否符合预期：

- 标书正文片段（章节层级 + 评分项响应承诺句 + 质量章节四项固定动作）
- 交付体检报告核心结论区（六项体检的真实字段值与合格线）
- 「达标 vs 未达标」对照表（判定阈值 + 字段格式）

> 样例维护在 `SKILL.md` **单一处**，此处只放指引，避免两处维护产生不一致。

---

## 快速开始

### 环境依赖

```bash
pip install -r requirements.txt
```

核心依赖：
- python-docx >= 0.8.11
- PyPDF2 >= 3.0.0
- python-pptx >= 0.6.21

### 使用方式

```python
from scripts.main import BidGenerator

generator = BidGenerator(
    project_info={
        "name": "XX市XX工程施工项目",
        "work_content": "建筑工程施工，包括土建、装修...",
        "duration": "180日历天",
        "budget": "500万元",
        "bid_type": "technical",   # technical / commercial / qualification
        "detail_level": 2          # 1=精简 / 2=标准 / 3=完整
    }
)
output = generator.generate("output/bid_document.docx")
```

### SeaWork Skill 安装

本工具同时发布为 [SeaWork Skill](https://skillhub.cn/)，在 SeaWork 中搜索 `工程标书工作台` 即可一键安装使用。

---

## 架构设计

```
bidgen_v6/
├── main.py                      # 入口
├── bid_generator.py             # 主控制器
├── SKILL.md                     # Skill 定义
├── scripts/
│   ├── parser.py                # 招标文件解析
│   ├── planner.py               # 章节规划(评分项驱动)
│   ├── checker.py               # 合规检查
│   ├── duplicate_checker.py     # 查重
│   └── bid_core/                # 核心框架
│       ├── base_generator.py    # 生成器基类(planner集成)
│       ├── formatter.py         # 格式引擎(Normal/Dark)
│       ├── chapter_interface.py # 章节接口(plan_info注入)
│       ├── deai.py              # 去AI化
│       ├── hooks.py             # 后处理管线
│       ├── randomizer.py        # 降重引擎
│       ├── repair.py            # 自动修复
│       └── user_context.py      # 用户上下文
│   └── bid_technical/           # 技术标模块
│       ├── generator.py         # 技术标生成器(60KB+)
│       ├── scoring_strategy.py  # 评分策略引擎
│       ├── evaluator_check.py   # 评标自检(54KB+)
│       ├── assembler.py         # 内容组装
│       ├── professional_database.py  # 行业数据库
│       └── chapters/construction/    # 施工类15章
├── references/                  # 参考资料库
├── data/                        # 数据文件
└── requirements.txt
```

### 执行流程

```
参数校验 → 解析招标文件 → 规划章节(Planner) → ScoringStrategy增强
→ 生成内容 → 附表联动 → 合规检查(Checker) → EvaluatorCheck自检
→ 修复循环(最多3轮) → 后处理(Hooks) → 格式美化 → 输出Word
```

---

## 版本历史

### v6.1 (2026-06-30)
- ✅ base_generator.py 全链路集成 planner（商务标/资格标支持）
- ✅ formatter.py 页边距统一为标书规范值（上2.5/下2.5/左2.8/右2.6cm）
- ✅ SKILL.md 升级至 v6.1，补充完整 AI 执行指南

### v6.0
- 🆕 ScoringStrategy 评分策略引擎（must_have/bonus/common_omissions 三维度）
- 🆕 EvaluatorCheck 评标自检（覆盖率/废标风险/得分预测）
- 🆕 5级 detail_level 深度控制（L1-L5, 10-35页/章）
- 🆕 附表数据扩充至25-30页（project_info 联动动态选表）
- 🔧 generator.generate() 完整接入 plan_chapters()

### v5.1
- TechnicalBidGenerator 首次集成 planner.plan_chapters()
- _enhance_plan_with_scoring_strategy() 实现 plan_info 注入
- _build_tables_from_project() 附表与 project_info 联动

---

## 许可证

MIT License — 自由使用，请注明出处

## 支持

- 💬 问题反馈：GitHub Issues
- 📦 Skill 安装：SeaWork 搜索「工程标书工作台」
- ☕ 如果觉得有用，欢迎 Star ⭐ 或 Sponsor 支持！

<p align="center">
  <a href="https://github.com/user_d4d940fc"><img src="https://img.shields.io/badge/GitHub-%40user__d4d940fc-black?logo=github"></a>
  <a>><img src="https://img.shields.io/github/stars/user_d4d940fc/bidgen_v6?style=flat&logo=github&color=yellow"></a>
</p>
