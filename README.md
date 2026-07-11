# questionnaire — 用户研究问卷设计 Skill

一个 Claude Code Skill：根据研究 Brief（.docx/.pdf）或口头描述，生成研究级的定量问卷和定性访谈提纲，直接输出排版好的 Word 文档。

## 它能做什么

- **理解研究需求**：从 Brief 文件或对话中提取研究目标、目标用户、利益相关方、功能列表等 8 类关键信息，缺什么问什么
- **专业技法决策**：内置决策树，根据研究特征自动选用
  - 盲测-揭示对比法：产品含争议/敏感元素时，先盲测打分、揭示后用相同量表重测，量化态度变化
  - 角色分流：买家和用户不是同一人时（老人产品、儿童产品、企业采购），甄别定角色、逐题标注问谁
  - 接受度阶梯：设计 5-6 级渐进方案，找到用户的接受边界
  - A/B 概念测试、Likert 量表、矩阵题、排序题等
- **生成 Word 问卷**：自带 `python-docx` 函数库，输出带题型标注、跳转路由、终止条件、角色标记的排版文档
- **定性访谈提纲**：按「暖场、核心探索、深挖验证、收尾」四阶段生成，每个问题带追问 probe 和观察提示
- **质量自检**：生成后自动过 11 项检查清单（甄别逻辑、编号连续性、量表一致性、MECE、时长预估等）

## 安装

```bash
git clone https://github.com/winnieAI123/questionnaire-skill.git
cp -r questionnaire-skill ~/.claude/skills/questionnaire
```

依赖：`python-docx`（`python3 -m pip install python-docx`）

## 使用

在 Claude Code 里直接说：

> 帮我设计一份问卷：产品是 XX，目标用户是 XX，想回答的核心问题是 XX

或者给一份研究 Brief 文件：

> 按这份 Brief 设计定量问卷和访谈提纲：/path/to/brief.docx

触发词：设计问卷、写问卷、调研问卷、定量问卷、访谈提纲、survey design、interview guide

## 目录结构

```
questionnaire/
├── SKILL.md                        # 主工作流：需求理解 → 技法决策 → 生成 → 输出
├── references/
│   ├── methodology.md              # 盲测-揭示、接受度阶梯、A/B 测试方法论
│   ├── screening-patterns.md       # 甄别题设计模式
│   ├── question-types.md           # 题型选择指南
│   └── qualitative-guide.md        # 定性访谈提纲设计
└── scripts/
    └── questionnaire_docx.py       # Word 生成函数库
```
