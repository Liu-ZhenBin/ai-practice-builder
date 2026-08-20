# ai-practice-builder

> 超星学习通「AI 实践」提示词批量生成工具

基于课程章节目录、PPT、知识图谱等材料，自动评估每章适合的 AI 实践类型（情景对话 / 作品上传），按超星学习通平台标准格式生成完整提示词。

## 适用场景

- 高校课程顾问为多门课程批量搭建 AI 实践
- 教师为课程章节快速生成标准化 AI 实践提示词
- 需要 15-20 章一次性生成、导出 Word 的批量场景

## 两种 AI 实践类型

| 类型 | 适用章节 | 模块数 |
|------|----------|--------|
| 情景对话 | 概念辨析、伦理讨论、流程演练、咨询沟通 | 4（任务信息/角色设定/对话形式/评分标准） |
| 作品上传 | 实验报告、设计方案、案例分析、文档写作 | 3（任务信息/作品要求/评分标准） |

## 工作流程

1. **收材料** — 课程名 + 章节目录（最少），知识图谱 xlsx / PPT / 教学大纲（可选加分）
2. **解析** — 自动提取 PPT 文本、xlsx 知识点，按讲次汇总
3. **类型评估** — 输出全章类型评估表（每章一行：章节名 / 推荐类型 / 理由）
4. **确认** — 用户确认或调整类型分配
5. **批量生成** — 按标准格式生成全部提示词，含字数校验
6. **导出** — Markdown + Word 双格式交付

## 关键约束（超星平台限制）

- 学生角色 / 智能体角色：≤30 字
- 任务要求：≤2000 字
- 智能体对话要求：≤5000 字
- 对话开场白：≤1000 字
- 评分维度：4-6 个，每个维度 3-4 档表现描述
- 分值合计 = 100 分

## 安装方式

### 方式一：zip 安装（推荐）

1. 下载本仓库的 `ai-practice-builder.zip`
2. 解压到 `~/.workbuddy/skills/` 目录
   - Windows: `C:\Users\<用户名>\.workbuddy\skills\`
   - macOS/Linux: `~/.workbuddy/skills/`
3. 重启 WorkBuddy 客户端
4. 在对话中说"为 XX 课程制作 AI 实践"即可触发

### 方式二：手动安装

```bash
# 克隆仓库
git clone https://github.com/<your-username>/ai-practice-builder.git

# 复制到 skills 目录
cp -r ai-practice-builder ~/.workbuddy/skills/
```

## 目录结构

```
ai-practice-builder/
├── SKILL.md                          # Skill 主文件（工作流总纲）
├── references/
│   ├── decision_tree.md              # 类型判断决策树 + 辅助信号词
│   └── templates.md                  # 两种类型的完整字段模板 + 真实案例
├── scripts/
│   ├── extract_materials.py          # 批量提取 PPT + xlsx 文本
│   └── md_to_docx.py                # Markdown 转 Word 文档
└── README.md                         # 本文件
```

## 依赖

- Python 3.10+（脚本运行用）
- python-pptx（提取 PPT 文本）
- openpyxl（读取 xlsx 知识点）
- python-docx（生成 Word 文档）

安装：
```bash
pip install python-pptx openpyxl python-docx
```

## 使用示例

```
用户：为《责任与可续管理》制作 AI 实践
      [上传 PPT / 章节目录 / 知识图谱 xlsx]

AI：
  1. 自动解析 15 讲材料
  2. 输出类型评估表（8 讲情景对话 + 7 讲作品上传）
  3. 用户确认后批量生成 15 讲完整提示词
  4. 导出 Word + Markdown 双格式
```

## 实际案例

已通过《责任与可续管理》15 讲课程验证，生成 15 个 AI 实践提示词（情景对话 8 讲 + 作品上传 7 讲），所有字段符合超星学习通字数限制，评分维度统一 5 个 × 4 档表现描述。

## License

MIT
