---
name: ppt-gen
description: 从 word/markdown 一键生成大厂风 PPT。读取 .md 或 .docx 输入，按选定方法论骨架（shuzhi 四述 / fupan BLM 复盘 / guihua DSTE 规划 / dabian 晋升答辩 / xiangmu IPD 项目汇报）重组内容，调用 python-pptx 输出 .pptx。Trigger when user says "生成 PPT"、"做一份述职"、"把这段写成 PPT"、"ppt-gen"，或提供 docx/markdown 内容并要求转 PPT。
---

# ppt-gen

把一段 word / markdown 转成大厂风 PPT。本仓库内置 5 套方法论骨架，全部脱敏自华为/阿里/字节等大厂的真实汇报结构。

## 工作流（Claude 必读）

收到「生成 PPT」类请求时按以下顺序执行：

### 1. 收输入
- 用户给 .md 文件路径 → 直接用
- 用户给 .docx 文件路径 → 直接用
- 用户贴一段文字 → 落到 `examples/_tmp_input.md`

### 2. 选方法论
按内容自动推荐 + 让用户确认。映射关系：

| 关键词 | 推荐方法论 | 文件 |
|--------|------------|------|
| 述职 / 晋升 / 半年总结 | `shuzhi` 四述 | `methodologies/shuzhi.md` |
| 复盘 / 回顾 / 项目总结 | `fupan` BLM | `methodologies/fupan.md` |
| 规划 / 战略 / 年度计划 | `guihua` DSTE | `methodologies/guihua.md` |
| 答辩 / 评审 / 晋升 PPT | `dabian` 金字塔+STAR | `methodologies/dabian.md` |
| 立项 / 阶段汇报 / 评审 | `xiangmu` IPD | `methodologies/xiangmu.md` |

### 3. 重组内容
**这一步是 skill 的核心价值**。读对应的 `methodologies/{name}.md`，按里面的「章节骨架」+「重组要点」把原始内容重写成结构化 markdown：

```markdown
# {封面标题}
> 副标题 / 汇报人 / 日期

## 第一张幻灯片标题
- 要点 1
- 要点 2

## 第二张幻灯片标题
内容段落
```

**纪律**：
- 每张 slide ≤ 5 个要点
- 必须有量化数据（没有就提示用户补）
- 顺序严格按方法论骨架，不乱调
- 写完先给用户看 markdown，确认后再生成 pptx

### 4. 生成 pptx

```bash
python .claude/skills/ppt-gen/scripts/gen.py \
  --input <重组后的.md> \
  --output <output.pptx> \
  --template .claude/skills/ppt-gen/templates/pptx/default.pptx
```

`--template` 可选；若用户在 `templates/pptx/` 放了母版（如 `huawei-style.pptx`），优先使用。

## 依赖

```bash
pip install -r .claude/skills/ppt-gen/scripts/requirements.txt
```

## 输入约定（结构化 markdown）

- `# 标题` —— 封面（取首个）
- `> 副标题` —— 紧跟封面的引用块作副标题
- `## 标题` —— 每张内容幻灯片
- `- 项` —— 一级要点
- `  - 项` —— 二级要点（缩进 2 空格）
- 普通段落 —— 正文

## 文件索引

- `methodologies/` —— 5 套骨架（参考 + prompt）
- `templates/content/` —— 5 份可填空 markdown 骨架（用户起手用）
- `templates/pptx/` —— 视觉母版 `.pptx`（用户自备）
- `examples/` —— 输入示例
- `scripts/gen.py` —— 生成器
