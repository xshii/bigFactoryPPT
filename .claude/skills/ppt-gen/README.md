# ppt-gen — 大厂风 PPT 生成 skill

把一段 word/markdown 转成大厂风 PPT。内置 5 套方法论骨架，覆盖述职、复盘、规划、答辩、项目汇报。

## 快速开始

```bash
# 1. 装依赖
pip install -r .claude/skills/ppt-gen/scripts/requirements.txt

# 2. 看示例输入
cat .claude/skills/ppt-gen/examples/shuzhi/input.md

# 3. 生成 PPT
python .claude/skills/ppt-gen/scripts/gen.py \
  --input  .claude/skills/ppt-gen/examples/shuzhi/input.md \
  --output /tmp/zhang-san-shuzhi.pptx
```

## 在 Claude Code 里用

直接说人话即可，skill 会自动触发：
- 「帮我生成一份述职 PPT，原始内容在 `~/Documents/我的总结.docx`」
- 「把这段 markdown 做成项目复盘 PPT」
- 「按 IPD 流程做一份立项答辩 PPT」

Claude 会：
1. 读你的原始内容
2. 推荐方法论（也可以你指定）
3. 按对应骨架重组成结构化 markdown
4. 给你看一眼确认
5. 调脚本生成 .pptx

## 5 套方法论

| name | 适用 | 骨架来源 |
|------|------|----------|
| `shuzhi` | 年度述职、晋升答辩 | 华为四述（述战略/经营/团队/自己） |
| `fupan` | 项目复盘、季度回顾 | 华为 BLM 双差分析 |
| `guihua` | 战略 / 技术规划 | 华为 DSTE + 五看三定 |
| `dabian` | 晋升答辩 | 金字塔 + STAR-I |
| `xiangmu` | 立项 / 阶段评审 | 华为 IPD（CDCP/PDCP/ADCP/TR） |

详见 `methodologies/{name}.md`。

## 起手用法（不通过 Claude）

每套方法论都有可填空骨架：

```bash
cp .claude/skills/ppt-gen/templates/content/shuzhi.md ~/my-shuzhi.md
# 编辑 ~/my-shuzhi.md，把 {} 占位符填上
python .claude/skills/ppt-gen/scripts/gen.py \
  --input ~/my-shuzhi.md --output ~/my-shuzhi.pptx
```

## 加视觉母版

`python-pptx` 默认主题很丑。把你喜欢的 .pptx 母版（保留母版页 + 标题/内容版式）放到：

```
.claude/skills/ppt-gen/templates/pptx/default.pptx
```

或在命令行指定：

```bash
python gen.py --input in.md --output out.pptx \
  --template path/to/your-master.pptx
```

## 输入约定

```markdown
# 封面标题（取首个 # 标题）
> 副标题 / 汇报人 / 日期（紧跟封面的 > 引用块）

## 每张幻灯片的标题
- 一级要点
  - 二级要点（缩进 2 空格）
- 一级要点

## 下一张幻灯片
普通段落自动作为正文。
```

## 目录速查

```
.claude/skills/ppt-gen/
├── SKILL.md                    # Claude Code 入口（带触发词）
├── README.md                   # 本文件
├── scripts/
│   ├── gen.py                  # 生成器
│   └── requirements.txt
├── methodologies/              # 5 套骨架（参考 + Claude 重组用 prompt）
│   ├── shuzhi.md
│   ├── fupan.md
│   ├── guihua.md
│   ├── dabian.md
│   └── xiangmu.md
├── templates/
│   ├── content/                # 5 份可填空 markdown
│   └── pptx/                   # 视觉母版
└── examples/
    └── shuzhi/input.md         # 示例输入
```
