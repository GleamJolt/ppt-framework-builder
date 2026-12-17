# ppt框架搭建（第一版）

WorkBuddy skill：一句话搭出一套可编辑的 PPT 框架骨架。

## 它做什么

从需求确认到成片交付的全流程固化：

1. 交互确认：问清主题出大纲（等用户确认）、有没有参考效果图（有则按图定版式与主色）、背景图来源（用户提供 / AI生成 / 纯色打底）；
2. 结构生成：封面 + 目录（卡片式，带编号）+ 每个章节"过渡页（PART 主题词胶囊）+ 空白标记内容页" + 致谢页，默认 11 页，随大纲分部数伸缩；
3. 出片管线：基于 [ppt-master](../ppt-master) 的 quick-generate 通道——SVG 页面 → 原生 DrawingML PPTX，除底图外全部为可编辑形状与文本框；
4. 超链接：`scripts/add_toc_links.py` 自动把目录标题与编号圆圈链接到各章节过渡页，带自验；
5. 验证交付：PowerPoint COM 渲染目检 + 链接逐个核对。

## 目录结构

```
ppt-framework-builder/
├── SKILL.md                  # skill 说明书（触发词、流程、硬性规则）
├── references/
│   ├── workflow.md           # 出片管线完整命令手册
│   └── svg-rules.md          # SVG 编写规范与踩坑清单
├── scripts/
│   └── add_toc_links.py      # 目录超链接挂载+自验脚本（依赖 python-pptx）
└── assets/templates/         # 5 类页面 SVG 模板
    ├── 01_封面.svg
    ├── 02_目录.svg
    ├── 03_过渡_主题词.svg
    ├── 04_内容空白页.svg
    └── 11_致谢.svg
```

## 安装

把整个 `ppt-framework-builder` 文件夹放进 WorkBuddy 用户级技能目录（`~/.workbuddy/skills/`）即可。依赖本机已安装 ppt-master skill 与 python-pptx。

## 使用

对话中说"帮我搭一套 XX 主题的 PPT 框架 / 做 PPT 骨架"即可触发。skill 会先确认大纲与素材来源，确认后才动工。

## 版本

- 第一版（2026-12-17）：源自"竞选宣传委员"PPT 实战项目沉淀，11 页默认结构，深蓝学术风默认配色（#0B3866 / #E8930C）。
