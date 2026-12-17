# 出片管线完整手册

本skill依赖本机已安装的 ppt-master skill（`C:\Users\Lenovo\.workbuddy\skills\ppt-master\`）。全部制作通过其 quick-generate 通道完成。以下命令均已实战验证。

## 1. 建项目

```bash
python "C:\Users\Lenovo\.workbuddy\skills\ppt-master\scripts\project_manager.py" init <项目名> --quick-generate
```

- 项目落在工作区 `projects/<项目名>_<时间戳>/`。
- 用户提供的logo/照片复制进项目 `images/`。

## 2. 素材

- 背景照：按用户确认的来源。AI生成用 ImageGen（横版16:9做底图、竖版9:16做目录卡片），生成前必须报额度并征得同意。
- 生成图常见问题：右下角"AI生成"水印 → 底图窗口向上外扩裁掉（如 y=-60, height=820）。
- 透明底logo先检查 alpha 通道（透明比例、四角像素），可直接压在浅色蒙版上。
- 从logo取主色：对不透明像素做16级色阶统计取最高频色。

## 3. 写页面SVG

- 画布统一 viewBox="0 0 1280 720"，font-family="Microsoft YaHei"，颜色大写 #RRGGBB。
- 模板从 `assets/templates/` 复制到项目 `svg_output/` 改造：
  - 文件名字典序决定页序，务必用 `01_ 02_ 03_` 前缀；过渡页与内容页交错时用 `03_过渡_xx.svg` `04_内容xx.svg` 插号命名。
  - 全部文字换成实际内容；页码 `NN / 总页数` 全量重算。
- 写完后先跑字体测量校准：
  ```bash
  python <ppt-master>/scripts/text_measure.py calibrate <项目目录> --role title:"Microsoft YaHei":76 --role body:"Microsoft YaHei":26 ...
  ```
  （角色字号按当次设计填）

## 4. 质检

```bash
python <ppt-master>/scripts/svg_quality_checker.py <项目目录> --quick-generate --canonical-authoring --stage final --json
```

- 必须清零 error 才能导出；warning 可保留（多为文件体积提醒）。
- 常见错误与修法见 `svg-rules.md`。

## 5. 导出

```bash
python <ppt-master>/scripts/svg_to_pptx.py <项目目录> --quick-generate --no-notes --image-sizing display
```

- `--image-sizing display` 必加：把大图压到显示尺寸，防止PPTX虚胖（AI生成图常为3-4MB/张）。
- 产物在 `exports/<项目名>_<时间戳>.pptx`。多次导出会产生多个时间戳文件，交付时明确指出最新一份。

## 6. 挂目录超链接

导出后运行本skill自带脚本：

```bash
python <本skill>/scripts/add_toc_links.py <pptx路径> '{"toc-link-1": 3, "toc-link-2": 5, "toc-link-3": 7, "toc-link-4": 9, "toc-num-1": 3, "toc-num-2": 5, "toc-num-3": 7, "toc-num-4": 9}'
```

- 映射表的值是**目标页码（1-based）**，默认指向各部分的过渡页。
- 每次增删页面后必须重跑（重新导出会丢掉之前挂的链接）。
- 挂完验证：重新用 python-pptx 打开，打印每个 `toc-link-N`/`toc-num-N` 的 `click_action.target_slide` 页号，逐一核对。

## 7. 渲染验证（交付前必做）

浏览器截图偶发无帧，不可靠。用本机 PowerPoint COM 把关键页渲染成PNG：

```powershell
$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Open("<pptx绝对路径>", $true, $false, $false)
$pres.Slides.Item(<页号>).Export("<png输出路径>", "PNG", 1280, 720)
$pres.Close(); $pp.Quit()
```

目检清单：版式与示例图一致、无AI水印残留、文字无溢出截断、页码正确、目录卡片文字清晰。

## 8. 收尾

- 向项目 `.workbuddy/memory/日期.md` 追加工作日志（结构决定、新坑、产物路径）。
- present_files：PPTX + 至少一张关键页检查图。
- 交付说明固定包含：每页是什么、链接怎么用（放映点击跳转）、哪里可双击改字。
