# SVG编写规范与踩坑清单

以下规则全部来自实战返工记录，违反任意一条都会被 ppt-master 质检拦下或导致PPTX异常。

## data-pptx-role 合法值

已验证可用：`background`（页面底图/纯色底）、`decoration`（装饰形状/蒙版/色块）、`logo`（标识图）。
**没有 `divider`、`image` 这类值**——用不了的名字会被警告（非阻断但别用）。页面根元素 `data-pptx-page-role` 已验证可用：`cover` / `toc` / `content` / `ending`。

## 根级 <g> 必须带 data-pptx-bounds

- 每个根级 `<g id="...">` 都要写 `data-pptx-bounds="x y w h"`，且必须**真正包住内容**：文字下缘含行高（54号字基线418时实际下探到约437），高度不够直接报错。
- 相邻模块 bounds 不得重叠，容差仅1px；目录标题区和卡片打架时优先把卡片整体下移。
- 经验值：空白内容页 section-mark 用 `110 310 660 140`，page-num 用 `1020 668 150 30`。
- 散落的根级 <text> 会被要求分组：逻辑内容（标题组）包 `<g id="...">`，页码等也各自成组。

## 图片裁剪（clipPath）

- 顶部弧形卡片等异形照片：`<defs><clipPath id="..."><path .../></clipPath></defs>`，图片上加 `clip-path="url(#id)"`。
- clipPathUnits 默认 userSpaceOnUse 即可；path 坐标是全局画布坐标。
- 图片框要覆盖卡片的弧顶最高点（控制点不等于实际曲线顶点，二次曲线顶点=(P0+2C+P2)/4），按顶点留余量。

## 命名与顺序

- SVG文件名字典序 = PPT页序，用两位数字前缀。
- 形状 id 会原样保留进 PPTX 的 shape.name，超链接脚本靠 `toc-link-N` / `toc-num-N` 找目标——改模板时不要动这些id。
- 同页面内 id 不可重复；跨页面可以重复但建议区分（封面用 cover-*，致谢页用 thanks-*）。

## 配色与质感（默认深蓝学术风）

- 主色 #0B3866 深蓝、点缀 #E8930C 琥珀、辅助 #A9C6E8 浅蓝 / #3E6EA8 描边蓝 / #33517A 小字蓝 / #9AA7B8 页码灰。
- 半透明蒙版：白纱 `fill="#FFFFFF" fill-opacity="0.84~0.88"`；章节罩层：主色 `fill-opacity="0.85"`。
- 图片+半透明色罩是"压暗照片托住文字"的通用手法，换章节氛围只换罩色。

## 文本

- 中文用 raw Unicode，不用HTML命名实体；XML保留字符转义。
- 居中多行文字用 text-anchor="middle" 单行text，不用tspan堆叠（除非必须）。
- 字号锚点：大标题76、过渡页主题词150、目录卡片标题30、正文26、小字22、页码16。
- 文字必须坐在半透明蒙版/色块上保证可读，禁止直接压在照片上。

## 页码与总页数

- 内容页右下角 `NN / 总数`；插入/合并/删减页面后**全量重算**所有内容页页码（过渡页、封面、致谢页不带页码）。
- 超链接目标页随结构变化重算：默认目录第N部 → 该部过渡页。

## 质检高频报错速查

| 报错 | 修法 |
|---|---|
| bounds overlap | 调整bounds或移动模块，留足间距 |
| exceeds data-pptx-bounds (vertical ~5.7%) | bounds高度加20 |
| ungrouped top-level element | 文字包进 <g> 或加 data-pptx-role |
| unknown data-pptx-page-role | 换成 cover/toc/content/ending |
| image is ... MiB advisory | 导出加 --image-sizing display |
| noncanonical style declarations | advisory可留；强迫症跑 compact_svg_styles.py |
