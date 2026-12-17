#!/usr/bin/env python3
"""给PPTX目录页挂"跳转到指定页"的超链接。

用法:
    python add_toc_links.py <pptx路径> '<shape名:目标页码JSON>'

示例:
    python add_toc_links.py deck.pptx '{"toc-link-1": 3, "toc-num-1": 3, "toc-link-2": 5}'

- shape名是SVG模板中约定的 id（会保留为PPTX里的shape.name）：
    toc-link-N = 目录第N张卡片标题文本框, toc-num-N = 第N个编号圆圈
- 目标页码为1-based；默认指向该部分的章节过渡页。
- 挂完自动复查并打印每个链接的实际目标页。
- 依赖: python-pptx
"""
import json
import sys

from pptx import Presentation


def _iter_all_shapes(shapes):
    for shape in shapes:
        yield shape
        if shape.shape_type == 6:  # GROUP
            yield from _iter_all_shapes(shape.shapes)


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    path, mapping_raw = sys.argv[1], sys.argv[2]
    mapping = {k: int(v) for k, v in json.loads(mapping_raw).items()}

    prs = Presentation(path)
    if len(prs.slides) < max(mapping.values()):
        print(f"[ERR] 目标页超出范围: 共{len(prs.slides)}页, 映射要求到第{max(mapping.values())}页")
        sys.exit(1)

    count = 0
    for shape in _iter_all_shapes(prs.slides[1].shapes):  # 目录固定在第2页
        if shape.name in mapping:
            shape.click_action.target_slide = prs.slides[mapping[shape.name] - 1]
            count += 1
    prs.save(path)
    print(f"[OK] 已挂载 {count}/{len(mapping)} 个链接")

    # 复查
    prs2 = Presentation(path)
    ok = True
    for shape in _iter_all_shapes(prs2.slides[1].shapes):
        if shape.name in mapping:
            tgt = shape.click_action.target_slide
            actual = list(prs2.slides).index(tgt) + 1 if tgt is not None else None
            status = "OK" if actual == mapping[shape.name] else "MISMATCH"
            if actual != mapping[shape.name]:
                ok = False
            print(f"  {shape.name} -> 第{actual}页 (期望{mapping[shape.name]}) [{status}]")
    sys.exit(0 if ok and count == len(mapping) else 2)


if __name__ == "__main__":
    main()
