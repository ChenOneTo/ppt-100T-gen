#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""导出 PPT 模板每页每个 shape 的结构为 JSON，供内容映射使用。

用法:
    python inspect.py <模板文件路径> [--out struct.json]

输出 JSON 结构:
    {
      "file": "...",
      "slide_width_in": 13.33, "slide_height_in": 7.5,
      "slides": [
        {"index": 0, "page_type_guess": "封面",
         "shapes": [
            {"shape_id": 20, "kind": "TEXT_BOX", "left":..,"top":..,"width":..,"height":..,
             "font_pt": 36.0, "text": "...", "editable": true}
         ]}
      ]
    }
索引(index)从 0 开始，与 build.py 的 keep_slides / replacements 对齐。
"""
import sys
import io
import os
import json
import argparse

# Windows 控制台中文输出
try:
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
except Exception:
    pass

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

EMU_PER_INCH = 914400


def _shape_kind(shape):
    try:
        st = shape.shape_type
        return st.name if st is not None else "UNKNOWN"
    except Exception:
        return "UNKNOWN"


def _first_font_pt(shape):
    """取第一段第一个 run 的字号(pt)，用于猜测标题/正文。"""
    if not shape.has_text_frame:
        return None
    for para in shape.text_frame.paragraphs:
        for run in para.runs:
            if run.font is not None and run.font.size is not None:
                return round(run.font.size.pt, 1)
    return None


def _emu_to_in(v):
    if v is None:
        return None
    return round(v / EMU_PER_INCH, 2)


def _guess_page_type(slide, index, total):
    """基于位置/文本的粗略页面类型猜测。仅供参考，最终由调用方判断。"""
    texts = []
    for sh in slide.shapes:
        if sh.has_text_frame and sh.text_frame.text.strip():
            texts.append(sh.text_frame.text.strip())
    joined = " ".join(texts)
    low = joined.lower()
    if index == 0:
        return "封面"
    if index == total - 1:
        return "结尾"
    if any(k in joined for k in ["目录", "CONTENTS", "Contents"]) or "contents" in low:
        return "目录"
    if any(k in joined for k in ["团队", "Team", "成员"]) or "team" in low:
        return "团队页"
    has_chart = any(sh.has_chart for sh in slide.shapes)
    if has_chart:
        return "数据图表页"
    if any(k in joined for k in ["第一", "第二", "第三", "PART", "Part", "章节"]):
        return "章节过渡"
    return "内容页"


def inspect(path):
    prs = Presentation(path)
    total = len(prs.slides)
    out = {
        "file": os.path.basename(path),
        "slide_width_in": _emu_to_in(prs.slide_width),
        "slide_height_in": _emu_to_in(prs.slide_height),
        "slide_count": total,
        "slides": [],
    }
    for idx, slide in enumerate(prs.slides):
        srec = {
            "index": idx,
            "page_type_guess": _guess_page_type(slide, idx, total),
            "shapes": [],
        }
        for sh in slide.shapes:
            editable = bool(sh.has_text_frame and sh.text_frame.text.strip())
            rec = {
                "shape_id": sh.shape_id,
                "name": sh.name,
                "kind": _shape_kind(sh),
                "left": _emu_to_in(sh.left),
                "top": _emu_to_in(sh.top),
                "width": _emu_to_in(sh.width),
                "height": _emu_to_in(sh.height),
                "font_pt": _first_font_pt(sh),
                "text": sh.text_frame.text if sh.has_text_frame else "",
                "editable": editable,
            }
            srec["shapes"].append(rec)
        out["slides"].append(srec)
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("template", help="模板 .pptx 路径")
    ap.add_argument("--out", help="输出 JSON 路径；省略则打印到 stdout")
    args = ap.parse_args()

    if not os.path.isfile(args.template):
        print("ERROR: 模板不存在: %s" % args.template, file=sys.stderr)
        sys.exit(1)

    data = inspect(args.template)
    text = json.dumps(data, ensure_ascii=False, indent=2)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as f:
            f.write(text)
        print("已写入 %s (共 %d 页)" % (args.out, data["slide_count"]))
    else:
        print(text)


if __name__ == "__main__":
    main()
