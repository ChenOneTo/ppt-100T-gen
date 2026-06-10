#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""按 build_spec 生成成品 PPTX：保留选定页 + 原位替换文本，完整保留模板设计。

用法:
    python build.py --template <模板.pptx> --spec <build_spec.json> --out <输出.pptx>

build_spec.json 结构:
    {
      "keep_slides": [0, 1, 4, 7, 23],     # 要保留的原始页索引(0 起)，输出按数组顺序
      "replacements": {                     # 键为"原始页索引"(字符串或数字均可)
        "0": [
          {"shape_id": 20, "text": "新标题"},
          {"shape_id": 24, "text": "副标题"}
        ],
        "1": [ {"shape_id": 36, "text": "..."} ]
      }
    }

说明:
 - 仅替换 replacements 中明确给出的 shape；未提及的保持原样。
 - 替换保留首个 run 的字体格式(字号/字体/颜色)，文字多行用 \n 分隔。
 - shape_id 不存在时跳过并告警，不崩溃。
 - keep_slides 省略或为空 => 保留全部页。
 - 注意: 输出页顺序目前等同"原始顺序中被保留的页"。keep_slides 仅决定保留哪些页；
   若数组顺序与原始顺序不同，本版本不做重排(重排需移动 sldId，留待后续迭代)。
"""
import sys
import io
import os
import json
import math
import argparse
import copy

try:
    sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8")
except Exception:
    pass

from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import MSO_AUTO_SIZE

EMU_PER_PT = 12700


def _normalize_keys(replacements):
    """把 replacements 的键统一成 int。"""
    norm = {}
    for k, v in (replacements or {}).items():
        try:
            norm[int(k)] = v
        except (ValueError, TypeError):
            print("WARN: 跳过非法的页索引键: %r" % k, file=sys.stderr)
    return norm


def _delete_slide_by_index(prs, index):
    """从 presentation 删除指定索引的幻灯片(移除 sldId 与其 rel)。"""
    sldIdLst = prs.slides._sldIdLst
    sldIds = list(sldIdLst)
    sldId = sldIds[index]
    rId = sldId.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
    # 移除 presentation 与该 slide 的关系
    try:
        prs.part.drop_rel(rId)
    except Exception:
        pass
    sldIdLst.remove(sldId)


def _copy_run_format(src, dst):
    try:
        if src.font.size is not None:
            dst.font.size = src.font.size
        if src.font.bold is not None:
            dst.font.bold = src.font.bold
        if src.font.name is not None:
            dst.font.name = src.font.name
        if src.font.color is not None and src.font.color.type is not None:
            dst.font.color.rgb = src.font.color.rgb
    except Exception:
        pass


def _replace_shape_text(shape, new_text):
    """原位替换文本框内容，保留每段首个 run 的格式。

    模板的文本框可能含多段(段落=换行)，如"标题\\n（添加二级标题）"。
    逐段复用已有段落格式写入新行；多出的旧段落删除，避免占位文字残留。
    """
    tf = shape.text_frame
    # 强制开启自动换行，避免长文本横向溢出文本框
    try:
        tf.word_wrap = True
    except Exception:
        pass
    lines = new_text.split("\n")
    paras = list(tf.paragraphs)
    fmt_src = paras[0].runs[0] if paras and paras[0].runs else None

    for i, line in enumerate(lines):
        if i < len(paras):
            p = paras[i]
            if p.runs:
                p.runs[0].text = line
                for run in p.runs[1:]:
                    run.text = ""
            else:
                r = p.add_run()
                r.text = line
                if fmt_src is not None:
                    _copy_run_format(fmt_src, r)
        else:
            p = tf.add_paragraph()
            r = p.add_run()
            r.text = line
            if fmt_src is not None:
                _copy_run_format(fmt_src, r)

    # 删除多余的旧段落(其 XML 元素)，避免残留占位文字
    for p in paras[len(lines):]:
        p._p.getparent().remove(p._p)


def _display_width(s):
    """以"中文字符=1 em"为基准估算一行文本的显示宽度(em)。"""
    w = 0.0
    for ch in s:
        # CJK / 全角约 1 em，其余(字母数字/标点/空格)约 0.55 em
        w += 1.0 if ord(ch) >= 0x2E80 else 0.55
    return w


def _fit_text_to_box(shape, min_pt=9.0, line_spacing=1.15):
    """根据文本量与文本框尺寸自动缩小字号，使内容收进框内。

    - 只缩小、不放大；按统一比例缩放，保留同框内标题/正文的相对大小。
    - 对"形状随文字自适应"的框先冻结为固定尺寸，避免撑大挤压版面。
    - 同时设为 PowerPoint 原生"溢出时缩小文字"，便于用户后续编辑。
    """
    if not shape.has_text_frame or shape.width is None or shape.height is None:
        return
    tf = shape.text_frame
    tf.word_wrap = True

    runs = [r for p in tf.paragraphs for r in p.runs]
    sizes = [r.font.size.pt for r in runs if r.font.size is not None]
    if not sizes:
        return  # 无显式字号(纯继承样式的短标题)不处理

    # 冻结自适应高度，按设计尺寸约束
    try:
        if tf.auto_size == MSO_AUTO_SIZE.SHAPE_TO_FIT_TEXT:
            tf.auto_size = None
    except Exception:
        pass

    ml = (tf.margin_left if tf.margin_left is not None else 91440) / EMU_PER_PT
    mr = (tf.margin_right if tf.margin_right is not None else 91440) / EMU_PER_PT
    mt = (tf.margin_top if tf.margin_top is not None else 45720) / EMU_PER_PT
    mb = (tf.margin_bottom if tf.margin_bottom is not None else 45720) / EMU_PER_PT
    avail_w = max(shape.width / EMU_PER_PT - ml - mr, 1.0)
    avail_h = max(shape.height / EMU_PER_PT - mt - mb, 1.0)

    def lines_needed(size):
        cap = max(avail_w / size, 0.5)  # 每行可容纳的 em 数
        total = 0
        for p in tf.paragraphs:
            txt = "".join(r.text for r in p.runs)
            total += max(1, math.ceil(_display_width(txt) / cap))
        return total

    cur = max(sizes)

    # 单行文本(按当前字号不换行)不做高度缩放：其高度由设计垂直居中决定，
    # 强缩会让标题/结束语等无谓变小。只在需要多行时才按高度收字。
    if lines_needed(cur) <= 1:
        try:
            tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        except Exception:
            pass
        return

    size = cur
    while size > min_pt:
        # 留 2% 余量，避免"刚好压线"在实际渲染中溢出
        if lines_needed(size) * size * line_spacing <= avail_h * 0.98:
            break
        size -= 1

    if size < cur:
        scale = size / cur
        for r in runs:
            if r.font.size is not None:
                r.font.size = Pt(round(r.font.size.pt * scale, 1))

    # 交给 PowerPoint 兜底：再有溢出时继续缩字
    try:
        tf.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass


def build(template, spec, out):
    prs = Presentation(template)
    total = len(prs.slides)

    keep = spec.get("keep_slides")
    if keep is None or keep == []:
        keep_set = set(range(total))
    else:
        keep_set = set(int(i) for i in keep)

    autofit = spec.get("autofit", True)
    min_pt = float(spec.get("min_font_pt", 9))
    replacements = _normalize_keys(spec.get("replacements", {}))

    # 1) 先按原始索引做文本替换(此时索引仍准确)
    for idx, slide in enumerate(prs.slides):
        if idx not in keep_set:
            continue
        reps = replacements.get(idx)
        if not reps:
            continue
        by_id = {sh.shape_id: sh for sh in slide.shapes}
        for rep in reps:
            sid = rep.get("shape_id")
            text = rep.get("text", "")
            sh = by_id.get(sid)
            if sh is None:
                print("WARN: page %d 无 shape_id=%s，跳过" % (idx, sid), file=sys.stderr)
                continue
            if not sh.has_text_frame:
                print("WARN: page %d shape_id=%s 无文本框，跳过" % (idx, sid), file=sys.stderr)
                continue
            _replace_shape_text(sh, text)
            if autofit:
                _fit_text_to_box(sh, min_pt=min_pt)

    # 2) 删除未保留页(倒序删，避免索引错位)
    for idx in sorted(range(total), reverse=True):
        if idx not in keep_set:
            _delete_slide_by_index(prs, idx)

    prs.save(out)
    return len(keep_set)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--template", required=True, help="模板 .pptx 路径")
    ap.add_argument("--spec", required=True, help="build_spec.json 路径")
    ap.add_argument("--out", required=True, help="输出 .pptx 路径")
    args = ap.parse_args()

    if not os.path.isfile(args.template):
        print("ERROR: 模板不存在: %s" % args.template, file=sys.stderr)
        sys.exit(1)
    if not os.path.isfile(args.spec):
        print("ERROR: spec 不存在: %s" % args.spec, file=sys.stderr)
        sys.exit(1)

    with open(args.spec, "r", encoding="utf-8") as f:
        spec = json.load(f)

    n = build(args.template, spec, args.out)
    print("已生成 %s (共 %d 页)" % (args.out, n))


if __name__ == "__main__":
    main()
