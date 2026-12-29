# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "lxml>=5.0",
#   "Pillow>=10.0",
#   "python-pptx>=0.6.23",
# ]
# ///
"""Courseware PPTX Studio CLI: Spec initializer, static OOXML auditor,
dual-engine renderer (PowerPoint + WPS / LibreOffice), pixel-level bottom-edge
overflow scanner, and <=2x2 visual contact-sheet generator.

All subcommands write structured output to --output and keep stdout concise.
"""

from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

EMU_PER_INCH = 914400.0

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"

DEFAULT_AUDIT_CONFIG: Dict[str, Any] = {
    "expected_width_in": 13.333,
    "expected_height_in": 7.5,
    "safe_x_min_in": 0.54,
    "safe_x_max_in": 12.79,
    "body_y_min_in": 1.00,
    "body_y_max_in": 7.02,
    "header_line_y_in": 0.92,
    "footer_y_min_in": 7.08,
    "cjk_font": "楷体",
    "latin_font": "Times New Roman",
    "math_font": "Cambria Math",
    "check_fonts": True,
    "check_notes": True,
    "check_omml": True,
    "skip_cover_slide": True,
    "banned_phrases": [
        "一秒",
        "秒懂",
        "秒断",
        "神器",
        "震撼",
        "口诀",
        "合璧",
        "干货",
    ],
}

_GREEK_RE = re.compile(r"[\u0391-\u03a9\u03b1-\u03c9]")
_COMBINING_RE = re.compile(r"[\u0300-\u036f]")
_CJK_RE = re.compile(r"[\u4e00-\u9fff]")
_LATIN_RE = re.compile(r"[A-Za-z0-9]")
_FOOTNOTE_LINE_RE = re.compile(r"^\s*注\s*[：:]")
_SLIDE_NUM_RE = re.compile(r"(\d+)")


def _write_json(path: Path, payload: Dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def _require_lxml():
    try:
        from lxml import etree  # type: ignore

        return etree
    except ImportError:
        print("Error: missing dependency 'lxml'. Install with: pip install lxml", file=sys.stderr)
        sys.exit(1)


def _require_pil():
    try:
        from PIL import Image, ImageDraw, ImageFont  # type: ignore

        return Image, ImageDraw, ImageFont
    except ImportError:
        print("Error: missing dependency 'Pillow'. Install with: pip install Pillow", file=sys.stderr)
        sys.exit(1)


# ---------------------------------------------------------------------------
# Subcommand 1: init-spec
# ---------------------------------------------------------------------------

def cmd_init_spec(args: argparse.Namespace) -> int:
    modules = {m.strip().lower() for m in args.modules.split(",") if m.strip()}
    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    visual_block = (
        """### 3.1 画布与页眉页脚骨架（纯白学术默认预设，可按系列覆盖）
- 页面底色：纯白 `#FFFFFF`（严禁整页铺浅色背景）。
- 安全边距：左右 `0.58 in`（正文宽 `12.17 in`）；顶边装饰条 `y = 0.00 in, h = 0.08 in`（主色 `#1B4F72`）；页眉分隔线 `y = 0.92 in`（`#D5E3EE`）。
- 正文可用区：`y = 1.08 in` 至 `y = 7.00 in`（净高 `5.92 in`），与页脚保留 `>= 0.16 in` 呼吸间隔。
- 页脚锁定：`y = 7.16 in, h = 0.24 in`（`11 pt`，`#5D6D7E`），左下 `{{COURSE_NAME}} · {{CHAPTER_TITLE}}`，右下 `X / N`。
- 封面构图：上方约 40% 横向主题图 + 紧贴下方的 `0.07 in` 主色分隔条；下方纯白底居中排课程名、章节名、短饰线与主讲人信息。

### 3.2 四类核心语义容器（严禁混用；非理工课程可重命名语义）
1. **定义/核心概念容器**：浅冰蓝底 `#EDF5FB` + 顶部约 20% 雾霾蓝顶栏 `#C6DEF1`（标题左对齐加粗 `19–20 pt`，正文 `17–18.5 pt`）。
2. **定理/核心原理容器**：极浅灰蓝底 `#F4F7FA` + 左侧细竖向主色强调条 `#1B4F72`（标题 `18–19 pt`，正文 `16.5–17.5 pt`）。
3. **例题/案例演示容器**：极浅灰蓝底 `#F4F7FA` + 左上雾霾蓝胶囊编号徽章 `#C6DEF1` + 同行加粗题名（`18 pt`）+ 正文（`16–17 pt`）。
4. **推论/延伸结论容器**：极浅灰蓝底 `#F4F7FA` + 淡灰蓝细描边 `#DFE8F0`（无顶栏/无竖条/无徽章；标题主色加粗 `17.5–18 pt`，正文 `15.5–16.5 pt`）。
- 非核心说明卡：`#F4F7FA` 配 `#DFE8F0` 细描边；配图卡纯白底 `#FFFFFF` 配 `#D5E3EE` 细框；表格表头 `#C6DEF1`、斑马行 `#F4F7FA`。

### 3.3 字体规范
- 中文：`{{CJK_FONT|楷体}}`；普通西文与数字：`{{LATIN_FONT|Times New Roman}}`；混合段落逐段锁定字体。"""
        if args.preset == "academic"
        else """### 3.1 视觉骨架（自定义留白模板）
- 页面底色：`{{CANVAS_BG|#FFFFFF}}`
- 主色 / 辅色 / 中性底色：`{{PRIMARY_HEX}}` / `{{SECONDARY_HEX}}` / `{{NEUTRAL_HEX}}`
- 安全区坐标：左右边距 `{{MARGIN_X|0.58 in}}`，页眉分隔线 `{{HEADER_Y|0.92 in}}`，正文区 `{{BODY_Y_MIN|1.08 in}}`–`{{BODY_Y_MAX|7.00 in}}`，页脚 `{{FOOTER_Y|7.16 in}}`。
- 语义容器清单：请列出本系列固定的核心容器名称、结构差异与配色。
- 字体映射：中文 `{{CJK_FONT}}` / 西文 `{{LATIN_FONT}}`。"""
    )

    omml_block = (
        """## 四、公式与双端防溢出护栏（OMML 增强模块）
- 全文（含正文、标题与表格单元格）必须使用 PowerPoint / WPS 双兼容的标准 OOXML 原生可编辑公式（OMML），严禁图片公式或截图；底层采用形状级 `<mc:Choice>` + `<mc:Fallback>` 与规范 `<m:degHide>`。
- 公式内统一使用 `Cambria Math`；禁止在纯文本中裸混 `°`、`×`、希腊字母、`⟨⟩` 或组合上划线/波浪号。
- 禁止行内或独立公式式中折行，禁止公式后标点孤立折至下行行首。
- 独立居中公式中的大型算子（∑、∫ 等）开启 `<m:grow m:val="1"/>` 与 `undOvr`；矩阵 `<m:m>` 或表格单元格内强制 `<m:grow m:val="0"/>` 与 `subSup`。
- WPS 行盒通常较 PowerPoint 高 15%–25%：普通卡片底部留白 `0.15–0.25 in`，含大公式卡片 `0.22–0.28 in`（公式净高按 `>= 0.85 in` 估算），上方含大算子卡片与下方元素间距 `>= 0.16 in`。
"""
        if "omml" in modules
        else ""
    )

    diagram_block = (
        """## 五、配图质量与可视化规范（配图增强模块）
- 配图覆盖率目标：约 `35%–45%` 的正文页（优先为抽象概念、结构直观与流程配简明原理图）；所有数据图表须有真实依据，严禁编造。
- 多子图组合图：收紧 `xlim`/`ylim` 与 `hspace`/`wspace`，确保子图标题紧贴自身图体上方且不贴近上一子图坐标轴。
- 流程图/架构图：方框间预留充足间距，箭头标注置于正上方居中或独立白底标签中，严禁被相邻方框遮挡。
"""
        if "diagram" in modules
        else ""
    )

    paper_block = (
        """## 六、学术论文与工程案例专题适配规则（专题增强模块）
- 当本讲以案例研究或期刊/学位论文为主资料时自动生效：剔除文献综述、硬件清单与致谢，按「问题概述 → 核心模型构建 → 算法/计算流程 → 仿真与实验验证」组织教学主线。
- 真实样机/实验台架/实测图从原 PDF 高清裁剪嵌入白底图卡并注明出处与原图号；原理图、流程图与可复现数据曲线按全系列配色代码重绘。
- 所有参数与实验指标 100% 源自原资料并标注出处；不强凑定义/定理容器，同时保持画布骨架、页眉页脚、字体与备注规范 100% 统一。
"""
        if "paper" in modules
        else ""
    )

    content = f"""# {{{{COURSE_NAME}}}} — 教学 PPT 制作规范（项目级 Spec）

> 角色定位：具备高校教学经验的课程设计专家与专业 PPT 设计师，兼顾内容逻辑、视觉克制与课堂演示效果。

## 一、课程画像与资料权责
1. **课程名称**：`{{{{COURSE_NAME}}}}`
2. **主讲人信息**：`{{{{INSTRUCTOR_LABEL}}}}`
3. **授课对象**：`{{{{TARGET_AUDIENCE}}}}`
4. **页数原则**：根据核心内容自然确定（参考 `{{{{SLIDE_RANGE|35–50 页}}}}`），每页内容饱满、逻辑紧凑；有效内容不足版面 60% 时合并或补充例题/原理图，严禁为凑页数拆页或注水。
5. **交付规格**：`16:9`（`13.333 × 7.5 in`），原生可编辑 `.pptx`。
6. **多源资料分级与冲突处理**：
   - 主线思路文档（讲授思路/大纲 Word）：决定本讲叙事顺序与重点节奏；
   - 权威理论基准（教材/规范 PDF）：决定定义、公式、符号与例题的准确性；
   - 历史参考课件（原版 PPT/PDF，可选）：参考展示深度与排版；若缺失则直接以主线文档 + 权威教材构建；
   - 封面参考素材（可选）：仅用于确定封面构图与视觉元素。
   - **冲突红线**：资料间存在符号、数据或逻辑冲突时，必须先列出差异与疑似笔误等待确认，不得静默择一或擅自改动。

## 二、内容边界、语言风格与演讲者备注
1. **教学内容范围**：`{{{{CONTENT_SCOPE|聚焦核心概念、结论、例题与原理直观，省去繁复证明}}}}`；严格按所给资料逻辑组织，改动须先征得同意。
2. **教材式书面语**：先交代讨论的空间/背景、对象、符号与适用条件，再引出核心结论或公式。
   - 严禁感叹号、反问句、口语/营销化表达及演讲稿式正文；
   - 禁止正文堆砌花哨总结/启示标签卡，正文不再放置底部 `注：……` 行；
   - 英文参考资料须准确消化为规范中文教材术语（经典人名与算法专名可保留英文原名），禁止大段直贴英文。
3. **结尾拓展边界**：结尾如需拓展，统一定位为「课后思考」，紧扣本讲知识，不得擅自锁死后续课次的大纲与章节编号。
4. **固定四段式演讲者备注（Notes）**（模块标题与每条要点间须空一行）：
   - `【此页简注】`：承接原正文底部的简短补充、易错提醒或一句话点睛；
   - `【口头讲授要点】`：通俗直观解释、类比与课堂节奏提示；
   - `【内容溯源】`：逐条区分「教材原文」「原版PPT/参考课件改进」「AI自行补充」；
   - `【配图说明】`（仅含图页必填）：写明选取特例、各图元（坐标轴/颜色/虚实线/阴影/箭头）含义及一句话核心结论，确保零门槛读图。

## 三、视觉系统与排版约束
{visual_block}
- 卡片底板高度须随内部实渲内容动态伸缩，严禁将空卡片硬拉至页面底部。

{omml_block}{diagram_block}{paper_block}## 七、四阶段门控制作与双端质检流程
1. **Stage 1（资料分析与大纲）**：解析资料、列出冲突/勘误与拟新增配图清单（位置/内容/用途），输出完整大纲 -> **等待确认**。
2. **Stage 2（封面与样张）**：锁定视觉模板，制作封面 + 2 页典型内容页并自检 -> **等待确认**。
3. **Stage 3（分批制作）**：每 `5–10` 页为一批制作，每批完成即时执行静态合规审计并通过后再推进下一批。
4. **Stage 4（终稿双端质检）**：执行静态审计 + PowerPoint & WPS 双端实渲导出 PNG + 卡片底边像素碰撞扫描（碰撞数须为 `0`，底部留白 `>= 0.14 in`，正文未越过 `y = 7.00 in`）+ `<= 2×2` 高清拼图目视复核。
- *免审说明*：默认未获确认不得进入下一阶段；仅当用户显式指令「无需审查，直接做到最后」时，各阶段经内部严格自检达标后自动推进，并在终稿汇报顶部集中列出资料冲突、勘误与双端核查结果（若缺失单一渲染端须显式告警）。
"""
    out_path.write_text(content, encoding="utf-8")
    print(f"Success! Spec template written to: {out_path}")
    return 0


# ---------------------------------------------------------------------------
# Subcommand 2: audit
# ---------------------------------------------------------------------------

def _get_xfrm_inches(sp_el) -> Optional[Tuple[float, float, float, float]]:
    xfrm = sp_el.find(f"./{{{P_NS}}}spPr/{{{A_NS}}}xfrm")
    if xfrm is None:
        xfrm = sp_el.find(f"./{{{P_NS}}}xfrm")
    if xfrm is None:
        return None
    off = xfrm.find(f"{{{A_NS}}}off")
    ext = xfrm.find(f"{{{A_NS}}}ext")
    if off is None or ext is None:
        return None
    try:
        x = int(off.get("x", "0")) / EMU_PER_INCH
        y = int(off.get("y", "0")) / EMU_PER_INCH
        w = int(ext.get("cx", "0")) / EMU_PER_INCH
        h = int(ext.get("cy", "0")) / EMU_PER_INCH
        return (x, y, w, h)
    except ValueError:
        return None


def _iter_active_shapes(sp_tree) -> List[Tuple[Any, bool]]:
    """Yield (shape_el, inside_mc_choice) skipping <mc:Fallback> duplicates."""
    results: List[Tuple[Any, bool]] = []

    def walk(node, in_choice: bool) -> None:
        for child in node:
            tag = child.tag
            if tag == f"{{{MC_NS}}}AlternateContent":
                choice = child.find(f"{{{MC_NS}}}Choice")
                if choice is not None:
                    walk(choice, True)
            elif tag == f"{{{MC_NS}}}Fallback":
                continue
            elif tag in (
                f"{{{P_NS}}}sp",
                f"{{{P_NS}}}pic",
                f"{{{P_NS}}}graphicFrame",
                f"{{{P_NS}}}cxnSp",
            ):
                results.append((child, in_choice))
            elif tag == f"{{{P_NS}}}grpSp":
                walk(child, in_choice)

    walk(sp_tree, False)
    return results


def _read_slide_notes_text(zf: zipfile.ZipFile, slide_idx: int, etree) -> str:
    rels_path = f"ppt/slides/_rels/slide{slide_idx}.xml.rels"
    if rels_path not in zf.namelist():
        return ""
    rels_root = etree.fromstring(zf.read(rels_path))
    target = None
    for rel in rels_root:
        if "notesSlide" in (rel.get("Type") or ""):
            target = rel.get("Target")
            break
    if not target:
        return ""
    norm = os.path.normpath(os.path.join("ppt/slides", target)).replace("\\", "/")
    if norm not in zf.namelist():
        return ""
    notes_root = etree.fromstring(zf.read(norm))
    paras: List[str] = []
    for sp in notes_root.findall(f".//{{{P_NS}}}sp"):
        ph = sp.find(f".//{{{P_NS}}}ph")
        if ph is not None and ph.get("type") == "sldNum":
            continue
        for p in sp.findall(f".//{{{A_NS}}}p"):
            txt = "".join(t.text or "" for t in p.findall(f".//{{{A_NS}}}t"))
            paras.append(txt)
    return "\n".join(paras).strip()


def cmd_audit(args: argparse.Namespace) -> int:
    etree = _require_lxml()
    pptx_path = Path(args.pptx)
    if not pptx_path.is_file():
        print(f"Error: PPTX not found: {pptx_path}", file=sys.stderr)
        return 1

    cfg = dict(DEFAULT_AUDIT_CONFIG)
    if args.config:
        cfg.update(json.loads(Path(args.config).read_text(encoding="utf-8")))

    issues_global: List[Dict[str, Any]] = []
    slides_report: List[Dict[str, Any]] = []
    total_errors = 0
    total_warnings = 0

    with zipfile.ZipFile(pptx_path, "r") as zf:
        pres_xml = etree.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_xml.find(f".//{{{P_NS}}}sldSz")
        slide_w_in = int(sld_sz.get("cx", "0")) / EMU_PER_INCH if sld_sz is not None else 0.0
        slide_h_in = int(sld_sz.get("cy", "0")) / EMU_PER_INCH if sld_sz is not None else 0.0
        if (
            abs(slide_w_in - cfg["expected_width_in"]) > 0.06
            or abs(slide_h_in - cfg["expected_height_in"]) > 0.06
        ):
            issues_global.append(
                {
                    "severity": "error",
                    "code": "ASPECT_RATIO",
                    "message": f"Slide size is {slide_w_in:.3f}x{slide_h_in:.3f} in; expected {cfg['expected_width_in']}x{cfg['expected_height_in']} in.",
                }
            )
            total_errors += 1

        slide_names = sorted(
            [
                n
                for n in zf.namelist()
                if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)
            ],
            key=lambda s: int(_SLIDE_NUM_RE.findall(s)[-1]),
        )

        for idx, sname in enumerate(slide_names, start=1):
            is_cover = idx == 1 and cfg["skip_cover_slide"]
            s_errors: List[Dict[str, Any]] = []
            s_warnings: List[Dict[str, Any]] = []

            root = etree.fromstring(zf.read(sname))
            sp_tree = root.find(f".//{{{P_NS}}}cSld/{{{P_NS}}}spTree")
            if sp_tree is None:
                continue

            active_shapes = _iter_active_shapes(sp_tree)
            has_picture = False
            omml_count = 0

            for shape_el, in_choice in active_shapes:
                tag = shape_el.tag
                if tag == f"{{{P_NS}}}pic":
                    has_picture = True

                bbox = _get_xfrm_inches(shape_el)
                if bbox is not None and not is_cover:
                    x, y, w, h = bbox
                    x2, y2 = x + w, y + h
                    is_top_bar = y < 0.15 and h < 0.15
                    is_full_canvas = w > slide_w_in - 0.2 and h > slide_h_in - 0.2
                    is_header = y < 0.98 and y2 <= 1.02
                    is_footer = y >= cfg["footer_y_min_in"]
                    if not (is_top_bar or is_full_canvas or is_header or is_footer):
                        if y2 > cfg["body_y_max_in"]:
                            s_errors.append(
                                {
                                    "code": "BODY_BOTTOM_OVERFLOW",
                                    "message": f"Body shape bottom y={y2:.2f} in exceeds {cfg['body_y_max_in']:.2f} in.",
                                }
                            )
                        if x < cfg["safe_x_min_in"] or x2 > cfg["safe_x_max_in"]:
                            s_warnings.append(
                                {
                                    "code": "HORIZONTAL_MARGIN",
                                    "message": f"Body shape x=[{x:.2f}, {x2:.2f}] in outside [{cfg['safe_x_min_in']:.2f}, {cfg['safe_x_max_in']:.2f}] in.",
                                }
                            )

                # OMML checks
                a14_nodes = shape_el.findall(f".//{{{A14_NS}}}m")
                if a14_nodes:
                    omml_count += len(a14_nodes)
                    if cfg["check_omml"] and tag == f"{{{P_NS}}}sp":
                        if not in_choice:
                            s_errors.append(
                                {
                                    "code": "OMML_NO_ALTERNATE_CONTENT",
                                    "message": "Shape contains <a14:m> OMML without shape-level <mc:AlternateContent><mc:Choice> wrapper.",
                                }
                            )
                        else:
                            mc_parent = shape_el.getparent().getparent()
                            if mc_parent is None or mc_parent.find(f"{{{MC_NS}}}Fallback") is None:
                                s_errors.append(
                                    {
                                        "code": "OMML_NO_FALLBACK",
                                        "message": "Shape <mc:AlternateContent> is missing <mc:Fallback>.",
                                    }
                                )

                    if cfg["check_omml"]:
                        for rad in shape_el.findall(f".//{{{M_NS}}}rad"):
                            if rad.find(f"./{{{M_NS}}}radPr/{{{M_NS}}}degHide") is None:
                                s_errors.append(
                                    {
                                        "code": "OMML_RAD_NO_DEGHIDE",
                                        "message": "<m:rad> missing <m:radPr><m:degHide> (causes malformed roots in WPS).",
                                    }
                                )
                        # Check nary inside matrix or table cells
                        for container_tag, label in [
                            (f"{{{M_NS}}}m", "matrix"),
                            (f"{{{A_NS}}}tc", "table cell"),
                        ]:
                            for cont in shape_el.findall(f".//{container_tag}"):
                                for nary in cont.findall(f".//{{{M_NS}}}nary"):
                                    npr = nary.find(f"{{{M_NS}}}naryPr")
                                    grow = npr.find(f"{{{M_NS}}}grow") if npr is not None else None
                                    lim = npr.find(f"{{{M_NS}}}limLoc") if npr is not None else None
                                    if grow is None or grow.get(f"{{{M_NS}}}val") != "0":
                                        s_errors.append(
                                            {
                                                "code": "OMML_CELL_NARY_GROW",
                                                "message": f"<m:nary> inside {label} must set <m:grow m:val='0'/>.",
                                            }
                                        )
                                    if lim is None or lim.get(f"{{{M_NS}}}val") != "subSup":
                                        s_warnings.append(
                                            {
                                                "code": "OMML_CELL_NARY_LIMLOC",
                                                "message": f"<m:nary> inside {label} should set <m:limLoc m:val='subSup'/>.",
                                            }
                                        )

                        for mr in shape_el.findall(f".//{{{M_NS}}}r"):
                            latin = mr.find(f"./{{{A_NS}}}rPr/{{{A_NS}}}latin")
                            if latin is None or latin.get("typeface") != cfg["math_font"]:
                                s_warnings.append(
                                    {
                                        "code": "OMML_MATH_FONT",
                                        "message": f"OMML run missing typeface='{cfg['math_font']}'.",
                                    }
                                )
                                break

                # Text register, stray symbol, and font checks
                if not is_cover:
                    for p_el in shape_el.findall(f".//{{{A_NS}}}p"):
                        p_runs = p_el.findall(f"./{{{A_NS}}}r")
                        p_text = "".join(
                            (r.findtext(f"{{{A_NS}}}t") or "") for r in p_runs
                        )
                        if not p_text.strip():
                            continue

                        if "!" in p_text or "！" in p_text:
                            s_errors.append(
                                {
                                    "code": "EXCLAMATION_MARK",
                                    "message": f"Exclamation mark found in slide body: {p_text[:60]!r}",
                                }
                            )
                        for phrase in cfg["banned_phrases"]:
                            if phrase in p_text:
                                s_warnings.append(
                                    {
                                        "code": "COLLOQUIAL_PHRASE",
                                        "message": f"Colloquial/banned phrase {phrase!r} in: {p_text[:60]!r}",
                                    }
                                )
                        if _FOOTNOTE_LINE_RE.match(p_text):
                            s_errors.append(
                                {
                                    "code": "BODY_FOOTNOTE_LINE",
                                    "message": f"Bottom '注：' line found on slide body (move to Notes 【此页简注】): {p_text[:60]!r}",
                                }
                            )

                        # Stray Unicode math/symbol trap checks
                        if any(ch in p_text for ch in ("⟨", "⟩")) or _COMBINING_RE.search(p_text):
                            s_errors.append(
                                {
                                    "code": "STRAY_UNICODE_MATH",
                                    "message": f"Unicode angle bracket or combining diacritic in plain text: {p_text[:60]!r}",
                                }
                            )
                        if _CJK_RE.search(p_text) and (
                            "°" in p_text or "×" in p_text or _GREEK_RE.search(p_text)
                        ):
                            s_warnings.append(
                                {
                                    "code": "CJK_SYMBOL_FALLBACK_RISK",
                                    "message": f"Plain-text ° / × / Greek mixed with CJK (wrap in OMML to avoid full-width gap): {p_text[:60]!r}",
                                }
                            )

                        # Font consistency check
                        if cfg["check_fonts"]:
                            for r in p_runs:
                                t_val = r.findtext(f"{{{A_NS}}}t") or ""
                                if not t_val.strip():
                                    continue
                                rpr = r.find(f"{{{A_NS}}}rPr")
                                ea = rpr.find(f"{{{A_NS}}}ea") if rpr is not None else None
                                latin = rpr.find(f"{{{A_NS}}}latin") if rpr is not None else None
                                if _CJK_RE.search(t_val):
                                    if ea is None or ea.get("typeface") != cfg["cjk_font"]:
                                        s_warnings.append(
                                            {
                                                "code": "CJK_FONT_DRIFT",
                                                "message": f"CJK run does not lock ea='{cfg['cjk_font']}': {t_val[:30]!r}",
                                            }
                                        )
                                        break
                                elif _LATIN_RE.search(t_val):
                                    if latin is None or latin.get("typeface") not in (
                                        cfg["latin_font"],
                                        cfg["math_font"],
                                    ):
                                        s_warnings.append(
                                            {
                                                "code": "LATIN_FONT_DRIFT",
                                                "message": f"Latin/digit run does not lock latin='{cfg['latin_font']}': {t_val[:30]!r}",
                                            }
                                        )
                                        break

            # Speaker notes check
            notes_text = _read_slide_notes_text(zf, idx, etree)
            if cfg["check_notes"] and not is_cover:
                if not notes_text:
                    s_errors.append(
                        {
                            "code": "NOTES_MISSING",
                            "message": "Content slide is missing Speaker Notes.",
                        }
                    )
                else:
                    first_non_empty = next(
                        (ln.strip() for ln in notes_text.splitlines() if ln.strip()), ""
                    )
                    if not first_non_empty.startswith("【此页简注】"):
                        s_errors.append(
                            {
                                "code": "NOTES_ORDER",
                                "message": "Speaker Notes must begin with 【此页简注】.",
                            }
                        )
                    for req_hdr in ("【口头讲授要点】", "【内容溯源】"):
                        if req_hdr not in notes_text:
                            s_warnings.append(
                                {
                                    "code": "NOTES_SECTION_MISSING",
                                    "message": f"Speaker Notes missing section {req_hdr}.",
                                }
                            )
                    if has_picture and "【配图说明】" not in notes_text:
                        s_errors.append(
                            {
                                "code": "NOTES_FIGURE_GUIDE_MISSING",
                                "message": "Slide contains a figure/image but Speaker Notes lack 【配图说明】.",
                            }
                        )
                    # Check blank-line separation
                    lines = [ln.strip() for ln in notes_text.splitlines()]
                    max_consecutive = 0
                    cur = 0
                    for ln in lines:
                        if ln:
                            cur += 1
                            max_consecutive = max(max_consecutive, cur)
                        else:
                            cur = 0
                    if max_consecutive >= 4:
                        s_warnings.append(
                            {
                                "code": "NOTES_DENSE_BLOCK",
                                "message": f"Speaker Notes have {max_consecutive} consecutive lines without blank-line separation.",
                            }
                        )

            total_errors += len(s_errors)
            total_warnings += len(s_warnings)
            slides_report.append(
                {
                    "slide": idx,
                    "is_cover": is_cover,
                    "has_picture": has_picture,
                    "omml_count": omml_count,
                    "errors": s_errors,
                    "warnings": s_warnings,
                }
            )

    report = {
        "pptx": str(pptx_path.resolve()),
        "slide_count": len(slides_report),
        "summary": {
            "errors": total_errors,
            "warnings": total_warnings,
            "status": "PASS" if total_errors == 0 else "FAIL",
        },
        "global_issues": issues_global,
        "slides": slides_report,
    }
    out_path = Path(args.output)
    _write_json(out_path, report)
    print(
        f"Audit complete ({report['summary']['status']}): "
        f"{total_errors} errors, {total_warnings} warnings across {len(slides_report)} slides -> {out_path}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 3: render
# ---------------------------------------------------------------------------

def _render_via_com(
    prog_ids: List[str],
    pptx_path: Path,
    out_dir: Path,
    width: int,
    height: int,
) -> Tuple[bool, str, List[str]]:
    try:
        import pythoncom  # type: ignore
        import win32com.client  # type: ignore
    except ImportError:
        return False, "pywin32 not installed", []

    out_dir.mkdir(parents=True, exist_ok=True)
    abs_pptx = str(pptx_path.resolve())
    last_err = "COM ProgID unavailable"

    pythoncom.CoInitialize()
    try:
        for prog_id in prog_ids:
            app = None
            pres = None
            created_fresh = False
            try:
                try:
                    app = win32com.client.GetActiveObject(prog_id)
                except Exception:
                    app = win32com.client.DispatchEx(prog_id)
                    created_fresh = True

                # Open read-only without disrupting UI where possible
                try:
                    pres = app.Presentations.Open(abs_pptx, True, False, False)
                except Exception:
                    pres = app.Presentations.Open(abs_pptx, ReadOnly=True)

                exported: List[str] = []
                total = pres.Slides.Count
                for i in range(1, total + 1):
                    out_png = out_dir / f"slide_{i:02d}.png"
                    pres.Slides(i).Export(str(out_png.resolve()), "PNG", width, height)
                    exported.append(str(out_png.resolve()))
                return True, f"Rendered {total} slides via {prog_id}", exported
            except Exception as exc:
                last_err = f"{prog_id}: {exc}"
            finally:
                if pres is not None:
                    try:
                        pres.Close()
                    except Exception:
                        pass
                if app is not None and created_fresh:
                    try:
                        if app.Presentations.Count == 0:
                            app.Quit()
                    except Exception:
                        pass
        return False, last_err, []
    finally:
        pythoncom.CoUninitialize()


def _render_via_libreoffice(
    pptx_path: Path,
    out_dir: Path,
    width: int,
) -> Tuple[bool, str, List[str]]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False, "LibreOffice (soffice) not found on PATH", []
    try:
        import fitz  # type: ignore
    except ImportError:
        return False, "PyMuPDF (fitz) required for LibreOffice PDF->PNG rasterization", []

    out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, str(pptx_path.resolve())],
            capture_output=True,
            text=True,
            check=False,
        )
        if proc.returncode != 0:
            return False, f"soffice failed: {proc.stderr.strip() or proc.stdout.strip()}", []
        pdfs = list(Path(tmp).glob("*.pdf"))
        if not pdfs:
            return False, "soffice produced no PDF output", []
        doc = fitz.open(pdfs[0])
        exported: List[str] = []
        try:
            for idx, page in enumerate(doc, start=1):
                scale = width / max(page.rect.width, 1.0)
                pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
                out_png = out_dir / f"slide_{idx:02d}.png"
                pix.save(str(out_png))
                exported.append(str(out_png.resolve()))
        finally:
            doc.close()
        return True, f"Rendered {len(exported)} slides via LibreOffice + PyMuPDF", exported


def cmd_render(args: argparse.Namespace) -> int:
    pptx_path = Path(args.pptx)
    if not pptx_path.is_file():
        print(f"Error: PPTX not found: {pptx_path}", file=sys.stderr)
        return 1

    out_root = Path(args.out_dir)
    out_root.mkdir(parents=True, exist_ok=True)

    req = args.engines.strip().lower()
    if req == "auto":
        engine_list = ["powerpoint", "wps"] if sys.platform == "win32" else ["libreoffice"]
    else:
        engine_list = [e.strip().lower() for e in req.split(",") if e.strip()]

    results: Dict[str, Any] = {}
    rendered_engines: List[str] = []
    missing_engines: List[str] = []
    warnings: List[str] = []

    for eng in engine_list:
        eng_dir = out_root / eng
        if eng == "powerpoint":
            ok, msg, files = _render_via_com(
                ["PowerPoint.Application"], pptx_path, eng_dir, args.width, args.height
            )
        elif eng == "wps":
            ok, msg, files = _render_via_com(
                ["KWPP.Application", "WPP.Application"], pptx_path, eng_dir, args.width, args.height
            )
        elif eng == "libreoffice":
            ok, msg, files = _render_via_libreoffice(pptx_path, eng_dir, args.width)
        else:
            ok, msg, files = False, f"Unknown engine '{eng}'", []

        results[eng] = {"ok": ok, "message": msg, "png_dir": str(eng_dir.resolve()), "count": len(files)}
        if ok:
            rendered_engines.append(eng)
        else:
            missing_engines.append(eng)

    # Automatic LibreOffice fallback if Windows dual-engine both failed in auto mode
    if req == "auto" and not rendered_engines and "libreoffice" not in results:
        eng_dir = out_root / "libreoffice"
        ok, msg, files = _render_via_libreoffice(pptx_path, eng_dir, args.width)
        results["libreoffice"] = {"ok": ok, "message": msg, "png_dir": str(eng_dir.resolve()), "count": len(files)}
        if ok:
            rendered_engines.append("libreoffice")
            warnings.append("Neither PowerPoint nor WPS was available; fell back to LibreOffice. Manual dual-engine check recommended.")
        else:
            missing_engines.append("libreoffice")

    if "powerpoint" in missing_engines or "wps" in missing_engines:
        unverified = [e for e in ("powerpoint", "wps") if e in missing_engines]
        warnings.append(
            f"Unverified rendering engine(s): {', '.join(unverified)}. Explicitly disclose this gap in the final delivery report."
        )

    payload = {
        "pptx": str(pptx_path.resolve()),
        "rendered_engines": rendered_engines,
        "missing_engines": missing_engines,
        "warnings": warnings,
        "engines": results,
    }
    out_path = Path(args.output)
    _write_json(out_path, payload)

    if not rendered_engines:
        print(f"Error: no rendering engine succeeded. Details written to: {out_path}", file=sys.stderr)
        return 1

    print(
        f"Render complete: succeeded={rendered_engines}, missing={missing_engines} -> {out_path}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 4: scan (pixel-level bottom-edge collision & padding audit)
# ---------------------------------------------------------------------------

def _sorted_pngs(png_dir: Path) -> List[Path]:
    pngs = [p for p in png_dir.iterdir() if p.is_file() and p.suffix.lower() == ".png"]
    def sort_key(p: Path) -> Tuple[int, str]:
        nums = _SLIDE_NUM_RE.findall(p.stem)
        return (int(nums[-1]) if nums else 10**9, p.name.lower())
    return sorted(pngs, key=sort_key)


def _extract_card_boxes(slide_root, slide_w_in: float, slide_h_in: float) -> List[Dict[str, float]]:
    """Identify candidate content card background shapes inside the body zone."""
    sp_tree = slide_root.find(f".//{{{P_NS}}}cSld/{{{P_NS}}}spTree")
    if sp_tree is None:
        return []
    cards: List[Dict[str, float]] = []
    for shape_el, _ in _iter_active_shapes(sp_tree):
        if shape_el.tag != f"{{{P_NS}}}sp":
            continue
        bbox = _get_xfrm_inches(shape_el)
        if bbox is None:
            continue
        x, y, w, h = bbox
        # Card heuristics: inside body area, large enough to be a content card, not a full-slide background
        if y < 0.95 or (y + h) > 7.12:
            continue
        if w < 2.0 or h < 0.70:
            continue
        if w > slide_w_in - 0.3 and h > slide_h_in - 0.3:
            continue
        sppr = shape_el.find(f"{{{P_NS}}}spPr")
        if sppr is None:
            continue
        prst = sppr.find(f"{{{A_NS}}}prstGeom")
        prst_name = prst.get("prst", "") if prst is not None else ""
        if prst_name not in ("roundRect", "rect", "snip1Rect", "round2SameRect"):
            continue
        has_fill = sppr.find(f"{{{A_NS}}}solidFill") is not None
        ln = sppr.find(f"{{{A_NS}}}ln")
        has_line = ln is not None and ln.find(f"{{{A_NS}}}noFill") is None
        if not (has_fill or has_line):
            continue
        # Skip dark accent strips/headers (cards have light fills)
        srgb = sppr.find(f"./{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr")
        if srgb is not None:
            val = srgb.get("val", "FFFFFF")
            if len(val) == 6:
                r, g, b = int(val[0:2], 16), int(val[2:4], 16), int(val[4:6], 16)
                lum = 0.299 * r + 0.587 * g + 0.114 * b
                if lum < 170:
                    continue
        nv = shape_el.find(f"./{{{P_NS}}}nvSpPr/{{{P_NS}}}cNvPr")
        name = nv.get("name", "Card") if nv is not None else "Card"
        cards.append({"name": name, "x": x, "y": y, "w": w, "h": h})
    return cards


def cmd_scan(args: argparse.Namespace) -> int:
    etree = _require_lxml()
    Image, ImageDraw, _ = _require_pil()

    pptx_path = Path(args.pptx)
    png_dir = Path(args.png_dir)
    if not pptx_path.is_file():
        print(f"Error: PPTX not found: {pptx_path}", file=sys.stderr)
        return 1
    if not png_dir.is_dir():
        print(f"Error: PNG directory not found: {png_dir}", file=sys.stderr)
        return 1

    pngs = _sorted_pngs(png_dir)
    if not pngs:
        print(f"Error: no PNG files found in {png_dir}", file=sys.stderr)
        return 1

    annotated_dir = Path(args.annotated_dir) if args.annotated_dir else None
    if annotated_dir:
        annotated_dir.mkdir(parents=True, exist_ok=True)

    gray_thr = args.gray_threshold
    min_pad_in = args.min_padding_in
    band_above = args.band_above_px
    band_below = args.band_below_px

    total_collisions = 0
    total_padding_warns = 0
    total_breathing_violations = 0
    slide_results: List[Dict[str, Any]] = []

    with zipfile.ZipFile(pptx_path, "r") as zf:
        pres_xml = etree.fromstring(zf.read("ppt/presentation.xml"))
        sld_sz = pres_xml.find(f".//{{{P_NS}}}sldSz")
        slide_w_in = int(sld_sz.get("cx", "12192000")) / EMU_PER_INCH if sld_sz is not None else 13.333
        slide_h_in = int(sld_sz.get("cy", "6858000")) / EMU_PER_INCH if sld_sz is not None else 7.5

        slide_names = sorted(
            [n for n in zf.namelist() if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)],
            key=lambda s: int(_SLIDE_NUM_RE.findall(s)[-1]),
        )

        for idx, sname in enumerate(slide_names, start=1):
            if idx - 1 >= len(pngs):
                break
            png_path = pngs[idx - 1]
            if idx == 1 and not args.include_cover:
                slide_results.append({"slide": idx, "png": str(png_path.resolve()), "skipped_cover": True})
                continue

            root = etree.fromstring(zf.read(sname))
            cards = _extract_card_boxes(root, slide_w_in, slide_h_in)

            img_rgb = Image.open(png_path).convert("RGB")
            img_gray = img_rgb.convert("L")
            img_w, img_h = img_gray.size
            px_per_in_x = img_w / slide_w_in
            px_per_in_y = img_h / slide_h_in
            pix = img_gray.load()

            draw = ImageDraw.Draw(img_rgb) if annotated_dir else None
            card_reports: List[Dict[str, Any]] = []
            slide_flagged = False

            for card in cards:
                # Apply modest horizontal inset to avoid left accent strip / vertical border
                x0 = max(0, int(round((card["x"] + 0.16) * px_per_in_x)))
                x1 = min(img_w - 1, int(round((card["x"] + card["w"] - 0.10) * px_per_in_x)))
                y0 = max(0, int(round((card["y"] + 0.08) * px_per_in_y)))
                y_bot = min(img_h - 1, int(round((card["y"] + card["h"]) * px_per_in_y)))

                if x1 <= x0 or y_bot <= y0:
                    continue

                # 1. Scan bottom-edge collision band [y_bot - band_above, y_bot + band_below]
                band_top = max(y0, y_bot - band_above)
                band_bottom = min(img_h - 1, y_bot + band_below)
                dark_in_band = 0
                for py in range(band_top, band_bottom + 1):
                    for px in range(x0, x1 + 1):
                        if pix[px, py] < gray_thr:
                            dark_in_band += 1

                collision = dark_in_band >= 3

                # 2. Measure actual bottom padding above y_bot - 2px
                last_ink_y: Optional[int] = None
                for py in range(max(y0, y_bot - 2), y0 - 1, -1):
                    row_dark = 0
                    for px in range(x0, x1 + 1):
                        if pix[px, py] < gray_thr:
                            row_dark += 1
                            if row_dark >= 2:
                                break
                    if row_dark >= 2:
                        last_ink_y = py
                        break

                actual_pad_in = (
                    round((y_bot - last_ink_y) / px_per_in_y, 3)
                    if last_ink_y is not None
                    else None
                )
                pad_warn = actual_pad_in is not None and actual_pad_in < min_pad_in

                if collision:
                    total_collisions += 1
                    slide_flagged = True
                if pad_warn:
                    total_padding_warns += 1
                    slide_flagged = True

                card_reports.append(
                    {
                        "name": card["name"],
                        "box_in": {k: round(card[k], 3) for k in ("x", "y", "w", "h")},
                        "dark_pixels_in_bottom_band": dark_in_band,
                        "collision": collision,
                        "actual_bottom_padding_in": actual_pad_in,
                        "padding_warning": pad_warn,
                    }
                )

                if draw is not None:
                    color = (220, 38, 38) if (collision or pad_warn) else (22, 163, 74)
                    draw.rectangle([x0, y0, x1, y_bot], outline=color, width=2)
                    if collision:
                        draw.rectangle([x0, band_top, x1, band_bottom], outline=(220, 38, 38), width=2)

            # 3. Scan footer breathing zone y in [7.01, 7.13] in
            bz_x0 = int(round(0.58 * px_per_in_x))
            bz_x1 = min(img_w - 1, int(round(12.75 * px_per_in_x)))
            bz_y0 = int(round(7.01 * px_per_in_y))
            bz_y1 = min(img_h - 1, int(round(7.13 * px_per_in_y)))
            bz_dark = 0
            for py in range(bz_y0, bz_y1 + 1):
                for px in range(bz_x0, bz_x1 + 1):
                    if pix[px, py] < gray_thr:
                        bz_dark += 1
            bz_violation = bz_dark >= 5
            if bz_violation:
                total_breathing_violations += 1
                slide_flagged = True
                if draw is not None:
                    draw.rectangle([bz_x0, bz_y0, bz_x1, bz_y1], outline=(234, 88, 12), width=2)

            ann_path = None
            if annotated_dir is not None and (slide_flagged or args.annotate_all):
                ann_file = annotated_dir / f"scan_slide_{idx:02d}.png"
                img_rgb.save(ann_file)
                ann_path = str(ann_file.resolve())

            slide_results.append(
                {
                    "slide": idx,
                    "png": str(png_path.resolve()),
                    "cards_scanned": len(card_reports),
                    "flagged": slide_flagged,
                    "breathing_zone_dark_pixels": bz_dark,
                    "breathing_zone_violation": bz_violation,
                    "annotated_png": ann_path,
                    "cards": card_reports,
                }
            )

    summary = {
        "pptx": str(pptx_path.resolve()),
        "png_dir": str(png_dir.resolve()),
        "slides_scanned": len(slide_results),
        "total_collisions": total_collisions,
        "total_padding_warnings": total_padding_warns,
        "total_breathing_zone_violations": total_breathing_violations,
        "status": "PASS" if (total_collisions == 0 and total_breathing_violations == 0) else "FAIL",
        "flagged_slides": [s["slide"] for s in slide_results if s.get("flagged")],
        "slides": slide_results,
    }
    out_path = Path(args.output)
    _write_json(out_path, summary)
    print(
        f"Pixel scan complete ({summary['status']}): "
        f"collisions={total_collisions}, padding_warnings={total_padding_warns}, "
        f"breathing_violations={total_breathing_violations} -> {out_path}"
    )
    return 0


# ---------------------------------------------------------------------------
# Subcommand 5: contact-sheet (<= 2x2 visual review sheets)
# ---------------------------------------------------------------------------

def cmd_contact_sheet(args: argparse.Namespace) -> int:
    Image, ImageDraw, _ = _require_pil()
    png_dir = Path(args.png_dir)
    out_dir = Path(args.out_dir)
    if not png_dir.is_dir():
        print(f"Error: PNG directory not found: {png_dir}", file=sys.stderr)
        return 1

    m = re.fullmatch(r"(\d+)x(\d+)", args.grid.strip().lower())
    if not m:
        print(f"Error: invalid --grid {args.grid!r}; use format like '2x2'.", file=sys.stderr)
        return 1
    cols, rows = int(m.group(1)), int(m.group(2))
    per_sheet = cols * rows
    if per_sheet > 4 and not args.allow_larger:
        print("Error: contact sheet grid must not exceed 2x2 (4 slides) for crisp QA inspection (pass --allow-larger to override).", file=sys.stderr)
        return 1

    pngs = _sorted_pngs(png_dir)
    if not pngs:
        print(f"Error: no PNGs found in {png_dir}", file=sys.stderr)
        return 1

    out_dir.mkdir(parents=True, exist_ok=True)
    pad = 24
    label_h = 34
    cell_w = args.cell_width

    first = Image.open(pngs[0])
    aspect = first.height / max(first.width, 1)
    cell_h = int(round(cell_w * aspect))
    sheet_w = cols * cell_w + (cols + 1) * pad
    sheet_h = rows * (cell_h + label_h) + (rows + 1) * pad

    sheets_meta: List[Dict[str, Any]] = []
    num_sheets = math.ceil(len(pngs) / per_sheet)

    for s_idx in range(num_sheets):
        chunk = pngs[s_idx * per_sheet : (s_idx + 1) * per_sheet]
        canvas = Image.new("RGB", (sheet_w, sheet_h), (245, 247, 250))
        draw = ImageDraw.Draw(canvas)
        slide_labels: List[str] = []

        for local_i, p in enumerate(chunk):
            r = local_i // cols
            c = local_i % cols
            x = pad + c * (cell_w + pad)
            y = pad + r * (cell_h + label_h + pad)
            img = Image.open(p).convert("RGB").resize((cell_w, cell_h), Image.Resampling.LANCZOS)
            canvas.paste(img, (x, y + label_h))
            draw.rectangle([x - 1, y + label_h - 1, x + cell_w, y + label_h + cell_h], outline=(180, 195, 210), width=2)
            label = p.stem
            slide_labels.append(label)
            draw.text((x + 6, y + 8), label, fill=(27, 79, 114))

        sheet_file = out_dir / f"sheet_{s_idx + 1:02d}.png"
        canvas.save(sheet_file)
        sheets_meta.append(
            {"sheet": str(sheet_file.resolve()), "slides": slide_labels}
        )

    report = {
        "png_dir": str(png_dir.resolve()),
        "grid": f"{cols}x{rows}",
        "total_slides": len(pngs),
        "total_sheets": len(sheets_meta),
        "sheets": sheets_meta,
    }
    out_path = Path(args.output)
    _write_json(out_path, report)
    print(f"Contact sheets generated: {len(sheets_meta)} sheet(s) ({cols}x{rows}) -> {out_path}")
    return 0


# ---------------------------------------------------------------------------
# Argument parser
# ---------------------------------------------------------------------------

def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="slide_qa.py",
        description="Courseware PPTX Studio CLI toolkit for spec scaffolding and dual-engine QA.",
    )
    sub = parser.add_subparsers(dest="command", required=True)

    p_init = sub.add_parser("init-spec", help="Generate an anonymized parameterized PPTX specification template.")
    p_init.add_argument("--output", required=True, help="Destination markdown path.")
    p_init.add_argument("--preset", choices=["academic", "minimal"], default="academic")
    p_init.add_argument("--modules", default="omml,diagram", help="Comma-separated modules: omml,diagram,paper")
    p_init.set_defaults(func=cmd_init_spec)

    p_audit = sub.add_parser("audit", help="Run static OOXML compliance audit on a PPTX file.")
    p_audit.add_argument("--pptx", required=True, help="Path to target .pptx file.")
    p_audit.add_argument("--output", required=True, help="Output JSON report path.")
    p_audit.add_argument("--config", default=None, help="Optional JSON file overriding audit thresholds/fonts.")
    p_audit.set_defaults(func=cmd_audit)

    p_render = sub.add_parser("render", help="Render PPTX slides to PNG via PowerPoint/WPS/LibreOffice.")
    p_render.add_argument("--pptx", required=True, help="Path to target .pptx file.")
    p_render.add_argument("--out-dir", required=True, help="Directory to store per-engine rendered PNGs.")
    p_render.add_argument("--engines", default="auto", help="auto or comma-separated: powerpoint,wps,libreoffice")
    p_render.add_argument("--width", type=int, default=1920)
    p_render.add_argument("--height", type=int, default=1080)
    p_render.add_argument("--output", required=True, help="Output JSON manifest path.")
    p_render.set_defaults(func=cmd_render)

    p_scan = sub.add_parser("scan", help="Scan rendered PNGs for card bottom-edge pixel collisions and padding.")
    p_scan.add_argument("--pptx", required=True, help="Path to target .pptx file.")
    p_scan.add_argument("--png-dir", required=True, help="Directory containing rendered slide PNGs.")
    p_scan.add_argument("--output", required=True, help="Output JSON scan report path.")
    p_scan.add_argument("--annotated-dir", default=None, help="Optional dir to save debug PNGs with collision overlays.")
    p_scan.add_argument("--annotate-all", action="store_true", help="Save annotated PNGs for every slide, not only flagged ones.")
    p_scan.add_argument("--include-cover", action="store_true", help="Include slide 1 (cover) in card scanning.")
    p_scan.add_argument("--gray-threshold", type=int, default=150)
    p_scan.add_argument("--min-padding-in", type=float, default=0.14)
    p_scan.add_argument("--band-above-px", type=int, default=6)
    p_scan.add_argument("--band-below-px", type=int, default=14)
    p_scan.set_defaults(func=cmd_scan)

    p_cs = sub.add_parser("contact-sheet", help="Combine rendered slide PNGs into <=2x2 visual review sheets.")
    p_cs.add_argument("--png-dir", required=True, help="Directory containing rendered slide PNGs.")
    p_cs.add_argument("--out-dir", required=True, help="Output directory for contact sheet PNGs.")
    p_cs.add_argument("--grid", default="2x2", help="Grid dimensions (default: 2x2, max 4 slides per sheet).")
    p_cs.add_argument("--cell-width", type=int, default=960)
    p_cs.add_argument("--allow-larger", action="store_true", help="Override the max-4-slides-per-sheet guard.")
    p_cs.add_argument("--output", required=True, help="Output JSON index path.")
    p_cs.set_defaults(func=cmd_contact_sheet)

    return parser


def main(argv: Optional[List[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
