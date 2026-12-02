# -*- coding: utf-8 -*-
"""
页面数据清洗与图像预处理模块
包含 PDF 底部页码覆盖和图像垂直白边裁切
"""
import io
import re
import numpy as np
from PIL import Image
import pymupdf


_PAGE_NUMBER_RE = re.compile(
    r"^(?:[-—~·•_\s]*\d{1,4}[-—~·•_\s]*|"
    r"第\s*\d{1,4}\s*页(?:\s*/?\s*共\s*\d{1,4}\s*页)?|"
    r"\d{1,4}\s*/\s*\d{1,4}|"
    r"[pP]\.?\s*\d{1,4})$"
)


class PdfPageSanitizer:
    """PDF 页面数据清洗与图像预处理工具"""
    
    @staticmethod
    def erase_footer_page_number(page: pymupdf.Page, page_index: int):
        """小范围定位并清除 PDF 页面底部的旧页码，避免误伤证书边框、条码或旋转页面正文"""
        rect = page.rect
        if rect.width <= 0 or rect.height <= 0:
            return
        derot = page.derotation_matrix
        footer_top = max(0.0, rect.height - 55.0)
        footer_zone = pymupdf.Rect(0, footer_top, rect.width, rect.height)

        # 1. 有可提取文本的页面：仅精准覆盖底部匹配页码特征的短文本块
        blocks = page.get_text("blocks")
        if blocks:
            for b in blocks:
                if len(b) < 5:
                    continue
                bx0, by0, bx1, by1, btext = b[0], b[1], b[2], b[3], str(b[4])
                if by0 < footer_top - 5:
                    continue
                # 仅处理位于底部边缘区域且文本符合页码格式的块
                compact = re.sub(r"\s+", " ", btext).strip()
                if compact and _PAGE_NUMBER_RE.match(compact):
                    target = pymupdf.Rect(bx0 - 3, by0 - 2, bx1 + 3, by1 + 2) & footer_zone
                    if not target.is_empty:
                        page.draw_rect(target * derot, color=None, fill=(1, 1, 1), overlay=True)
            return

        # 2. 纯扫描/无文本层的页面：单页证书/封底不擦除；多页文档仅在底部白边居中位置发现孤立小页码时小范围覆盖
        if page.parent is not None and len(page.parent) <= 1:
            return

        pix = page.get_pixmap(dpi=72, alpha=False)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples).convert("L")
        arr = np.array(img)
        h, w = arr.shape
        strip_h = min(50, max(20, int(round(45 * h / max(1.0, rect.height)))))
        strip = arr[h - strip_h : h, :]
        # 若底部背景不是纯白留白（例如整版彩底证书或教材封面），直接保留原图
        if float((strip > 235).mean()) < 0.90:
            return

        dark = strip < 200
        col_has_ink = dark.any(axis=0)
        xs = np.where(col_has_ink)[0]
        if len(xs) == 0:
            return
        x_min, x_max = int(xs[0]), int(xs[-1])
        ink_width_ratio = (x_max - x_min + 1) / max(1, w)
        center_x = (x_min + x_max) / 2.0
        # 仅当墨迹集中在底部水平居中窄区域（宽度 < 22%）且两侧有明显白边时视为旧页码
        if ink_width_ratio < 0.22 and 0.30 * w <= center_x <= 0.70 * w:
            ys = np.where(dark[:, x_min : x_max + 1].any(axis=1))[0]
            y_min, y_max = int(ys[0]), int(ys[-1])
            scale_x = rect.width / max(1, w)
            scale_y = rect.height / max(1, h)
            pt_rect = pymupdf.Rect(
                max(0.0, (x_min - 4) * scale_x),
                max(0.0, (h - strip_h + y_min - 3) * scale_y),
                min(rect.width, (x_max + 5) * scale_x),
                min(rect.height, (h - strip_h + y_max + 4) * scale_y),
            )
            if not pt_rect.is_empty:
                page.draw_rect(pt_rect * derot, color=None, fill=(1, 1, 1), overlay=True)

    @staticmethod
    def crop_vertical_whitespace(img: Image.Image, threshold: int = 248) -> Image.Image:
        """
        裁切 PDF 渲染页面四周多余的纯白空白边距，防止扫描页或宽页因内置白边过多
        导致正文在成册版心中被过度缩小或留白失衡。
        """
        gray = img.convert("L")
        arr = np.array(gray)
        h, w = arr.shape
        if h <= 0 or w <= 0:
            return img

        dark = arr < threshold
        # 容忍 1px 孤立扫描噪点，避免单颗噪点阻断裁边
        min_row_px = max(2, int(w * 0.002)) if w >= 100 else 1
        non_white_rows = np.where(dark.sum(axis=1) >= min_row_px)[0]
        if len(non_white_rows) == 0:
            return img

        pad = 10
        top = max(0, int(non_white_rows[0]) - pad)
        bottom = min(h, int(non_white_rows[-1]) + 1 + pad)

        left, right = 0, w
        sub_dark = dark[top:bottom, :]
        min_col_px = max(2, int((bottom - top) * 0.002)) if (bottom - top) >= 100 else 1
        non_white_cols = np.where(sub_dark.sum(axis=0) >= min_col_px)[0]
        if len(non_white_cols) > 0:
            c0 = int(non_white_cols[0])
            c1 = int(non_white_cols[-1]) + 1
            # 仅当有效内容具备一定纵向与横向体量时裁切左右白边，避免极短尾页（2行字）被异常放大
            if (bottom - top) >= 0.25 * h and (c1 - c0) >= 0.30 * w:
                left = max(0, c0 - pad)
                right = min(w, c1 + pad)

        return img.crop((left, top, right, bottom))
