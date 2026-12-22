#!/usr/bin/env python3
"""生成したPPTXのレイアウトを機械検査する。

使い方: python3 check_layout.py deck.pptx [--forbid forbid.txt]
検査: スライド外へのはみ出し / 空のテキストボックス / 文字あふれの見積もり /
      伏せ字・プレースホルダーの残り / 禁止語（顧客名・社内語など）
終了コード: エラーがあれば1、警告のみなら0。
"""
import glob
import math
import os
import re
import sys

from pptx import Presentation
from pptx.util import Emu

PLACEHOLDER = re.compile(r"(Text \d+|ラベル ?\d+|パーツ\d+|Lorem|TODO|XXX|◯◯|○○|画像挿入予定)")


_FONT_CACHE = {}


def _font(size_pt, bold=False):
    """実フォントがあればPillowで測る。無ければNone（従来見積もりへ戻す）。"""
    key = (round(size_pt * 4), bold)
    if key in _FONT_CACHE:
        return _FONT_CACHE[key]
    try:
        from PIL import ImageFont
    except ImportError:
        _FONT_CACHE[key] = None
        return None
    patterns = [
        "/usr/share/fonts/**/NotoSansCJK-Bold.ttc" if bold else
        "/usr/share/fonts/**/NotoSansCJK-Regular.ttc",
        "/usr/share/fonts/**/NotoSansJP*.otf",
        "/System/Library/Fonts/ヒラギノ角ゴシック W6.ttc" if bold else
        "/System/Library/Fonts/ヒラギノ角ゴシック W3.ttc",
        "C:/Windows/Fonts/YuGothB.ttc" if bold else "C:/Windows/Fonts/YuGothM.ttc",
        "C:/Windows/Fonts/meiryob.ttc" if bold else "C:/Windows/Fonts/meiryo.ttc",
    ]
    font = None
    for pattern in patterns:
        for path in glob.glob(pattern, recursive=True):
            try:
                # TTCは日本語面を選ぶ。失敗したら先頭面で測る。
                font = ImageFont.truetype(path, size=max(8, int(size_pt * 4)), index=0)
                break
            except Exception:
                continue
        if font:
            break
    _FONT_CACHE[key] = font
    return font


def est_lines(text, width_in, size_pt, bold=False):
    """実フォント幅（あれば）または全角換算で折り返し行数を見積もる。"""
    if not text:
        return 0
    font = _font(size_pt, bold)
    if font:
        max_px = max(width_in * 72 * 4, 1)
        lines = 0
        for para in text.split("\n"):
            if not para:
                lines += 1
                continue
            current = ""
            count = 1
            for char in para:
                trial = current + char
                if current and font.getlength(trial) > max_px:
                    count += 1
                    current = char
                else:
                    current = trial
            lines += count
        return lines
    char_w = size_pt / 72  # 全角1文字の幅（inch）
    per_line = max(int(width_in / char_w), 1)
    lines = 0
    for para in text.split("\n"):
        w = sum(1.0 if ord(c) > 0x2E7F else 0.55 for c in para)
        lines += max(1, math.ceil(w / per_line))
    return lines


def last_line_chars(text, width_in, size_pt, bold=False):
    """段落ごとに折り返した最終行の文字数の最小値（泣き別れ検出用）。折り返しがなければ None。"""
    font = _font(size_pt, bold)
    limit = width_in * 72 * 4 if font else width_in / (size_pt / 72)
    tails = []
    for para in text.split("\n"):
        cur, wrapped = "", False
        for char in para:
            w = font.getlength(cur + char) if font else sum(1.0 if ord(c) > 0x2E7F else 0.55 for c in cur + char)
            if cur and w > limit:
                wrapped, cur = True, char
            else:
                cur += char
        if wrapped:
            tails.append(len(cur))
    return min(tails) if tails else None


def check(path, forbid=()):
    prs = Presentation(path)
    W, H = prs.slide_width / 914400, prs.slide_height / 914400
    errors, warnings = [], []
    for idx, slide in enumerate(prs.slides, start=1):
        texts = []
        for shape in slide.shapes:
            x, y = shape.left / 914400, shape.top / 914400
            w, h = shape.width / 914400, shape.height / 914400
            if x < -0.05 or y < -0.05 or x + w > W + 0.05 or y + h > H + 0.05:
                warnings.append(f"p.{idx} 図形がスライド外にはみ出している"
                                f"（x={x:.1f} y={y:.1f} w={w:.1f} h={h:.1f}）")
            if not shape.has_text_frame:
                continue
            text = shape.text_frame.text.strip()
            if not text:
                # 塗りのある図形はデザイン要素なので対象外
                has_fill = shape.fill is not None and shape.fill.type is not None
                if not has_fill and w > 0.6 and h > 0.3:
                    warnings.append(f"p.{idx} 空のテキストボックスがある（{w:.1f}×{h:.1f}in）")
                continue
            texts.append(text)
            if PLACEHOLDER.search(text):
                errors.append(f"p.{idx} 伏せ字・仮置きが残っている「{text[:30]}」")
            for word in forbid:
                if word and word in text:
                    errors.append(f"p.{idx} 禁止語「{word}」が含まれている")
            # 文字あふれの見積もり（最大フォントサイズで計算）
            sizes = [r.font.size.pt for p in shape.text_frame.paragraphs
                     for r in p.runs if r.font.size]
            if sizes:
                size = max(sizes)
                bold = any(r.font.bold for p in shape.text_frame.paragraphs for r in p.runs)
                need = est_lines(text, w - 0.15, size, bold) * size * 1.25 / 72
                if need > h + 0.12:
                    cut = max(1, int(len(text) * (1 - h / need)))
                    warnings.append(f"p.{idx} 文字が枠からあふれる見込み"
                                    f"「{text[:24]}…」必要{need:.1f}in / 枠{h:.1f}in"
                                    f"（約{cut}字削るか分割する）")
                # タイトル級の文字で、折り返した最終行が3字以下（泣き別れ）なら警告（RULES.md N.2.13）
                # 本文級（14pt以上）は最終行2字以下、タイトル級（20pt以上）は3字以下を泣き別れとする
                if size >= 14:
                    tail = last_line_chars(text, w - 0.15, size, bold)
                    if tail is not None and tail <= (3 if size >= 20 else 2):
                        warnings.append(f"p.{idx} 折り返しの最終行が{tail}字だけ（泣き別れ）"
                                        f"「{text[:24]}…」。意味の切れ目で改行するか短くする")
                # 注・出所・ページ番号らしい小さい文字は許す。本文級の長文だけ警告。
                if min(sizes) < 10 and len(text) >= 24:
                    warnings.append(f"p.{idx} 本文級の文字が{min(sizes):g}ptまで小さい"
                                    f"「{text[:24]}…」。削るか分割する")
        if not texts:
            warnings.append(f"p.{idx} 文字のないスライド")
        # 版面充填率（RULES.md K.13・N.5.13）。見出し罫線のある本文スライドだけを見る。
        # ponytail: 図形全体の外接範囲で測る。片側のカラムだけ空く場合は検出できない
        if any(sh.height < 914400 * 0.05 and sh.width > 914400 * (W - 1.5) for sh in slide.shapes):
            top, bottom = 1.45, H - 0.85
            ends = [(sh.top + sh.height) / 914400 for sh in slide.shapes
                    if sh.top / 914400 >= top - 0.05 and (sh.top + sh.height) / 914400 <= bottom + 0.05]
            fill = (max(ends, default=top) - top) / (bottom - top)
            if fill < 0.70:
                warnings.append(f"p.{idx} 版面の充填率が{fill:.0%}（70%未満）。"
                                "情報を足すか、情報量に合う型に変える")
    return errors, warnings


def main():
    args = sys.argv[1:]
    if not args:
        raise SystemExit("使い方: python3 check_layout.py deck.pptx [--forbid forbid.txt]")
    forbid = []
    if "--forbid" in args:
        i = args.index("--forbid")
        forbid = [ln.strip() for ln in open(args[i + 1], encoding="utf-8")
                  if ln.strip() and not ln.startswith("#")]
        args = args[:i]
    errors, warnings = check(args[0], forbid)
    for e in errors:
        print(f"ERROR: {e}")
    for w in warnings:
        print(f"WARN: {w}")
    print(f"結果: エラー{len(errors)}件 / 警告{len(warnings)}件")
    sys.exit(1 if errors else 0)


if __name__ == "__main__":
    main()
