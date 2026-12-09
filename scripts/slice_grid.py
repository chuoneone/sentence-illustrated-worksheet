# -*- coding: utf-8 -*-
"""
將 6~8 格無文字網格大圖自動裁切為獨立單圖（預設輸出 1152x864 4:3 PNG）。
依序由左至右、由上至下編號：{start_index:02d}.png ...
"""
import argparse
import os
from PIL import Image


def is_white_line(pixels, length, threshold=246, min_ratio=0.98):
    """判斷一整列/欄像素是否幾乎為純白隔線（保護米白宣紙底色）。"""
    white_count = 0
    for r, g, b in pixels:
        if r >= threshold and g >= threshold and b >= threshold:
            white_count += 1
    return (white_count / max(length, 1)) >= min_ratio


def auto_trim_white_borders(im, max_pct=0.08, threshold=246):
    """裁掉四周殘留的純白隔線，最多不超過邊長的 max_pct。"""
    w, h = im.size
    px = im.load()
    max_x = int(w * max_pct)
    max_y = int(h * max_pct)

    top = 0
    while top < max_y and top < h - 1:
        row_pixels = (px[x, top] for x in range(w))
        if is_white_line(row_pixels, w, threshold=threshold):
            top += 1
        else:
            break

    bottom = h - 1
    while (h - 1 - bottom) < max_y and bottom > top + 10:
        row_pixels = (px[x, bottom] for x in range(w))
        if is_white_line(row_pixels, w, threshold=threshold):
            bottom -= 1
        else:
            break

    left = 0
    while left < max_x and left < w - 1:
        col_pixels = (px[left, y] for y in range(top, bottom + 1))
        if is_white_line(col_pixels, bottom - top + 1, threshold=threshold):
            left += 1
        else:
            break

    right = w - 1
    while (w - 1 - right) < max_x and right > left + 10:
        col_pixels = (px[right, y] for y in range(top, bottom + 1))
        if is_white_line(col_pixels, bottom - top + 1, threshold=threshold):
            right -= 1
        else:
            break

    return im.crop((left, top, right + 1, bottom + 1))


def fit_aspect_and_resize(im, target_w, target_h):
    """中心等比裁切至目標長寬比並以 LANCZOS 縮放。"""
    w, h = im.size
    target_ratio = target_w / float(target_h)
    cur_ratio = w / float(h)
    if cur_ratio > target_ratio:
        new_w = int(round(h * target_ratio))
        left = (w - new_w) // 2
        im = im.crop((left, 0, left + new_w, h))
    elif cur_ratio < target_ratio:
        new_h = int(round(w / target_ratio))
        top = (h - new_h) // 2
        im = im.crop((0, top, w, top + new_h))
    return im.resize((target_w, target_h), Image.Resampling.LANCZOS)


def slice_grid(
    input_path,
    out_dir,
    rows,
    cols,
    start_index=1,
    count=None,
    inset_pct=0.025,
    auto_trim=True,
    width=1152,
    height=864,
):
    os.makedirs(out_dir, exist_ok=True)
    im = Image.open(input_path).convert("RGB")
    total_w, total_h = im.size

    total_cells = rows * cols
    limit = total_cells if count is None else min(count, total_cells)

    cell_w = total_w / float(cols)
    cell_h = total_h / float(rows)

    outputs = []
    idx = 0
    for r in range(rows):
        for c in range(cols):
            if idx >= limit:
                break
            x0 = int(round(c * cell_w + cell_w * inset_pct))
            y0 = int(round(r * cell_h + cell_h * inset_pct))
            x1 = int(round((c + 1) * cell_w - cell_w * inset_pct))
            y1 = int(round((r + 1) * cell_h - cell_h * inset_pct))

            tile = im.crop((max(0, x0), max(0, y0), min(total_w, x1), min(total_h, y1)))
            if auto_trim:
                tile = auto_trim_white_borders(tile)
            tile = fit_aspect_and_resize(tile, width, height)

            out_num = start_index + idx
            out_path = os.path.join(out_dir, f"{out_num:02d}.png")
            tile.save(out_path, "PNG")
            outputs.append(out_path)
            print(f"[{out_num:02d}] {out_path} ({tile.size[0]}x{tile.size[1]})")
            idx += 1

    return outputs


def main():
    parser = argparse.ArgumentParser(description="裁切 6~8 格多格連環大圖為獨立 4:3 PNG 單圖")
    parser.add_argument("--input", required=True, help="多格大圖檔案路徑")
    parser.add_argument("--out-dir", required=True, help="輸出單圖資料夾")
    parser.add_argument("--rows", type=int, required=True, help="列數（例如 2）")
    parser.add_argument("--cols", type=int, required=True, help="欄數（例如 3 或 4）")
    parser.add_argument("--start-index", type=int, default=1, help="起始檔名編號（預設 1 -> 01.png）")
    parser.add_argument("--count", type=int, default=None, help="實際輸出格數（預設 rows*cols）")
    parser.add_argument("--inset-pct", type=float, default=0.025, help="每格四邊內縮比例（預設 0.025）")
    parser.add_argument("--no-auto-trim", action="store_true", help="關閉自動去純白隔線")
    parser.add_argument("--width", type=int, default=1152, help="輸出寬度（預設 1152）")
    parser.add_argument("--height", type=int, default=864, help="輸出高度（預設 864）")
    args = parser.parse_args()

    slice_grid(
        input_path=args.input,
        out_dir=args.out_dir,
        rows=args.rows,
        cols=args.cols,
        start_index=args.start_index,
        count=args.count,
        inset_pct=args.inset_pct,
        auto_trim=not args.no_auto_trim,
        width=args.width,
        height=args.height,
    )


if __name__ == "__main__":
    main()
