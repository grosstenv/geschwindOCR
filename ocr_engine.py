import cv2
import numpy as np


TEMPLATE_COUNT = 5
PERF_LEVELS = (1024, 1600, 2400)


def deskew_image(img):
    if img is None or img.size == 0:
        return img
    gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY) if len(img.shape) == 3 else img
    thresh = cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU)[1]
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (25, 3))
    dilated = cv2.dilate(thresh, kernel, iterations=1)

    coords = np.column_stack(np.where(dilated > 0))
    if len(coords) < 100:
        return img

    angle = cv2.minAreaRect(coords)[-1]
    angle = -(90 + angle) if angle < -45 else -angle

    if 0.4 < abs(angle) < 15.0:
        h, w = img.shape[:2]
        matrix = cv2.getRotationMatrix2D((w // 2, h // 2), angle, 1.0)
        bg_color = (255, 255, 255) if len(img.shape) == 3 else 255
        img = cv2.warpAffine(
            img, matrix, (w, h), flags=cv2.INTER_CUBIC,
            borderMode=cv2.BORDER_CONSTANT, borderValue=bg_color
        )
    return img


def preprocess_image(file_path, template_idx, perf_idx, deskew_enabled):
    try:
        img_array = np.fromfile(file_path, dtype=np.uint8)
    except (OSError, TypeError, ValueError):
        return None
    if img_array.size == 0:
        return None
    img = cv2.imdecode(img_array, cv2.IMREAD_COLOR)
    if img is None:
        return None

    if template_idx not in range(TEMPLATE_COUNT):
        template_idx = 0
    if perf_idx not in range(len(PERF_LEVELS)):
        perf_idx = 1

    max_dim = PERF_LEVELS[perf_idx]
    h, w = img.shape[:2]
    if max(h, w) > max_dim:
        scale = max_dim / float(max(h, w))
        img = cv2.resize(img, (int(w * scale), int(h * scale)), interpolation=cv2.INTER_AREA)

    img = cv2.copyMakeBorder(img, 25, 25, 25, 25, cv2.BORDER_CONSTANT, value=(255, 255, 255))

    if deskew_enabled and template_idx != 4:
        img = deskew_image(img)

    if template_idx == 2:
        denoised = cv2.bilateralFilter(img, 5, 50, 50)
        gray = cv2.cvtColor(denoised, cv2.COLOR_BGR2GRAY)
        clahe = cv2.createCLAHE(clipLimit=2.5, tileGridSize=(8, 8))
        img = clahe.apply(gray)
    elif template_idx == 3:
        uh, uw = img.shape[:2]
        if max(uh, uw) < 2200:
            img = cv2.resize(img, (uw * 2, uh * 2), interpolation=cv2.INTER_CUBIC)
        kernel = np.array([[0, -1, 0], [-1, 5, -1], [0, -1, 0]])
        img = cv2.filter2D(img, -1, kernel)

    return img


def _cluster_lines(boxes, txts, scores):
    items = []
    for box, text, score in zip(boxes, txts, scores):
        text = str(text).strip() if text is not None else ""
        if not text:
            continue
        box = np.asarray(box, dtype=float)
        x_min, x_max = float(np.min(box[:, 0])), float(np.max(box[:, 0]))
        y_min, y_max = float(np.min(box[:, 1])), float(np.max(box[:, 1]))
        items.append({
            "x_min": x_min,
            "x_max": x_max,
            "y_center": (y_min + y_max) / 2.0,
            "height": max(10.0, y_max - y_min),
            "text": text,
            "score": float(score),
            "count": 1,
        })

    if not items:
        return []

    merge_gap = max(12.0, float(np.median([item["height"] for item in items])) * 0.6)

    items.sort(key=lambda item: (item["y_center"], item["x_min"]))
    lines = []
    for item in items:
        placed = False
        for line in lines:
            avg_y = sum(x["y_center"] for x in line) / len(line)
            avg_h = sum(x["height"] for x in line) / len(line)
            if abs(item["y_center"] - avg_y) <= max(14.0, avg_h * 0.65):
                line.append(item)
                placed = True
                break
        if not placed:
            lines.append([item])

    merged_lines = []
    for line in lines:
        line.sort(key=lambda item: item["x_min"])
        merged = []
        for item in line:
            if merged and (item["x_min"] - merged[-1]["x_max"]) < merge_gap:
                previous = merged[-1]
                previous["text"] += " " + item["text"]
                previous["x_max"] = max(previous["x_max"], item["x_max"])
                previous["score"] = (
                    previous["score"] * previous["count"] + item["score"]
                ) / (previous["count"] + 1)
                previous["count"] += 1
            else:
                merged.append(item)
        merged_lines.append(merged)
    return merged_lines


DEFAULT_COLS = {
    "file": "File_Name", "col": "Column", "line": "Line_No",
    "text": "Extracted_Text", "conf": "Confidence",
    "desc": "Description", "det": "Details", "amt": "Amount",
}


def boxes_to_table(file_name, boxes, txts, scores, template_idx=0, col_names=None):
    c = dict(DEFAULT_COLS)
    if col_names:
        c.update(col_names)
    merged_lines = _cluster_lines(boxes, txts, scores)
    if not merged_lines:
        return []

    if template_idx in (1, 4):
        return [
            {
                c["file"]: file_name,
                c["line"]: line_no,
                c["text"]: " ".join(item["text"] for item in line),
                c["conf"]: round(sum(item["score"] for item in line) / len(line), 4),
            }
            for line_no, line in enumerate(merged_lines, start=1)
        ]

    if template_idx == 2:
        rows = []
        for line in merged_lines:
            if len(line) == 1:
                rows.append({c["file"]: file_name, c["desc"]: line[0]["text"], c["det"]: "", c["amt"]: ""})
            elif len(line) == 2:
                rows.append({c["file"]: file_name, c["desc"]: line[0]["text"], c["det"]: "", c["amt"]: line[1]["text"]})
            else:
                rows.append({
                    c["file"]: file_name,
                    c["desc"]: line[0]["text"],
                    c["det"]: " | ".join(x["text"] for x in line[1:-1]),
                    c["amt"]: line[-1]["text"],
                })
        return rows

    all_items = [item for line in merged_lines for item in line]
    all_x = sorted(item["x_min"] for item in all_items)
    median_height = float(np.median([item["height"] for item in all_items]))
    col_tolerance = max(50.0, median_height * 1.5)
    col_centers = []
    for x in all_x:
        if not col_centers or abs(x - col_centers[-1]) > col_tolerance:
            col_centers.append(x)
        else:
            col_centers[-1] = (col_centers[-1] + x) / 2.0

    table_rows = []
    for line in merged_lines:
        row_dict = {c["file"]: file_name}
        for i in range(len(col_centers)):
            row_dict[f"{c['col']}_{i+1}"] = ""
        for item in line:
            nearest_idx = int(np.argmin([abs(item["x_min"] - cx) for cx in col_centers]))
            key = f"{c['col']}_{nearest_idx+1}"
            row_dict[key] = (row_dict[key] + " | " + item["text"]) if row_dict[key] else item["text"]
        table_rows.append(row_dict)
    return table_rows
