import cv2
import numpy as np


def egim_duzelt(img):
    """OpenCV ile hafif yamuk çekilmiş belgelerin eğimini otomatik düzeltir."""
    gray = (
        cv2.cvtColor(img, cv2.COLOR_BGR2GRAY) if len(img.shape) == 3 else img
    )
    thresh = cv2.threshold(
        gray, 0, 255, cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )[1]
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (25, 3))
    dilated = cv2.dilate(thresh, kernel, iterations=1)

    coords = np.column_stack(np.where(dilated > 0))
    if len(coords) < 100:
        return img

    angle = cv2.minAreaRect(coords)[-1]
    if angle < -45:
        angle = -(90 + angle)
    else:
        angle = -angle

    if 0.4 < abs(angle) < 15.0:
        h, w = img.shape[:2]
        center = (w // 2, h // 2)
        M = cv2.getRotationMatrix2D(center, angle, 1.0)
        bg_color = (255, 255, 255) if len(img.shape) == 3 else 255
        img = cv2.warpAffine(
            img,
            M,
            (w, h),
            flags=cv2.INTER_CUBIC,
            borderMode=cv2.BORDER_CONSTANT,
            borderValue=bg_color,
        )
    return img


def kutulari_tabloya_donustur(dosya_adi, boxes, txts, scores):
    """2D koordinat analizi ile metinleri gerçek satır ve yan yana sütunlara ayırır."""
    ogeler = []
    for box, text, score in zip(boxes, txts, scores):
        x_min = float(np.min(box[:, 0]))
        x_max = float(np.max(box[:, 0]))
        y_min = float(np.min(box[:, 1]))
        y_max = float(np.max(box[:, 1]))
        y_center = (y_min + y_max) / 2.0
        height = max(10.0, y_max - y_min)
        ogeler.append({
            "x_min": x_min,
            "x_max": x_max,
            "y_center": y_center,
            "height": height,
            "text": text.strip(),
            "score": float(score),
        })

    ogeler.sort(key=lambda item: item["y_center"])

    satirlar = []
    for oge in ogeler:
        yerlesti = False
        for satir in satirlar:
            ort_y = sum(x["y_center"] for x in satir) / len(satir)
            ort_h = sum(x["height"] for x in satir) / len(satir)
            tolerans = max(16.0, ort_h * 0.65)
            if abs(oge["y_center"] - ort_y) <= tolerans:
                satir.append(oge)
                yerlesti = True
                break
        if not yerlesti:
            satirlar.append([oge])

    temiz_satirlar = []
    for satir in satirlar:
        satir.sort(key=lambda item: item["x_min"])
        birlesik = []
        for oge in satir:
            if birlesik and (oge["x_min"] - birlesik[-1]["x_max"]) < 12:
                birlesik[-1]["text"] += " " + oge["text"]
                birlesik[-1]["x_max"] = oge["x_max"]
            else:
                birlesik.append(oge)
        temiz_satirlar.append(birlesik)

    tum_x = sorted([oge["x_min"] for satir in temiz_satirlar for oge in satir])
    sutun_merkezleri = []
    for x in tum_x:
        if not sutun_merkezleri or abs(x - sutun_merkezleri[-1]) > 55:
            sutun_merkezleri.append(x)
        else:
            sutun_merkezleri[-1] = (sutun_merkezleri[-1] + x) / 2.0

    tablo_satirlari = []
    for satir in temiz_satirlar:
        satir_sozluk = {"File_Name": dosya_adi}
        for i in range(len(sutun_merkezleri)):
            satir_sozluk[f"Column_{i+1}"] = ""

        for oge in satir:
            en_yakin_idx = int(
                np.argmin([abs(oge["x_min"] - sx) for sx in sutun_merkezleri])
            )
            anahtar = f"Column_{en_yakin_idx+1}"
            if satir_sozluk[anahtar]:
                satir_sozluk[anahtar] += " | " + oge["text"]
            else:
                satir_sozluk[anahtar] = oge["text"]
        tablo_satirlari.append(satir_sozluk)
    return tablo_satirlari


def goruntu_on_isleme(dosya_yolu, belge_idx, perf_idx, deskew_aktif):
    img_array = np.fromfile(dosya_yolu, np.uint8)
    img = cv2.imdecode(img_array, cv2.IMREAD_COLOR)
    if img is None:
        return None

    max_boyut = [1024, 1600, 2400][perf_idx]
    h, w = img.shape[:2]
    if max(h, w) > max_boyut:
        oran = max_boyut / float(max(h, w))
        img = cv2.resize(
            img, (int(w * oran), int(h * oran)), interpolation=cv2.INTER_AREA
        )

    img = cv2.copyMakeBorder(
        img, 25, 25, 25, 25, cv2.BORDER_CONSTANT, value=(255, 255, 255)
    )

    if deskew_aktif:
        img = egim_duzelt(img)

    if belge_idx == 2:
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
        img = clahe.apply(gray)
    elif belge_idx == 3:
        kernel = np.array([[0, -1, 0], [-1, 5, -1], [0, -1, 0]])
        img = cv2.filter2D(img, -1, kernel)
    return img
