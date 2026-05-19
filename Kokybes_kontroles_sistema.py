from pypylon import pylon
import numpy as np
import cv2
import time
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment


WANT_WIDTH = 2048
WANT_HEIGHT = 1

CAMERA_OFFSET_X = 0
CAMERA_OFFSET_Y = 0


CONVEYOR_LEN_MM = 880.0
CONVEYOR_TIME_S = 6.85
SPEED_MM_S = CONVEYOR_LEN_MM / CONVEYOR_TIME_S


WANT_LINE_RATE = 1500.0
WANT_EXPOSURE_US = 0.8 * (1_000_000.0 / WANT_LINE_RATE)


FOV_WIDTH_MM = 160.0
X_MM_PER_PIXEL = FOV_WIDTH_MM / WANT_WIDTH

# Detection
BG_LINES = 300
DIFF_THRESH = 15
START_FRAC = 0.006
STOP_FRAC = 0.003
END_GAP_LINES = 300
MAX_OBJECT_LINES = 200000

# Detection ROI X
DETECT_X1 = 350
DETECT_X2 = 1600
DRAW_DETECTION_ROI = True

# Filtravimas bbox paieskai
MIN_COMPONENT_AREA = 2000
MIN_COMPONENT_WIDTH = 40
MIN_COMPONENT_HEIGHT = 80

# Preview
SHOW_PREVIEW = False
PREVIEW_HEIGHT = 600
PREVIEW_EVERY_N = 60


TARGET_LENGTH_CM = 8.50
TARGET_WIDTH_CM = 5.70

# Paklaida
LENGTH_TOL_CM = 0.10
WIDTH_TOL_CM = 0.10


# Defect Detection

USE_DEFECT_DETECTION = True

DEFECT_BLUR_KSIZE = 51
DEFECT_DIFF_THRESH = 20
MIN_DEFECT_AREA = 10
MAX_DEFECT_AREA = 500000

ROI_MARGIN_X = 20
ROI_MARGIN_Y = 8

SAVE_DEFECT_MASK = True
SAVE_ANNOTATED = True
SAVE_DEBUG_SUMMARY = True


GOOD_DIR = "tinkamas"
BAD_DIR = "netinkamas"
REPORT_FILE = "ataskaita.txt"
EXCEL_FILE = "ataskaita.xlsx"


LATEST_IMAGE_FILE = "latest_object.png"
LATEST_ANNOTATED_FILE = "latest_object_annotated.png"
LATEST_DEBUG_FILE = "latest_object_debug.png"

os.makedirs(GOOD_DIR, exist_ok=True)
os.makedirs(BAD_DIR, exist_ok=True)


all_results = []
total_objects = 0
good_objects = 0
bad_objects = 0
bad_length_count = 0
bad_width_count = 0
bad_defect_count = 0

# =========================
# NODEMAP HELPERS
# =========================
def get_node(nm, name: str):
    n = nm.GetNode(name)
    if n is None:
        raise RuntimeError(f"Node '{name}' not found")
    return n

def node_exists(nm, name: str) -> bool:
    try:
        return nm.GetNode(name) is not None
    except Exception:
        return False

def clamp(x, lo, hi):
    return max(lo, min(hi, x))

def set_first_existing_attr(camera, names, value):
    for n in names:
        try:
            getattr(camera, n).SetValue(value)
            return n, True
        except Exception:
            pass
    return None, False


# Excel

def save_excel_report(filename):
    wb = Workbook()

    header_fill = PatternFill(fill_type="solid", fgColor="1F1F1F")
    header_font = Font(color="FFFFFF", bold=True)
    bold_font = Font(bold=True)

    
    # 1 lapas
   
    ws1 = wb.active
    ws1.title = "Suvestine"

    ws1["A1"] = "OBJEKTU PATIKROS ATASKAITA"
    ws1["A1"].font = Font(bold=True, size=14)

    ws1["A3"] = "Sugeneruota"
    ws1["B3"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    ws1["A5"] = "BENDRA SUVESTINE"
    ws1["A5"].font = Font(bold=True, size=12)

    summary_rows = [
        ("Is viso objektu", total_objects),
        ("Tinkami objektai", good_objects),
        ("Netinkami objektai", bad_objects),
        ("Netinkami del ilgio", bad_length_count),
        ("Netinkami del plocio", bad_width_count),
        ("Netinkami del pavirsiaus defektu", bad_defect_count),
    ]

    row = 7
    for label, value in summary_rows:
        ws1[f"A{row}"] = label
        ws1[f"A{row}"].font = bold_font
        ws1[f"B{row}"] = value
        row += 1

  
    # 2 lapas
   
    ws2 = wb.create_sheet("Objektai")

    headers = ["Objekto ID", "Busena", "Ilgis (cm)", "Plotis (cm)", "Defektai", "Priezastis"]
    for col, header in enumerate(headers, start=1):
        cell = ws2.cell(row=1, column=col, value=header)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    for row_idx, r in enumerate(all_results, start=2):
        ws2.cell(row=row_idx, column=1, value=r["id"])
        ws2.cell(row=row_idx, column=2, value=r["status"])
        ws2.cell(row=row_idx, column=3, value=round(r["length_cm"], 2))
        ws2.cell(row=row_idx, column=4, value=round(r["width_cm"], 2))
        ws2.cell(row=row_idx, column=5, value=r["defect_count"])
        ws2.cell(row=row_idx, column=6, value=r["reason"])

   
    for ws in [ws1, ws2]:
        for col_cells in ws.columns:
            max_len = 0
            col_letter = col_cells[0].column_letter
            for cell in col_cells:
                try:
                    value = "" if cell.value is None else str(cell.value)
                    max_len = max(max_len, len(value))
                except Exception:
                    pass
            ws.column_dimensions[col_letter].width = max_len + 3

    wb.save(filename)


camera = pylon.InstantCamera(pylon.TlFactory.GetInstance().CreateFirstDevice())
camera.Open()
nm = camera.GetNodeMap()

# Mono8, ROI
try:
    if "Mono8" in list(camera.PixelFormat.Symbolics):
        camera.PixelFormat.SetValue("Mono8")
except Exception:
    pass

for k, v in [
    ("OffsetX", CAMERA_OFFSET_X),
    ("OffsetY", CAMERA_OFFSET_Y),
    ("Width", WANT_WIDTH),
    ("Height", WANT_HEIGHT),
]:
    try:
        getattr(camera, k).SetValue(v)
    except Exception:
        pass

try:
    WANT_WIDTH = int(camera.Width.GetValue())
except Exception:
    pass

try:
    WANT_HEIGHT = int(camera.Height.GetValue())
except Exception:
    pass

try:
    camera.TriggerMode.SetValue("Off")
except Exception:
    pass


X_MM_PER_PIXEL = FOV_WIDTH_MM / WANT_WIDTH

# ROI
DETECT_X1 = clamp(int(DETECT_X1), 0, WANT_WIDTH - 1)
DETECT_X2 = clamp(int(DETECT_X2), DETECT_X1 + 1, WANT_WIDTH)
DETECT_WIDTH = DETECT_X2 - DETECT_X1

print(f"Camera ROI -> OffsetX={CAMERA_OFFSET_X}, OffsetY={CAMERA_OFFSET_Y}, Width={WANT_WIDTH}, Height={WANT_HEIGHT}")
print(f"Detection ROI X = {DETECT_X1}:{DETECT_X2} (width={DETECT_WIDTH})")


# Line rate

print("\n=== LINE RATE ===")
if node_exists(nm, "AcquisitionLineRateEnable"):
    try:
        get_node(nm, "AcquisitionLineRateEnable").SetValue(True)
        print("AcquisitionLineRateEnable: True")
    except Exception as e:
        print("AcquisitionLineRateEnable set failed:", e)

real_lr = None
if node_exists(nm, "AcquisitionLineRateAbs"):
    lr = get_node(nm, "AcquisitionLineRateAbs")
    lr_min, lr_max = lr.GetMin(), lr.GetMax()
    want_lr = clamp(float(WANT_LINE_RATE), lr_min, lr_max)
    lr.SetValue(want_lr)
    real_lr = float(lr.GetValue())
    print(f"AcquisitionLineRateAbs = {real_lr:.2f} (min/max {lr_min:.2f}..{lr_max:.2f})")
else:
    real_lr = WANT_LINE_RATE

if real_lr is None or real_lr <= 0:
    real_lr = WANT_LINE_RATE


# Exposure

max_exp_us = 1_000_000.0 / real_lr
safe_exp_us = 0.8 * max_exp_us
WANT_EXPOSURE_US = min(float(WANT_EXPOSURE_US), safe_exp_us)

print("\n=== EXPOSURE ===")
print(f"Setting Exposure = {WANT_EXPOSURE_US:.1f} us")

exp_node, ok = set_first_existing_attr(
    camera,
    ["ExposureTimeAbs", "ExposureTime", "ExposureTimeRaw"],
    float(WANT_EXPOSURE_US)
)
if ok:
    try:
        print("Exposure node:", exp_node, "=", float(getattr(camera, exp_node).GetValue()))
    except Exception:
        pass


# Grab

camera.MaxNumBuffer = 200
camera.StartGrabbing(pylon.GrabStrategy_OneByOne)

def grab_line_only():
    grab = camera.RetrieveResult(2000, pylon.TimeoutHandling_ThrowException)
    if not grab.GrabSucceeded():
        grab.Release()
        return None

    arr = grab.Array
    grab.Release()

    if arr.ndim == 2 and arr.shape[0] >= 1:
        return arr[0, :], arr

    flat = arr.reshape(-1)
    return flat[:WANT_WIDTH], arr


# Background

print("\n=== BACKGROUND CAPTURE ===")
print(f"Capture {BG_LINES} lines with EMPTY conveyor...")

bg_acc = np.zeros((WANT_WIDTH,), dtype=np.float64)
got = 0

while got < BG_LINES and camera.IsGrabbing():
    out = grab_line_only()
    if out is None:
        continue

    line, _ = out
    bg_acc += line
    got += 1

bg = (bg_acc / max(got, 1)).astype(np.uint8)
bg_i16 = bg.astype(np.int16)

# Detection thresholds
CHANGED_COUNT_START = max(1, int(START_FRAC * DETECT_WIDTH))
CHANGED_COUNT_STOP = max(1, int(STOP_FRAC * DETECT_WIDTH))



MM_PER_LINE = SPEED_MM_S / real_lr

print(f"\nSPEED_MM_S = {SPEED_MM_S:.3f} mm/s")
print(f"MM_PER_LINE = {MM_PER_LINE:.5f} mm/line (Y axis)")
print(f"X_MM_PER_PIXEL = {X_MM_PER_PIXEL:.5f} mm/pixel (X axis)  [FOV_WIDTH_MM={FOV_WIDTH_MM}mm]")
print(f"CHANGED_COUNT_START = {CHANGED_COUNT_START}")
print(f"CHANGED_COUNT_STOP  = {CHANGED_COUNT_STOP}")


def get_object_bbox(
    obj_img,
    bg_line,
    diff_thresh,
    x1=0,
    x2=None,
    min_area=0,
    min_width=0,
    min_height=0
):
   
    if obj_img is None or obj_img.size == 0:
        return None, None

    if x2 is None:
        x2 = obj_img.shape[1]

    x1 = clamp(int(x1), 0, obj_img.shape[1] - 1)
    x2 = clamp(int(x2), x1 + 1, obj_img.shape[1])

    obj_roi = obj_img[:, x1:x2]
    bg_roi = bg_line[x1:x2]

    diff_img = np.abs(obj_roi.astype(np.int16) - bg_roi.astype(np.int16)).astype(np.uint8)
    mask = (diff_img > diff_thresh).astype(np.uint8) * 255

    num_labels, labels, stats, _ = cv2.connectedComponentsWithStats(mask, connectivity=8)

    if num_labels <= 1:
        return None, mask

    best_bbox = None
    best_area = -1

    for label_id in range(1, num_labels):
        x = stats[label_id, cv2.CC_STAT_LEFT]
        y = stats[label_id, cv2.CC_STAT_TOP]
        w = stats[label_id, cv2.CC_STAT_WIDTH]
        h = stats[label_id, cv2.CC_STAT_HEIGHT]
        area = stats[label_id, cv2.CC_STAT_AREA]

        if area < min_area:
            continue
        if w < min_width:
            continue
        if h < min_height:
            continue

        if area > best_area:
            best_area = area
            best_bbox = (x + x1, y, w, h)

    return best_bbox, mask

def detect_surface_defects(roi_gray):
    
    roi_norm = cv2.normalize(roi_gray, None, 0, 255, cv2.NORM_MINMAX)

    # Tamsus regionai
    _, mask_dark = cv2.threshold(
        roi_norm,
        0,
        255,
        cv2.THRESH_BINARY_INV + cv2.THRESH_OTSU
    )

    # Lokalus anomalus skirtumai
    blur = cv2.GaussianBlur(roi_norm, (DEFECT_BLUR_KSIZE, DEFECT_BLUR_KSIZE), 0)
    diff_local = cv2.absdiff(roi_norm, blur)
    _, mask_local = cv2.threshold(diff_local, DEFECT_DIFF_THRESH, 255, cv2.THRESH_BINARY)

    defect_mask = cv2.bitwise_or(mask_dark, mask_local)

    kernel_open = np.ones((3, 3), np.uint8)
    kernel_close = np.ones((3, 3), np.uint8)

    defect_mask = cv2.morphologyEx(defect_mask, cv2.MORPH_OPEN, kernel_open)
    defect_mask = cv2.morphologyEx(defect_mask, cv2.MORPH_CLOSE, kernel_close)

    num_labels, labels, stats, centroids = cv2.connectedComponentsWithStats(defect_mask, connectivity=8)

    defects = []
    roi_h, roi_w = roi_gray.shape

    for i in range(1, num_labels):
        area = stats[i, cv2.CC_STAT_AREA]

        if area < MIN_DEFECT_AREA:
            continue
        if area > MAX_DEFECT_AREA:
            continue

        x = stats[i, cv2.CC_STAT_LEFT]
        y = stats[i, cv2.CC_STAT_TOP]
        w = stats[i, cv2.CC_STAT_WIDTH]
        h = stats[i, cv2.CC_STAT_HEIGHT]

       
        if x <= 0 or y <= 0 or (x + w) >= roi_w or (y + h) >= roi_h:
            continue

        defects.append({
            "x": int(x),
            "y": int(y),
            "w": int(w),
            "h": int(h),
            "area": int(area),
        })

    return defect_mask, defects

def evaluate_object(length_cm, width_cm, defect_count):
    
    length_ok = abs(length_cm - TARGET_LENGTH_CM) <= LENGTH_TOL_CM
    width_ok = abs(width_cm - TARGET_WIDTH_CM) <= WIDTH_TOL_CM
    defects_ok = defect_count == 0

    reasons = []

    if not length_ok:
        reasons.append("Ilgis blogas")
    if not width_ok:
        reasons.append("Plotis blogas")
    if not defects_ok:
        reasons.append("Pavirsiaus defektai")

    is_good = length_ok and width_ok and defects_ok
    status_text = "Tinkamas" if is_good else "Netinkamas"
    reason_text = "-" if is_good else ", ".join(reasons)

    return is_good, status_text, reason_text, length_ok, width_ok, defects_ok


# RUN

print("\n=== RUN ===")
print("q = quit")

object_active = False
object_buf = bytearray()
gap = 0
obj_lines = 0
obj_id = 1

t0 = time.time()
cnt = 0
preview_tick = 0
changed_count = 0

try:
    while camera.IsGrabbing():
        out = grab_line_only()
        if out is None:
            continue

        line, block = out

        # Aptikimas ROI

        line_roi_i16 = line[DETECT_X1:DETECT_X2].astype(np.int16, copy=False)
        bg_roi_i16 = bg_i16[DETECT_X1:DETECT_X2]
        diff = np.abs(line_roi_i16 - bg_roi_i16)
        changed_count = int(np.count_nonzero(diff > DIFF_THRESH))

        if not object_active:
            present = changed_count >= CHANGED_COUNT_START
        else:
            present = changed_count >= CHANGED_COUNT_STOP

        if not object_active:
            if present:
                object_active = True
                object_buf = bytearray()
                object_buf += line.tobytes()
                obj_lines = 1
                gap = 0
        else:
            object_buf += line.tobytes()
            obj_lines += 1

            if present:
                gap = 0
            else:
                gap += 1

            if gap >= END_GAP_LINES or obj_lines >= MAX_OBJECT_LINES:
               
                if gap > 0:
                    cut_bytes = gap * WANT_WIDTH
                    if cut_bytes < len(object_buf):
                        object_buf = object_buf[:-cut_bytes]
                        obj_lines -= gap

                if obj_lines > 0:
                    
                    obj_img = np.frombuffer(object_buf, dtype=np.uint8).reshape(-1, WANT_WIDTH)

                    
                    obj_len_mm = obj_lines * MM_PER_LINE
                    obj_len_cm = obj_len_mm / 10.0

                    
                    bbox, obj_mask = get_object_bbox(
                        obj_img,
                        bg,
                        DIFF_THRESH,
                        x1=DETECT_X1,
                        x2=DETECT_X2,
                        min_area=MIN_COMPONENT_AREA,
                        min_width=MIN_COMPONENT_WIDTH,
                        min_height=MIN_COMPONENT_HEIGHT
                    )

                    width_px = 0
                    width_mm = 0.0
                    width_cm = 0.0
                    defect_count = 0
                    defects = []
                    defect_mask = None
                    rx1 = ry1 = rx2 = ry2 = 0

                    if bbox is not None:
                        x, y, w, h = bbox
                        width_px = int(w)
                        width_mm = width_px * X_MM_PER_PIXEL
                        width_cm = width_mm / 10.0

                        if USE_DEFECT_DETECTION:
                            rx1 = x + ROI_MARGIN_X
                            ry1 = y + ROI_MARGIN_Y
                            rx2 = x + w - ROI_MARGIN_X
                            ry2 = y + h - ROI_MARGIN_Y

                            if rx2 > rx1 and ry2 > ry1:
                                roi = obj_img[ry1:ry2, rx1:rx2]
                                defect_mask, defects = detect_surface_defects(roi)
                                defect_count = len(defects)

                    
                    is_good, status_text, reason_text, length_ok, width_ok, defects_ok = evaluate_object(
                        obj_len_cm,
                        width_cm,
                        defect_count
                    )

                    output_dir = GOOD_DIR if is_good else BAD_DIR

                    
                    total_objects += 1

                    if is_good:
                        good_objects += 1
                    else:
                        bad_objects += 1

                        if not length_ok:
                            bad_length_count += 1
                        if not width_ok:
                            bad_width_count += 1
                        if not defects_ok:
                            bad_defect_count += 1

                    # Image
                    obj_norm = cv2.normalize(obj_img, None, 0, 255, cv2.NORM_MINMAX)
                    clahe = cv2.createCLAHE(clipLimit=2.0, tileGridSize=(8, 8))
                    obj_enhanced = clahe.apply(obj_norm)

                    
                    fname = os.path.join(output_dir, f"object_{obj_id:03d}.png")
                    cv2.imwrite(fname, obj_enhanced)

                    
                    cv2.imwrite(LATEST_IMAGE_FILE, obj_enhanced)

                    # Defektu kauke
                    if SAVE_DEFECT_MASK and defect_count > 0 and defect_mask is not None:
                        defect_mask_name = os.path.join(output_dir, f"object_{obj_id:03d}_defect_mask.png")
                        cv2.imwrite(defect_mask_name, defect_mask)

                    # Annotated

                    if SAVE_ANNOTATED or SAVE_DEBUG_SUMMARY:
                        annotated_color = cv2.cvtColor(obj_enhanced.copy(), cv2.COLOR_GRAY2BGR)

                        if DRAW_DETECTION_ROI:
                            cv2.line(
                                annotated_color,
                                (DETECT_X1, 0),
                                (DETECT_X1, annotated_color.shape[0] - 1),
                                (255, 255, 0),
                                1
                            )
                            cv2.line(
                                annotated_color,
                                (DETECT_X2, 0),
                                (DETECT_X2, annotated_color.shape[0] - 1),
                                (255, 255, 0),
                                1
                            )

                        if bbox is not None:
                            x, y, w, h = bbox
                            color = (0, 255, 0) if is_good else (0, 0, 255)

                            cv2.rectangle(
                                annotated_color,
                                (x, y),
                                (x + w, y + h),
                                color,
                                1
                            )

                            cv2.putText(
                                annotated_color,
                                f"Objektas {obj_id}",
                                (x, max(15, y - 5)),
                                cv2.FONT_HERSHEY_SIMPLEX,
                                0.5,
                                color,
                                1,
                                cv2.LINE_AA
                            )

                            if USE_DEFECT_DETECTION:
                                for d in defects:
                                    dx = rx1 + d["x"]
                                    dy = ry1 + d["y"]
                                    dw = d["w"]
                                    dh = d["h"]

                                    cv2.rectangle(
                                        annotated_color,
                                        (dx, dy),
                                        (dx + dw, dy + dh),
                                        (0, 0, 255),
                                        1
                                    )

                        if SAVE_ANNOTATED:
                            ann_name = os.path.join(output_dir, f"object_{obj_id:03d}_annotated.png")
                            cv2.imwrite(ann_name, annotated_color)

                            
                            cv2.imwrite(LATEST_ANNOTATED_FILE, annotated_color)

                        if SAVE_DEBUG_SUMMARY:
                            debug_img = annotated_color.copy()

                            info_lines = [
                                f"Busena: {status_text}",
                                f"Ilgis: {obj_len_cm:.2f} cm (turi buti {TARGET_LENGTH_CM:.2f} cm)",
                                f"Plotis: {width_cm:.2f} cm (turi buti {TARGET_WIDTH_CM:.2f} cm)",
                                f"Pavirsiaus defektai: {defect_count}",
                                f"Priezastis: {reason_text}",
                                f"ROI X: {DETECT_X1}-{DETECT_X2}",
                            ]

                            x_text = 10
                            y0 = 25
                            line_step = 28

                            box_w = 820
                            box_h = 190

                            overlay = debug_img.copy()
                            cv2.rectangle(
                                overlay,
                                (5, 5),
                                (5 + box_w, 5 + box_h),
                                (0, 0, 0),
                                -1
                            )
                            cv2.addWeighted(overlay, 0.45, debug_img, 0.55, 0, debug_img)

                            for i, txt in enumerate(info_lines):
                                color = (0, 255, 0)

                                if "Netinkamas" in txt or "blogas" in txt or "defektai" in txt.lower():
                                    color = (0, 0, 255)

                                cv2.putText(
                                    debug_img,
                                    txt,
                                    (x_text, y0 + i * line_step),
                                    cv2.FONT_HERSHEY_SIMPLEX,
                                    0.7,
                                    color,
                                    2,
                                    cv2.LINE_AA
                                )

                            debug_name = os.path.join(output_dir, f"object_{obj_id:03d}_debug.png")
                            cv2.imwrite(debug_name, debug_img)

                            
                            cv2.imwrite(LATEST_DEBUG_FILE, debug_img)

                    
                    all_results.append({
                        "id": obj_id,
                        "status": status_text,
                        "length_cm": obj_len_cm,
                        "width_cm": width_cm,
                        "defect_count": defect_count,
                        "reason": reason_text
                    })

                    print(
                        f"Saved {fname} | "
                        f"Latest={LATEST_IMAGE_FILE} | "
                        f"Ilgis={obj_len_cm:.2f} cm | "
                        f"Plotis={width_cm:.2f} cm | "
                        f"Defektai={defect_count} | "
                        f"Busena={status_text} | "
                        f"Priezastis={reason_text}"
                    )

                    obj_id += 1

                object_active = False
                object_buf = bytearray()
                gap = 0
                obj_lines = 0

       
        preview_tick += 1

        if SHOW_PREVIEW and (preview_tick % PREVIEW_EVERY_N == 0):
            view = block

            if view is not None and view.ndim == 2:
                h, w = view.shape
                view2 = cv2.resize(view, (w, PREVIEW_HEIGHT), interpolation=cv2.INTER_NEAREST)

                status = (
                    f"active={int(object_active)} "
                    f"obj_lines={obj_lines} "
                    f"gap={gap} "
                    f"chg={changed_count} "
                    f"lr={real_lr:.0f}"
                )

                view3 = cv2.cvtColor(view2, cv2.COLOR_GRAY2BGR)

                if DRAW_DETECTION_ROI:
                    cv2.line(
                        view3,
                        (DETECT_X1, 0),
                        (DETECT_X1, view3.shape[0] - 1),
                        (255, 255, 0),
                        1
                    )
                    cv2.line(
                        view3,
                        (DETECT_X2, 0),
                        (DETECT_X2, view3.shape[0] - 1),
                        (255, 255, 0),
                        1
                    )

                cv2.putText(
                    view3,
                    status,
                    (10, 25),
                    cv2.FONT_HERSHEY_SIMPLEX,
                    0.6,
                    (0, 255, 0),
                    2
                )

                cv2.imshow("LineScan", view3)

        key = 255

        if (cnt & 63) == 0:
            key = cv2.waitKey(1) & 0xFF

        if key == ord("q"):
            break

        cnt += 1

        if time.time() - t0 >= 1.0:
            print(f"lines/s: {cnt} (target lr ~{real_lr:.0f})")
            cnt = 0
            t0 = time.time()

finally:
    try:
        camera.StopGrabbing()
    except Exception:
        pass

    try:
        camera.Close()
    except Exception:
        pass

    cv2.destroyAllWindows()

    
    # Save txt
   
    try:
        with open(REPORT_FILE, "w", encoding="utf-8") as f:
            f.write("OBJEKTU PATIKROS ATASKAITA\n")
            f.write("=" * 50 + "\n")
            f.write(f"Sugeneruota: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n\n")

            f.write("BENDRA SUVESTINE\n")
            f.write("-" * 50 + "\n")
            f.write(f"Is viso objektu: {total_objects}\n")
            f.write(f"Tinkami objektai: {good_objects}\n")
            f.write(f"Netinkami objektai: {bad_objects}\n")
            f.write(f"Netinkami del ilgio: {bad_length_count}\n")
            f.write(f"Netinkami del plocio: {bad_width_count}\n")
            f.write(f"Netinkami del pavirsiaus defektu: {bad_defect_count}\n\n")

            f.write("OBJEKTU SARASAS\n")
            f.write("-" * 50 + "\n")

            for r in all_results:
                f.write(
                    f"Objektas {r['id']}: "
                    f"Busena={r['status']}, "
                    f"Ilgis={r['length_cm']:.2f} cm, "
                    f"Plotis={r['width_cm']:.2f} cm, "
                    f"Defektai={r['defect_count']}, "
                    f"Priezastis={r['reason']}\n"
                )

        print(f"Ataskaita issaugota: {REPORT_FILE}")

    except Exception as e:
        print("Nepavyko issaugoti ataskaitos:", e)

    
    # Save excel
   
    try:
        save_excel_report(EXCEL_FILE)
        print(f"Excel ataskaita issaugota: {EXCEL_FILE}")

    except Exception as e:
        print("Nepavyko issaugoti Excel ataskaitos:", e)

    print("Program stopped")