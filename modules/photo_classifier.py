# -*- coding: utf-8 -*-
"""
站班会「多人合照」本地离线视觉识别引擎（YOLOv8n ONNX + 场景评分）
=================================================================
核心原理：
  1. 使用轻量级 YOLOv8n ONNX（仅 12MB，CPU 推理单张约 50~80ms）检测画面中全部人物（COCO class 0 = person），
     对侧身、低头、戴安全帽的现场人员均可稳定检出；
  2. 结合多人合照特征综合打分：
     - 人数权重最高（优先 >= 3 人，其次 >= 2 人；0 人纸质文档/工器具直接淘汰，1 人单人自拍直接降权）；
     - 过滤“极小背景路人”（人物框高度需达到画面一定比例）；
     - 惩罚“单人占满画面”的近景大头自拍；
     - 适度加分横屏构图（宽 > 高）与清晰度（Laplacian 方差）。
"""
import io
import os
import sys
from pathlib import Path

import cv2
import numpy as np
import onnxruntime as ort
from PIL import Image, ImageOps


def _default_model_path() -> Path:
    if getattr(sys, "frozen", False):
        base = Path(getattr(sys, "_MEIPASS", Path(sys.executable).parent))
        for cand in [base / "models" / "yolov8n.onnx", Path(sys.executable).parent / "models" / "yolov8n.onnx"]:
            if cand.exists():
                return cand
    return Path(__file__).resolve().parent.parent / "models" / "yolov8n.onnx"


def normalize_image_bytes(raw_bytes: bytes) -> bytes:
    """修正手机竖拍 EXIF 旋转方向，确保检测和插入 Word 时方向正确。"""
    im = Image.open(io.BytesIO(raw_bytes))
    exif = im.getexif()
    orient = exif.get(274) if exif else None
    if orient and orient != 1:
        im = ImageOps.exif_transpose(im)
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=92)
        return buf.getvalue()
    return raw_bytes


def _letterbox(img: np.ndarray, new_shape=(640, 640), color=(114, 114, 114)):
    h, w = img.shape[:2]
    r = min(new_shape[0] / h, new_shape[1] / w)
    new_unpad = (int(round(w * r)), int(round(h * r)))
    dw, dh = (new_shape[1] - new_unpad[0]) / 2, (new_shape[0] - new_unpad[1]) / 2
    if (w, h) != new_unpad:
        img = cv2.resize(img, new_unpad, interpolation=cv2.INTER_LINEAR)
    top, bottom = int(round(dh - 0.1)), int(round(dh + 0.1))
    left, right = int(round(dw - 0.1)), int(round(dw + 0.1))
    img = cv2.copyMakeBorder(img, top, bottom, left, right, cv2.BORDER_CONSTANT, value=color)
    return img, r, (dw, dh)


def _nms(boxes: np.ndarray, scores: np.ndarray, iou_thresh: float = 0.45) -> list:
    if len(boxes) == 0:
        return []
    x1, y1, x2, y2 = boxes[:, 0], boxes[:, 1], boxes[:, 2], boxes[:, 3]
    areas = (x2 - x1) * (y2 - y1)
    order = scores.argsort()[::-1]
    keep = []
    while order.size > 0:
        i = order[0]
        keep.append(int(i))
        xx1 = np.maximum(x1[i], x1[order[1:]])
        yy1 = np.maximum(y1[i], y1[order[1:]])
        xx2 = np.minimum(x2[i], x2[order[1:]])
        yy2 = np.minimum(y2[i], y2[order[1:]])
        w = np.maximum(0.0, xx2 - xx1)
        h = np.maximum(0.0, yy2 - yy1)
        inter = w * h
        iou = inter / (areas[i] + areas[order[1:]] - inter + 1e-6)
        inds = np.where(iou <= iou_thresh)[0]
        order = order[inds + 1]
    return keep


class GroupPhotoDetector:
    def __init__(self, model_path=None, conf_thresh: float = 0.32, min_group_people: int = 5):
        self.model_path = Path(model_path) if model_path else _default_model_path()
        if not self.model_path.exists():
            raise FileNotFoundError(f"未找到人物检测模型：{self.model_path}")
        self.conf_thresh = conf_thresh
        self.min_group_people = max(2, int(min_group_people or 5))
        opts = ort.SessionOptions()
        opts.intra_op_num_threads = min(4, os.cpu_count() or 2)
        self.session = ort.InferenceSession(
            str(self.model_path), sess_options=opts, providers=["CPUExecutionProvider"]
        )
        self.input_name = self.session.get_inputs()[0].name
        ishape = self.session.get_inputs()[0].shape
        self.img_size = int(ishape[2]) if isinstance(ishape[2], int) else 640

    def analyze_bytes(self, raw_bytes: bytes) -> dict:
        """分析单张图片，返回检测人数、置信度、横竖屏与多人站班会综合得分。"""
        raw_bytes = normalize_image_bytes(raw_bytes)
        arr = np.frombuffer(raw_bytes, dtype=np.uint8)
        img = cv2.imdecode(arr, cv2.IMREAD_COLOR)
        if img is None:
            return {"person_count": 0, "is_group": False, "score": -999.0, "label": "无法解码"}

        orig_h, orig_w = img.shape[:2]
        lb, ratio, (dw, dh) = _letterbox(img, (self.img_size, self.img_size))
        blob = cv2.cvtColor(lb, cv2.COLOR_BGR2RGB).astype(np.float32) / 255.0
        blob = np.transpose(blob, (2, 0, 1))[None, ...]

        out = self.session.run(None, {self.input_name: blob})[0]
        # YOLOv8 output shape: (1, 84, 8400) -> transpose to (8400, 84)
        if out.ndim == 3 and out.shape[1] < out.shape[2]:
            preds = out[0].T
        else:
            preds = out[0]

        # class 0 is 'person' (column index 4)
        person_scores = preds[:, 4]
        mask = person_scores >= self.conf_thresh
        if not np.any(mask):
            return {
                "person_count": 0,
                "is_group": False,
                "score": 0.0,
                "width": orig_w,
                "height": orig_h,
                "label": "无人员（文档/工器具/风景）",
            }

        sel = preds[mask]
        scores = person_scores[mask]
        cx, cy, bw, bh = sel[:, 0], sel[:, 1], sel[:, 2], sel[:, 3]
        x1 = (cx - bw / 2 - dw) / ratio
        y1 = (cy - bh / 2 - dh) / ratio
        x2 = (cx + bw / 2 - dw) / ratio
        y2 = (cy + bh / 2 - dh) / ratio
        boxes = np.stack([x1, y1, x2, y2], axis=1)
        boxes[:, [0, 2]] = np.clip(boxes[:, [0, 2]], 0, orig_w)
        boxes[:, [1, 3]] = np.clip(boxes[:, [1, 3]], 0, orig_h)

        keep = _nms(boxes, scores, iou_thresh=0.45)
        valid_boxes = []
        valid_scores = []
        for idx in keep:
            b = boxes[idx]
            h_ratio = (b[3] - b[1]) / max(orig_h, 1)
            w_ratio = (b[2] - b[0]) / max(orig_w, 1)
            # 过滤极小的噪点误检（高度不到画面 8% 且面积很小）
            if h_ratio >= 0.08 or (h_ratio * w_ratio) >= 0.004:
                valid_boxes.append(b)
                valid_scores.append(float(scores[idx]))

        n = len(valid_boxes)
        max_area_ratio = max(
            ((b[2] - b[0]) * (b[3] - b[1])) / max(orig_w * orig_h, 1) for b in valid_boxes
        ) if valid_boxes else 0.0
        avg_conf = float(np.mean(valid_scores)) if valid_scores else 0.0
        is_landscape = orig_w >= orig_h

        # 清晰度评估（缩放后计算 Laplacian 方差）
        small = cv2.resize(img, (320, int(320 * orig_h / max(orig_w, 1))))
        sharpness = float(cv2.Laplacian(cv2.cvtColor(small, cv2.COLOR_BGR2GRAY), cv2.CV_64F).var())
        sharp_bonus = min(sharpness / 300.0, 2.0)

        # 综合评分：多人站班会合照（>4人，即 >= min_group_people） > 少人合影 > 单人 > 无人员
        if n >= self.min_group_people:
            # 站班会合照通常是 5~15 人站成一排
            score = 200.0 + n * 25.0 + avg_conf * 10.0 + (8.0 if is_landscape else 0.0) + sharp_bonus
            label = f"多人站班会合照（检出 {n} 人）"
            is_group = True
        elif n >= 2:
            score = 60.0 + n * 15.0 + avg_conf * 8.0 + (5.0 if is_landscape else 0.0) + sharp_bonus
            label = f"少人合影（检出 {n} 人，不足 {self.min_group_people} 人）"
            is_group = False
        elif n == 1:
            # 单人自拍或单人作业照，若占画面 > 55% 基本是自拍
            penalty = -20.0 if max_area_ratio > 0.55 else 0.0
            score = 20.0 + avg_conf * 5.0 + penalty
            label = "单人照片（自拍/特写）" if max_area_ratio > 0.55 else "单人现场照"
            is_group = False
        else:
            score = 0.0
            label = "无人员（文档/工器具）"
            is_group = False

        return {
            "person_count": n,
            "is_group": is_group,
            "score": round(score, 2),
            "avg_conf": round(avg_conf, 3),
            "width": orig_w,
            "height": orig_h,
            "is_landscape": is_landscape,
            "label": label,
        }


if __name__ == "__main__":
    import sys as _sys
    det = GroupPhotoDetector()
    sample_dir = Path(_sys.argv[1]) if len(_sys.argv) > 1 else (Path(__file__).resolve().parent.parent / "zbh_sample")
    for p in sorted(sample_dir.glob("*.jpg")):
        res = det.analyze_bytes(p.read_bytes())
        print(f"{p.name:42s} => {res['label']:22s} | score={res['score']:6.1f} | {res['width']}x{res['height']}")
