import sys
import os
from PIL import Image, ImageFilter, ImageOps
import numpy as np
import cv2

# Simple background replacement to neutral gray and clothing recolor to black
# without modifying facial features.


def load_image(path: str) -> Image.Image:
    img = Image.open(path).convert("RGB")
    return img


def upscale_to_4k(img: Image.Image) -> Image.Image:
    target_w, target_h = 3840, 2160
    # Pad to preserve aspect ratio, then resize
    img_ratio = img.width / img.height
    target_ratio = target_w / target_h
    if img_ratio > target_ratio:
        new_w = target_w
        new_h = int(target_w / img_ratio)
    else:
        new_h = target_h
        new_w = int(target_h * img_ratio)
    resized = img.resize((new_w, new_h), Image.LANCZOS)
    canvas = Image.new("RGB", (target_w, target_h), (128, 128, 128))
    paste_x = (target_w - new_w) // 2
    paste_y = (target_h - new_h) // 2
    canvas.paste(resized, (paste_x, paste_y))
    return canvas


def create_gray_background(size):
    return Image.new("RGB", size, (128, 128, 128))


def to_cv(img: Image.Image):
    return cv2.cvtColor(np.array(img), cv2.COLOR_RGB2BGR)


def to_pil(img_cv) -> Image.Image:
    return Image.fromarray(cv2.cvtColor(img_cv, cv2.COLOR_BGR2RGB))


def segment_person(image: Image.Image):
    # Use simple OpenCV grabCut initialized by face/upper-body assumption.
    # This is not perfect but avoids generating a new face.
    img_cv = to_cv(image)
    h, w = img_cv.shape[:2]

    mask = np.zeros((h, w), np.uint8)

    # Rectangle likely containing person (center 80%)
    rect = (int(w*0.1), int(h*0.05), int(w*0.8), int(h*0.9))
    bgdModel = np.zeros((1, 65), np.float64)
    fgdModel = np.zeros((1, 65), np.float64)
    cv2.grabCut(img_cv, mask, rect, bgdModel, fgdModel, 5, cv2.GC_INIT_WITH_RECT)

    mask2 = np.where((mask == 2) | (mask == 0), 0, 255).astype('uint8')
    return mask2


def soften_mask(mask: np.ndarray, k: int = 7) -> np.ndarray:
    return cv2.GaussianBlur(mask, (k, k), 0)


def recolor_suit_to_black(image: Image.Image, mask: np.ndarray) -> Image.Image:
    # Heuristic: darken non-skin + non-white shirt regions. Preserve face by minimizing changes near skin tones.
    img_cv = to_cv(image)

    # Convert to HSV for saturation/value manipulation
    hsv = cv2.cvtColor(img_cv, cv2.COLOR_BGR2HSV).astype(np.float32)

    # Skin detection (very rough) to avoid modifying face
    bgr = img_cv.astype(np.float32)
    img_ycrcb = cv2.cvtColor(img_cv, cv2.COLOR_BGR2YCrCb)
    Cr = img_ycrcb[:, :, 1]
    Cb = img_ycrcb[:, :, 2]
    skin = cv2.inRange(img_ycrcb, (0, 135, 85), (255, 180, 135))

    # White shirt detection to keep collar
    gray = cv2.cvtColor(img_cv, cv2.COLOR_BGR2GRAY)
    white_zone = cv2.inRange(gray, 200, 255)

    # Person mask to limit edits
    person = (mask > 0).astype(np.uint8) * 255

    # Areas to recolor: person AND not skin AND not white shirt
    to_recolor = cv2.bitwise_and(person, cv2.bitwise_not(skin))
    to_recolor = cv2.bitwise_and(to_recolor, cv2.bitwise_not(white_zone))

    # Strongly darken value and lower saturation -> black textile
    h, s, v = cv2.split(hsv)
    s = np.where(to_recolor > 0, s * 0.6, s)
    v = np.where(to_recolor > 0, v * 0.35, v)
    s = np.clip(s, 0, 255)
    v = np.clip(v, 0, 255)
    hsv_mod = cv2.merge([h, s, v]).astype(np.uint8)

    result_bgr = cv2.cvtColor(hsv_mod, cv2.COLOR_HSV2BGR)
    return to_pil(result_bgr)


def composite_on_gray(foreground: Image.Image, mask: np.ndarray, size=(3840, 2160)) -> Image.Image:
    fg = foreground
    if fg.size != size:
        fg = fg.resize(size, Image.LANCZOS)
    bg = create_gray_background(size)
    m = Image.fromarray(mask).resize(size, Image.LANCZOS)
    m = m.filter(ImageFilter.GaussianBlur(2))
    out = Image.composite(fg, bg, m)
    return out


def process(input_path: str, output_path: str):
    img = load_image(input_path)

    # Segment subject
    raw_mask = segment_person(img)
    soft_mask = soften_mask(raw_mask, 11)

    # Recolor clothing heuristically to black
    recolored = recolor_suit_to_black(img, raw_mask)

    # Composite over uniform gray
    composed = composite_on_gray(recolored, soft_mask, size=(3840, 2160))

    # Final slight sharpening
    final_img = composed.filter(ImageFilter.UnsharpMask(radius=2.0, percent=120, threshold=3))

    final_img.save(output_path, quality=95, subsampling=0)


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python3 process_image.py <input_image> <output_image>")
        sys.exit(1)
    inp = sys.argv[1]
    outp = sys.argv[2]
    os.makedirs(os.path.dirname(outp) or '.', exist_ok=True)
    process(inp, outp)