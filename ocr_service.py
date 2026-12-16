
import os
import re
import cv2
import torch
import numpy as np
import unicodedata
import requests

from io import BytesIO
from difflib import SequenceMatcher
from PIL import Image
from pytesseract import Output
import pytesseract

from transformers import (
    TrOCRProcessor,
    VisionEncoderDecoderModel
)


# ==========================================
# CONFIGURATION
# ==========================================

MODEL_NAME = "microsoft/trocr-base-handwritten"

TESSERACT_PATH = (
    r"C:\Program Files\Tesseract-OCR\tesseract.exe"
)

OCR_SPACE_URL = "https://api.ocr.space/parse/image"

OCR_SPACE_API_KEY = os.environ.get(
    "OCR_SPACE_API_KEY", ""
).strip()

OCR_SPACE_TIMEOUT = 60

device = "cuda" if torch.cuda.is_available() else "cpu"

if os.path.isfile(TESSERACT_PATH):
    pytesseract.pytesseract.tesseract_cmd = TESSERACT_PATH


# ==========================================
# LOAD TROCR
# ==========================================

print("Chargement du modèle TrOCR...")
print(f"Appareil utilisé : {device}")

processor = TrOCRProcessor.from_pretrained(MODEL_NAME)

model = VisionEncoderDecoderModel.from_pretrained(MODEL_NAME)

model.to(device)
model.eval()

print("Modèle TrOCR chargé avec succès.")


# ==========================================
# TEXT NORMALIZATION
# ==========================================

def normalize_text(text):

    text = (text or "").lower().strip()

    text = unicodedata.normalize("NFKD", text)

    text = "".join(
        char for char in text
        if not unicodedata.combining(char)
    )

    text = re.sub(r"[^a-z0-9\s-]", " ", text)

    text = re.sub(r"\s+", " ", text)

    return text.strip()


# ==========================================
# IMAGE PREPROCESSING
# ==========================================

def preprocess_image(image):

    gray = cv2.cvtColor(
        image,
        cv2.COLOR_BGR2GRAY
    )

    # Improve local contrast.
    clahe = cv2.createCLAHE(
        clipLimit=2.0,
        tileGridSize=(8, 8)
    )

    gray = clahe.apply(gray)

    height, width = gray.shape

    # Enlarge the image for handwriting recognition.
    scale = 2

    gray = cv2.resize(
        gray,
        (width * scale, height * scale),
        interpolation=cv2.INTER_CUBIC
    )

    return gray


# ==========================================
# REMOVE TABLE BORDERS
# ==========================================

def remove_table_lines(gray):

    binary = cv2.adaptiveThreshold(
        gray,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY_INV,
        31,
        15
    )

    height, width = binary.shape

    horizontal_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT,
        (max(30, width // 25), 1)
    )

    vertical_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT,
        (1, max(30, height // 30))
    )

    horizontal_lines = cv2.morphologyEx(
        binary,
        cv2.MORPH_OPEN,
        horizontal_kernel
    )

    vertical_lines = cv2.morphologyEx(
        binary,
        cv2.MORPH_OPEN,
        vertical_kernel
    )

    cleaned = cv2.subtract(
        binary,
        horizontal_lines
    )

    cleaned = cv2.subtract(
        cleaned,
        vertical_lines
    )

    return cleaned


# ==========================================
# DETECT HANDWRITTEN ROWS
# ==========================================


def detect_handwritten_rows(gray):

    height, width = gray.shape

    # Convert to binary image.
    binary = cv2.adaptiveThreshold(
        gray,
        255,
        cv2.ADAPTIVE_THRESH_GAUSSIAN_C,
        cv2.THRESH_BINARY_INV,
        31,
        15
    )

    # Remove horizontal table borders.
    horizontal_kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT,
        (max(30, width // 25), 1)
    )

    horizontal_lines = cv2.morphologyEx(
        binary,
        cv2.MORPH_OPEN,
        horizontal_kernel
    )

    cleaned = cv2.subtract(
        binary,
        horizontal_lines
    )

    # Vertical projection: count handwritten pixels per row.
    projection = np.sum(cleaned > 0, axis=1)

    # Ignore very small noise.
    threshold = max(
        3,
        int(width * 0.0005)
    )

    active_rows = projection > threshold

    # Fill tiny gaps inside the same handwritten entry.
    active_image = (
        active_rows.astype(np.uint8) * 255
    ).reshape(-1, 1)

    kernel = cv2.getStructuringElement(
        cv2.MORPH_RECT,
        (1, 5)
    )

    active_image = cv2.morphologyEx(
        active_image,
        cv2.MORPH_CLOSE,
        kernel
    )

    active_rows = active_image[:, 0] > 0

    # Extract separate handwritten regions.
    regions = []

    start = None

    for y, active in enumerate(active_rows):

        if active and start is None:
            start = y

        elif not active and start is not None:

            end = y

            if end - start >= 12:
                regions.append((start, end))

            start = None

    if start is not None:
        regions.append((start, height))

    # Merge only very small gaps.
    merged = []

    merge_gap = 10

    for region in regions:

        if not merged:
            merged.append(list(region))

        elif region[0] - merged[-1][1] <= merge_gap:

            merged[-1][1] = region[1]

        else:
            merged.append(list(region))

    # Add padding around each line.
    padded_rows = []

    for start, end in merged:

        top = max(0, start - 18)
        bottom = min(height, end + 18)

        if bottom - top >= 12:
            padded_rows.append((top, bottom))

    return padded_rows, cleaned


# ==========================================
# PREPARE INDIVIDUAL LINE
# ==========================================

def prepare_line_image(gray, cleaned, top, bottom):

    line = gray[top:bottom, :]

    ink = cleaned[top:bottom, :]

    points = cv2.findNonZero(ink)

    if points is not None:

        x, y, w, h = cv2.boundingRect(points)

        padding_x = 25

        left = max(
            0,
            x - padding_x
        )

        right = min(
            gray.shape[1],
            x + w + padding_x
        )

        line = line[:, left:right]

    # Add white margins.
    line = cv2.copyMakeBorder(
        line,
        20,
        20,
        25,
        25,
        cv2.BORDER_CONSTANT,
        value=255
    )

    rgb = cv2.cvtColor(
        line,
        cv2.COLOR_GRAY2RGB
    )

    return Image.fromarray(rgb)


# ==========================================
# TESSERACT RECOGNITION
# ==========================================

def recognize_with_tesseract(line_image):

    try:

        data = pytesseract.image_to_data(
            line_image,
            lang="fra+eng",
            config="--oem 1 --psm 7",
            output_type=Output.DICT
        )

        words = []
        confidences = []

        for word, confidence in zip(
            data["text"],
            data["conf"]
        ):

            word = word.strip()

            if not word:
                continue

            try:
                score = float(confidence)
            except (ValueError, TypeError):
                continue

            if score >= 0:

                words.append(word)
                confidences.append(score)

        recognized_text = " ".join(words).strip()

        average_confidence = (
            sum(confidences) / len(confidences) / 100
            if confidences else 0.0
        )

        return {
            "text": recognized_text,
            "confidence": round(
                average_confidence, 3
            ),
            "available": True
        }

    except Exception as error:

        print(f"Erreur Tesseract : {error}")

        return {
            "text": "",
            "confidence": 0.0,
            "available": False,
            "error": str(error)
        }


# ==========================================
# OCR.SPACE ENGINE 3
# ==========================================

def recognize_with_ocr_space(line_image):

    if not OCR_SPACE_API_KEY:

        return {
            "text": "",
            "confidence": 0.0,
            "available": False,
            "error": "Clé API OCR.space non configurée."
        }

    try:

        image_buffer = BytesIO()

        line_image.convert("RGB").save(
            image_buffer,
            format="PNG"
        )

        image_buffer.seek(0)

        response = requests.post(
            OCR_SPACE_URL,

            data={
                "apikey": OCR_SPACE_API_KEY,
                "language": "fre",
                "OCREngine": 3,
                "isOverlayRequired": False
            },

            files={
                "file": (
                    "attendance_line.png",
                    image_buffer,
                    "image/png"
                )
            },

            timeout=OCR_SPACE_TIMEOUT
        )

        response.raise_for_status()

        result = response.json()

        if result.get("IsErroredOnProcessing"):

            error_message = result.get(
                "ErrorMessage",
                "Erreur OCR.space"
            )

            return {
                "text": "",
                "confidence": 0.0,
                "available": False,
                "error": str(error_message)
            }

        parsed_results = result.get(
            "ParsedResults",
            []
        )

        if not parsed_results:

            return {
                "text": "",
                "confidence": 0.0,
                "available": True
            }

        recognized_text = parsed_results[0].get(
            "ParsedText",
            ""
        ).strip()

        return {
            "text": recognized_text,
            "confidence": 0.0,
            "available": True
        }

    except Exception as error:

        print(f"Erreur OCR.space : {error}")

        return {
            "text": "",
            "confidence": 0.0,
            "available": False,
            "error": str(error)
        }


# ==========================================
# TROCR RECOGNITION
# ==========================================

def recognize_with_trocr(line_image):

    try:

        inputs = processor(
            images=line_image,
            return_tensors="pt"
        )

        pixel_values = inputs.pixel_values.to(device)

        with torch.inference_mode():

            outputs = model.generate(
                pixel_values,
                max_new_tokens=128,
                num_beams=2,
                output_scores=True,
                return_dict_in_generate=True
            )

        recognized_text = processor.batch_decode(
            outputs.sequences,
            skip_special_tokens=True
        )[0].strip()

        confidence = 0.0

        if outputs.scores:

            transition_scores = model.compute_transition_scores(
                outputs.sequences,
                outputs.scores,
                getattr(outputs, "beam_indices", None),
                normalize_logits=True
            )

            if transition_scores.numel() > 0:

                valid_scores = transition_scores[0]

                valid_scores = valid_scores[
                    torch.isfinite(valid_scores)
                ]

                if valid_scores.numel() > 0:

                    confidence = float(
                        torch.exp(
                            valid_scores.mean()
                        ).item()
                    )

        return {
            "text": recognized_text,
            "confidence": round(confidence, 3),
            "available": True
        }

    except Exception as error:

        print(f"Erreur TrOCR : {error}")

        return {
            "text": "",
            "confidence": 0.0,
            "available": False,
            "error": str(error)
        }


# ==========================================
# COMPARE OCR RESULTS
# ==========================================

def choose_best_text(engine_results):

    candidates = []

    priorities = {
        "ocr_space": 3,
        "trocr": 2,
        "tesseract": 1
    }

    for engine_name, result in engine_results.items():

        text = result.get("text", "").strip()

        normalized = normalize_text(text)

        if normalized:

            candidates.append({
                "engine": engine_name,
                "text": text,
                "normalized": normalized,
                "priority": priorities.get(
                    engine_name, 0
                ),
                "agreement": 0
            })

    if not candidates:
        return "", "none"

    if len(candidates) == 1:

        return (
            candidates[0]["text"],
            candidates[0]["engine"]
        )

    for candidate in candidates:

        for other in candidates:

            if candidate is other:
                continue

            similarity = SequenceMatcher(
                None,
                candidate["normalized"],
                other["normalized"]
            ).ratio()

            if similarity >= 0.55:
                candidate["agreement"] += 1

    best_candidate = max(
        candidates,
        key=lambda item: (
            item["agreement"],
            item["priority"]
        )
    )

    # Do not claim certainty when engines disagree.
    if best_candidate["agreement"] == 0:

        return "", "needs_review"

    return (
        best_candidate["text"],
        best_candidate["engine"]
    )


# ==========================================
# RECOGNIZE ONE LINE WITH ALL ENGINES
# ==========================================

def recognize_line_with_all_engines(line_image):

    print("  - Tesseract...")

    tesseract_result = recognize_with_tesseract(
        line_image
    )

    print("  - TrOCR...")

    trocr_result = recognize_with_trocr(
        line_image
    )

    engine_results = {
        "tesseract": tesseract_result,
        "trocr": trocr_result
    }

    local_text, local_engine = choose_best_text(
        engine_results
    )

    # OCR.space is used only when local engines
    # cannot provide an agreeing result.
    if not local_text:

        print("  - OCR.space Engine 3 (fallback)...")

        engine_results["ocr_space"] = (
            recognize_with_ocr_space(line_image)
        )

    best_text, selected_engine = choose_best_text(
        engine_results
    )

    selected_confidence = engine_results.get(
        selected_engine, {}
    ).get("confidence", 0.0)

    needs_review = (
        not best_text
        or selected_engine == "needs_review"
    )

    return {
        "text": best_text,
        "normalized_text": normalize_text(best_text),
        "confidence": round(selected_confidence, 3),
        "selected_engine": selected_engine,
        "needs_review": needs_review,
        "engines": engine_results
    }


# ==========================================
# MAIN ATTENDANCE RECOGNITION
# ==========================================

def recognize_attendance_sheet(image_path):

    if not os.path.exists(image_path):

        raise FileNotFoundError(
            "Image introuvable."
        )

    image = cv2.imread(image_path)

    if image is None:

        raise ValueError(
            "Impossible de lire cette image."
        )

    print("Prétraitement de la feuille...")

    gray = preprocess_image(image)

    print("Détection des lignes manuscrites...")

    rows, cleaned = detect_handwritten_rows(gray)

    print(
        f"{len(rows)} ligne(s) détectée(s)."
    )

    results = []

    if not rows:

        print(
            "Aucune ligne détectée. "
            "Utilisation de l'image complète."
        )

        rows = [(0, gray.shape[0])]

    for index, (top, bottom) in enumerate(rows):

        print(
            f"Reconnaissance de la ligne {index + 1}..."
        )

        line_image = prepare_line_image(
            gray,
            cleaned,
            top,
            bottom
        )

        recognition = recognize_line_with_all_engines(
            line_image
        )

        text = recognition["text"]

        if not text and not recognition["needs_review"]:
            continue

        result = {
            "text": text,
            "normalized_text": recognition["normalized_text"],
            "confidence": recognition["confidence"],
            "selected_engine": recognition["selected_engine"],
            "needs_review": recognition["needs_review"],
            "engines": recognition["engines"],
            "coordinates": [
                [0, int(top)],
                [int(gray.shape[1]), int(bottom)]
            ],
            "line_number": index + 1
        }

        results.append(result)

        print(
            f"Ligne {index + 1}: "
            f"{text or 'À vérifier'} "
            f"(moteur : {recognition['selected_engine']})"
        )

        for engine_name, engine_result in recognition["engines"].items():

            print(
                f"    {engine_name}: "
                f"{engine_result.get('text', '')}"
            )

    print(
        f"Reconnaissance terminée : "
        f"{len(results)} résultat(s)."
    )

    return results
