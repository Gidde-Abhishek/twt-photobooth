"""
Wedding Toli - Movie Poster Face Swap App
==========================================
Browse Bollywood movie posters, upload face photos for each person,
and generate a face-swapped version using Google's Gemini Image Generation API.
"""

from __future__ import annotations

import re
import base64
import io
import json
from datetime import datetime
from pathlib import Path

import streamlit as st
import openpyxl
import requests
from PIL import Image

# ---------------------------------------------------------------------------
# Page configuration
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="TheWeddingToli",
    page_icon="https://em-content.zobj.net/source/apple/391/ring_1f48d.png",
    layout="wide",
)

st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Playfair+Display:wght@400;600;700&family=Inter:wght@300;400;500;600&display=swap');

    /* Global */
    .stApp { background: #FFFBF5; }
    .block-container { max-width: 1100px; }

    /* Brand header */
    .brand {
        text-align: center;
        padding: 1.5rem 0 0.2rem;
    }
    .brand-name {
        font-family: 'Playfair Display', serif;
        font-size: 2.8rem;
        font-weight: 700;
        color: #1a1a1a;
        letter-spacing: 1px;
        margin: 0;
    }
    .brand-accent {
        color: #C9956B;
    }
    .brand-tagline {
        font-family: 'Inter', sans-serif;
        font-size: 1rem;
        font-weight: 300;
        color: #888;
        letter-spacing: 3px;
        text-transform: uppercase;
        margin-top: 0.2rem;
    }
    .brand-divider {
        width: 60px;
        height: 2px;
        background: #C9956B;
        margin: 1rem auto 2rem;
        border: none;
    }

    /* Step labels */
    .step-label {
        font-family: 'Inter', sans-serif;
        font-size: 0.75rem;
        font-weight: 600;
        color: #C9956B;
        letter-spacing: 2px;
        text-transform: uppercase;
        margin-bottom: 0.3rem;
    }
    .step-title {
        font-family: 'Playfair Display', serif;
        font-size: 1.5rem;
        font-weight: 600;
        color: #1a1a1a;
        margin-bottom: 1.2rem;
    }

    /* Poster cards */
    .poster-card {
        background: #fff;
        border-radius: 12px;
        padding: 0.6rem;
        box-shadow: 0 1px 4px rgba(0,0,0,0.06);
        margin-bottom: 0.5rem;
        transition: box-shadow 0.2s;
    }
    .poster-card:hover { box-shadow: 0 4px 16px rgba(0,0,0,0.10); }
    .poster-name {
        font-family: 'Inter', sans-serif;
        text-align: center;
        font-weight: 500;
        font-size: 0.85rem;
        color: #333;
        margin: 0.4rem 0 0.2rem;
    }

    /* Buttons */
    .stButton > button {
        width: 100%;
        border-radius: 8px;
        font-family: 'Inter', sans-serif;
        font-weight: 500;
        font-size: 0.85rem;
        padding: 0.45rem 1rem;
        transition: all 0.2s;
    }
    div[data-testid="stButton"] > button[kind="primary"] {
        background: #C9956B !important;
        border: none !important;
        color: #fff !important;
        font-weight: 600;
        font-size: 1rem;
        padding: 0.7rem;
        letter-spacing: 0.5px;
    }
    div[data-testid="stButton"] > button[kind="primary"]:hover {
        background: #b07e55 !important;
    }
    div[data-testid="stButton"] > button[kind="secondary"] {
        background: transparent !important;
        border: 1.5px solid #C9956B !important;
        color: #C9956B !important;
    }
    div[data-testid="stButton"] > button[kind="secondary"]:hover {
        background: #FDF5ED !important;
    }

    /* Sidebar */
    section[data-testid="stSidebar"] {
        background: #1a1a1a !important;
    }
    section[data-testid="stSidebar"] * {
        color: #e0d6cc !important;
    }
    section[data-testid="stSidebar"] .stSelectbox label,
    section[data-testid="stSidebar"] h2 {
        color: #C9956B !important;
        font-family: 'Inter', sans-serif;
    }

    /* Dividers */
    hr { border-color: #f0e8df !important; }

    /* File uploader */
    .stFileUploader label {
        font-family: 'Inter', sans-serif;
        font-weight: 500;
    }

    /* Result section */
    .result-header {
        font-family: 'Playfair Display', serif;
        font-size: 1.3rem;
        color: #1a1a1a;
        text-align: center;
        margin-bottom: 0.5rem;
    }
</style>
""", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Data helpers
# ---------------------------------------------------------------------------

EXCEL_PATH = Path(__file__).parent / "Movie poster Description..xlsx"
API_KEY = "AIzaSyBSftwwCYnf3kyx8U0lHjRIKICfLhOM3CI"


@st.cache_data
def load_posters() -> list[dict]:
    """Load movie poster data from the Excel spreadsheet."""
    wb = openpyxl.load_workbook(EXCEL_PATH, read_only=True, data_only=True)
    ws = wb.active
    posters = []
    for row in ws.iter_rows(min_row=2, max_col=4, values_only=True):
        sr_no, name, description, link = row
        if name is None or description is None or link is None:
            continue
        posters.append({
            "sr_no": int(sr_no),
            "name": name.strip(),
            "description": description.strip(),
            "link": link.strip(),
        })
    wb.close()
    return posters


def parse_face_count(description: str) -> int:
    """Extract the number of faces from a poster description."""
    match = re.search(r"(\d+)\s*person", description, re.IGNORECASE)
    if match:
        return int(match.group(1))
    return 1  # solo poster


def parse_face_positions(description: str, count: int) -> list[str]:
    """Return human-readable position labels for each face slot.

    Also tries to extract a visual identifier (clothing, position) from the
    description so the API prompt can reference specific people.
    """
    if count == 1:
        # Try to extract a short visual tag from the description
        return [_extract_solo_label(description)]

    desc_lower = description.lower()

    # Try to extract left/right/center/between keywords in order of appearance
    position_keywords = []
    for keyword in ["left", "between", "center", "middle", "right"]:
        idx = desc_lower.find(keyword)
        if idx != -1:
            position_keywords.append((idx, keyword))
    position_keywords.sort()

    # Normalise keywords
    label_map = {
        "left": "Left",
        "right": "Right",
        "center": "Center",
        "middle": "Center",
        "between": "Center",
    }

    labels = [label_map.get(kw, kw.title()) for _, kw in position_keywords]

    # Deduplicate while preserving order
    seen = set()
    unique_labels = []
    for lbl in labels:
        if lbl not in seen:
            seen.add(lbl)
            unique_labels.append(lbl)

    # If we have the right amount, use them
    if len(unique_labels) == count:
        return [f"{lbl} Person" for lbl in unique_labels]

    # Special handling for "Hum Sath Sath Hain" style (rows with 1st row / 2nd row)
    if "1st row" in desc_lower and "2nd row" in desc_lower:
        labels = []
        for i in range(count):
            row_num = 1 if i < count // 2 else 2
            pos = (i % (count // 2)) + 1
            labels.append(f"Row {row_num} - Person {pos}")
        return labels

    # Fallback: numbered positions
    return [f"Person {i + 1}" for i in range(count)]


def _number_word(n: int) -> str:
    """Convert small integers to words for clearer prompts."""
    words = {1: "one", 2: "two", 3: "three", 4: "four", 5: "five",
             6: "six", 7: "seven", 8: "eight", 9: "nine", 10: "ten"}
    return words.get(n, str(n))


def _extract_solo_label(description: str) -> str:
    """Best-effort short label for a single-person poster."""
    return "Person"


def _person_visual_description(description: str, position_label: str) -> str:
    """Extract a visual identifier for a person from the poster description.

    Returns something like 'the man on the left in orange' to help the API
    model identify exactly which face to swap.
    """
    desc_lower = description.lower()
    pos_lower = position_label.lower()

    # Map position label to search terms
    if "left" in pos_lower:
        direction = "left"
    elif "right" in pos_lower:
        direction = "right"
    elif "center" in pos_lower:
        direction = "center/middle/between"
    elif "row 1" in pos_lower:
        return f"the person in the top row, position {position_label.split('Person')[-1].strip()}"
    elif "row 2" in pos_lower:
        return f"the person in the bottom row, position {position_label.split('Person')[-1].strip()}"
    else:
        return f"the person labeled '{position_label}'"

    # Try to find clothing/color info near the position keyword
    idx = desc_lower.find(direction.split("/")[0])
    if idx == -1:
        return f"the person on the {direction}"

    # Grab surrounding context (30 chars before, 50 after) for color/clothing clues
    start = max(0, idx - 30)
    end = min(len(description), idx + 50)
    snippet = description[start:end].strip()

    return f"the person on the {direction.split('/')[0]} ({snippet})"


def extract_drive_file_id(url: str) -> str | None:
    """Extract Google Drive file ID from a share URL."""
    match = re.search(r"/d/([a-zA-Z0-9_-]+)", url)
    return match.group(1) if match else None


def drive_thumbnail_url(file_id: str, width: int = 400) -> str:
    """Google Drive thumbnail URL."""
    return f"https://drive.google.com/thumbnail?id={file_id}&sz=w{width}"


def drive_download_url(file_id: str) -> str:
    """Google Drive direct download URL."""
    return f"https://drive.google.com/uc?export=download&id={file_id}"


@st.cache_data(show_spinner=False)
def download_image_bytes(url: str) -> bytes | None:
    """Download an image from a URL and return raw bytes."""
    try:
        resp = requests.get(url, timeout=30)
        resp.raise_for_status()
        return resp.content
    except Exception:
        return None


# ---------------------------------------------------------------------------
# API helpers (reused from original app)
# ---------------------------------------------------------------------------

def image_to_base64(data: bytes) -> str:
    return base64.standard_b64encode(data).decode("utf-8")


def get_mime_type(filename: str) -> str:
    ext = filename.lower().rsplit(".", 1)[-1]
    return {
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "png": "image/png",
        "gif": "image/gif",
        "webp": "image/webp",
    }.get(ext, "image/jpeg")


def call_nano_banana_api(
    api_key: str,
    model: str,
    prompt: str,
    images: list[tuple[str, str]],
    aspect_ratio: str = "4:3",
    image_size: str = "2K",
) -> dict:
    """Call the Gemini Image Generation API."""
    url = f"https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent"
    headers = {
        "x-goog-api-key": api_key,
        "Content-Type": "application/json",
    }
    parts: list[dict] = [{"text": prompt}]
    for img_data, mime_type in images:
        parts.append({
            "inline_data": {
                "mime_type": mime_type,
                "data": img_data,
            }
        })
    body = {
        "contents": [{"parts": parts}],
        "generationConfig": {
            "responseModalities": ["TEXT", "IMAGE"],
            "imageConfig": {
                "aspectRatio": aspect_ratio,
                "imageSize": image_size,
            },
        },
    }
    response = requests.post(url, headers=headers, json=body, timeout=120)
    return response.json()


def parse_response(response: dict) -> tuple[str, bytes | None, str | None]:
    """Parse API response -> (text, image_bytes, error)."""
    text_content = ""
    image_bytes = None
    error_message = None

    if "error" in response:
        error_message = f"API Error: {response['error'].get('message', 'Unknown error')}"
        return text_content, image_bytes, error_message

    if "candidates" not in response or not response["candidates"]:
        error_message = "No candidates in response"
        return text_content, image_bytes, error_message

    candidate = response["candidates"][0]
    if "content" in candidate and "parts" in candidate["content"]:
        for part in candidate["content"]["parts"]:
            if "text" in part:
                text_content += part["text"]
            elif "inlineData" in part:
                data = part["inlineData"].get("data", "")
                if data:
                    image_bytes = base64.b64decode(data)

    return text_content, image_bytes, error_message


def _show_result(result_bytes: bytes, poster_name: str):
    """Display the final face-swapped result with download button."""
    st.balloons()
    st.markdown(
        f'<p class="result-header">Your Toli Poster is Ready!</p>',
        unsafe_allow_html=True,
    )
    result_image = Image.open(io.BytesIO(result_bytes))
    st.image(result_image, use_container_width=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_name = re.sub(r"\W+", "_", poster_name)
    st.download_button(
        label="Download Poster",
        data=result_bytes,
        file_name=f"TheWeddingToli_{safe_name}_{timestamp}.png",
        mime="image/png",
    )


# ---------------------------------------------------------------------------
# Sidebar
# ---------------------------------------------------------------------------

with st.sidebar:
    st.markdown("## TheWeddingToli")
    st.caption("Celebrate your squad in style")

    st.divider()

    api_key = API_KEY

    model = st.selectbox(
        "Quality",
        options=["gemini-2.5-flash-image", "gemini-3-pro-image-preview"],
        index=1,
        format_func=lambda x: "Standard" if "flash" in x else "Premium",
    )

    aspect_ratio = st.selectbox(
        "Aspect Ratio",
        options=["1:1", "2:3", "3:2", "3:4", "4:3", "4:5", "5:4", "9:16", "16:9"],
        index=4,
    )

    image_size = st.selectbox(
        "Resolution",
        options=["1K", "2K", "4K"],
        index=1,
        format_func=lambda x: {"1K": "Standard (1K)", "2K": "High (2K)", "4K": "Ultra (4K)"}[x],
    )

# ---------------------------------------------------------------------------
# Header
# ---------------------------------------------------------------------------

st.markdown("""
<div class="brand">
    <p class="brand-name">The<span class="brand-accent">Wedding</span>Toli</p>
    <p class="brand-tagline">Your Squad, Your Poster, Your Celebration</p>
    <hr class="brand-divider">
</div>
""", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Load data
# ---------------------------------------------------------------------------

posters = load_posters()

# Session state
if "selected_poster_idx" not in st.session_state:
    st.session_state.selected_poster_idx = None
if "step" not in st.session_state:
    st.session_state.step = 1

# ---------------------------------------------------------------------------
# Step 1 - Poster Gallery
# ---------------------------------------------------------------------------

st.markdown('<p class="step-label">Step 1</p><p class="step-title">Choose Your Poster</p>', unsafe_allow_html=True)

# Pre-download all thumbnails so images always render
with st.spinner("Loading posters..."):
    thumb_cache = {}
    for p in posters:
        fid = extract_drive_file_id(p["link"])
        if fid:
            img_bytes = download_image_bytes(drive_thumbnail_url(fid))
            if img_bytes:
                thumb_cache[fid] = img_bytes

COLS = 4
rows_needed = (len(posters) + COLS - 1) // COLS

for row_idx in range(rows_needed):
    cols = st.columns(COLS)
    for col_idx in range(COLS):
        poster_idx = row_idx * COLS + col_idx
        if poster_idx >= len(posters):
            break
        poster = posters[poster_idx]
        file_id = extract_drive_file_id(poster["link"])
        with cols[col_idx]:
            if file_id and file_id in thumb_cache:
                st.image(thumb_cache[file_id], use_container_width=True)
            st.markdown(
                f'<p class="poster-name">{poster["name"]}</p>',
                unsafe_allow_html=True,
            )
            is_selected = st.session_state.selected_poster_idx == poster_idx
            label = "Selected" if is_selected else "Select"
            if st.button(label, key=f"sel_{poster_idx}", disabled=is_selected):
                st.session_state.selected_poster_idx = poster_idx
                st.session_state.step = 2
                st.rerun()

# ---------------------------------------------------------------------------
# Step 2 - Face Upload
# ---------------------------------------------------------------------------

if st.session_state.selected_poster_idx is not None:
    st.divider()
    st.markdown('<p class="step-label">Step 2</p><p class="step-title">Upload Your Faces</p>', unsafe_allow_html=True)

    poster = posters[st.session_state.selected_poster_idx]
    face_count = parse_face_count(poster["description"])
    positions = parse_face_positions(poster["description"], face_count)

    col_preview, col_uploads = st.columns([1, 1])

    with col_preview:
        st.markdown(f"**{poster['name']}**")
        file_id = extract_drive_file_id(poster["link"])
        if file_id:
            preview_bytes = download_image_bytes(drive_thumbnail_url(file_id, width=800))
            if preview_bytes:
                st.image(preview_bytes, use_container_width=True)
        st.caption(poster["description"])

    with col_uploads:
        st.markdown(f"**Upload {face_count} face photo{'s' if face_count > 1 else ''}**")

        face_files = []
        for i, pos_label in enumerate(positions):
            uploaded = st.file_uploader(
                f"{pos_label}",
                type=["jpg", "jpeg", "png", "webp"],
                key=f"face_{st.session_state.selected_poster_idx}_{i}",
            )
            face_files.append(uploaded)
            if uploaded:
                st.image(uploaded, width=120)

    all_uploaded = all(f is not None for f in face_files)

    if st.button("Choose a Different Poster", type="secondary"):
        st.session_state.selected_poster_idx = None
        st.session_state.step = 1
        st.rerun()

    # ---------------------------------------------------------------------------
    # Step 3 - Generate
    # ---------------------------------------------------------------------------

    st.divider()
    st.markdown('<p class="step-label">Step 3</p><p class="step-title">Create Your Toli Poster</p>', unsafe_allow_html=True)

    if not all_uploaded:
        st.info(f"Upload all {face_count} face photo{'s' if face_count > 1 else ''} to enable generation.")

    generate_disabled = not all_uploaded

    if st.button("Create My Toli Poster", type="primary", use_container_width=True, disabled=generate_disabled):
        file_id = extract_drive_file_id(poster["link"])
        if not file_id:
            st.error("Invalid poster link.")
        else:
            with st.spinner("Downloading poster image..."):
                poster_bytes = download_image_bytes(drive_download_url(file_id))

            if poster_bytes is None:
                st.error("Failed to download poster image from Google Drive.")
            else:
                try:
                    # For each face, do a dedicated swap call.
                    # This is the most reliable approach — one face at a time.
                    current_poster = poster_bytes
                    total = len(face_files)
                    status_text = st.empty()

                    already_swapped = []

                    for i, (pos_label, face_file) in enumerate(zip(positions, face_files)):
                        status_text.info(
                            f"Swapping face {i + 1} of {total} ({pos_label})... "
                            f"{'This may take 30-60 seconds per face.' if i == 0 else ''}"
                        )

                        visual = _person_visual_description(poster["description"], pos_label)

                        # POSTER first (image one), face photo SECOND (image two)
                        # Putting the poster first ensures the model treats it as the
                        # primary image to edit rather than generating from the face.
                        swap_images = [
                            (image_to_base64(current_poster), "image/jpeg"),
                            (image_to_base64(face_file.getvalue()), get_mime_type(face_file.name)),
                        ]

                        # Build context about previous edits
                        if already_swapped:
                            prev_note = (
                                f"NOTE: This poster has already been edited — the face of "
                                f"{', '.join(already_swapped)} ha{'ve' if len(already_swapped) > 1 else 's'} "
                                f"already been replaced. Those edited faces must stay EXACTLY as they are. "
                                f"Do NOT touch or alter them.\n\n"
                            )
                        else:
                            prev_note = ""

                        prompt = (
                            f"You are an expert photo editor. Your job is to edit image one IN PLACE.\n\n"
                            f"I am giving you exactly two images:\n"
                            f"- Image one (LARGE image): The movie poster for '{poster['name']}'. "
                            f"This is the image you must EDIT and return.\n"
                            f"- Image two (SMALL image): A face photo of a person. "
                            f"This is the new face to insert.\n\n"
                            f"Poster description: {poster['description']}\n\n"
                            f"{prev_note}"
                            f"YOUR TASK: In image one (the poster), find {visual}. "
                            f"Replace ONLY that person's face with the face from image two.\n\n"
                            f"RULES:\n"
                            f"1. You MUST return a modified version of image one (the poster). "
                            f"Do NOT create a new image — edit the existing poster.\n"
                            f"2. Only replace the face of {visual}. "
                            f"Every other pixel of the poster stays identical.\n"
                            f"3. Match the skin tone, lighting direction, and shadow angles of the poster.\n"
                            f"4. Keep the person's original hair, clothing, body, pose, and accessories.\n"
                            f"5. Keep all other people's faces completely unchanged.\n"
                            f"6. Keep all background, text, title, colors, and layout identical.\n"
                            f"7. The output must be the full poster, not a cropped or zoomed version.\n"
                        )

                        already_swapped.append(pos_label)

                        response = call_nano_banana_api(
                            api_key=api_key, model=model, prompt=prompt,
                            images=swap_images, aspect_ratio=aspect_ratio, image_size=image_size,
                        )
                        _, step_bytes, error_message = parse_response(response)

                        if error_message:
                            status_text.empty()
                            st.error(f"Failed on face {i + 1} ({pos_label}): {error_message}")
                            with st.expander("Raw API Response"):
                                st.json(response)
                            break

                        if step_bytes is None:
                            status_text.empty()
                            st.error(f"No image returned for face {i + 1} ({pos_label}).")
                            break

                        # Feed this result into the next swap
                        current_poster = step_bytes
                    else:
                        # All swaps completed successfully
                        status_text.empty()
                        _show_result(current_poster, poster["name"])

                except requests.exceptions.Timeout:
                    st.error("Request timed out. Please try again.")
                except requests.exceptions.RequestException as e:
                    st.error(f"Network error: {e}")
                except Exception as e:
                    st.error(f"Unexpected error: {e}")
                    import traceback
                    with st.expander("Error Details"):
                        st.code(traceback.format_exc())
