import os
import time
import requests

GAMMA_API_KEY = os.getenv("GAMMA_API_KEY", "").strip()
BASE_URL = "https://public-api.gamma.app/v1.0"


def generate_via_gamma(prompt_text: str, num_cards: int, output_pptx_path: str) -> dict:
    """
    Gamma 5 Agent API orqali haqiqiy Gamma taqdimotini yaratadi
    va tayyor .pptx faylni yuklab oladi.
    """
    if not GAMMA_API_KEY:
        raise ValueError("GAMMA_API_KEY topilmadi! Railway Variables bo'limiga qo'shing.")

    headers = {
        "X-API-KEY": GAMMA_API_KEY,
        "Content-Type": "application/json",
    }

    payload = {
        "prompt": prompt_text[:35000],
        "format": "presentation",
        "numCards": num_cards,
        "exportAs": "pptx",
    }

    # 1. Generatsiyani boshlash
    resp = requests.post(f"{BASE_URL}/agent/generations", headers=headers, json=payload, timeout=30)
    if resp.status_code >= 400:
        raise RuntimeError(f"Gamma API xatosi ({resp.status_code}): {resp.text}")

    gen_data = resp.json()
    gen_id = gen_data.get("generationId")
    if not gen_id:
        raise RuntimeError(f"generationId qaytmadi: {gen_data}")

    # 2. Tayyor bo'lguncha har 5 soniyada tekshirish (maksimal 4 daqiqa)
    export_url = None
    gamma_web_url = None

    for _ in range(48):
        time.sleep(5)
        status_resp = requests.get(f"{BASE_URL}/agent/generations/{gen_id}", headers=headers, timeout=20)
        if status_resp.status_code >= 400:
            continue

        res = status_resp.json()
        status = res.get("status")

        if status == "completed":
            export_url = res.get("exportUrl")
            gamma_obj = res.get("gamma") or {}
            gamma_web_url = gamma_obj.get("gammaUrl") or res.get("gammaUrl")
            break
        elif status == "failed":
            err_info = res.get("error") or res
            raise RuntimeError(f"Gamma generatsiyani bekor qildi: {err_info}")

    if not export_url:
        raise RuntimeError("Gamma taqdimotni tugatdi, lekin PPTX yuklash havolasi (exportUrl) olinmadi.")

    # 3. Tayyor .pptx faylni serverga yuklab olish
    dl = requests.get(export_url, stream=True, timeout=60)
    dl.raise_for_status()
    with open(output_pptx_path, "wb") as f:
        for chunk in dl.iter_content(chunk_size=65536):
            if chunk:
                f.write(chunk)

    return {
        "pptx_path": output_pptx_path,
        "gamma_url": gamma_web_url,
    }
