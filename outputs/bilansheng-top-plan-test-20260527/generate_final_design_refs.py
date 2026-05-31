from __future__ import annotations

import csv
import datetime as dt
import json
import sys
import time
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "scripts"))
from generate_design_references import download_file, run_image_generation  # noqa: E402
from adplan_paths import IMAGE_GENERATION_SCRIPT  # noqa: E402


OUT = Path(__file__).resolve().parent / "design_references_final"
OUT.mkdir(parents=True, exist_ok=True)

items = [
    {
        "reference_brand": "小红书医美破圈进行时",
        "score": 68,
        "design_part": "置顶档案活动机制",
        "prompt": (
            "Create an original Chinese medical-aesthetic campaign concept board for a hair-health and hairline-care activation. "
            "Theme: 'Top Priority Hairline File' user journey. Show a trustworthy hair follicle diagnostic experience, mobile self-test, "
            "doctor Q&A, appointment conversion, recovery diary, and shareable progress card. Visual language: professional medical white, "
            "fresh follicle green, calm deep teal, subtle hair-strand line graphics, clean UI panels, realistic clinic service touchpoints. "
            "Do not use any real brand logo, real slogan, celebrity, trademarked character, or copy the layout/color system of Xiaohongshu, Dingxiang Doctor, or any known campaign. "
            "Presentation-ready advertising proposal board, detailed but clean, Chinese labels allowed as generic UI placeholders only."
        ),
    },
    {
        "reference_brand": "丁香园明星医生计划",
        "score": 66,
        "design_part": "毛囊侦探医生IP视觉",
        "prompt": (
            "Create an original IP visual design board for a professional hair-transplant doctor persona, named generically 'Follicle Detective'. "
            "The persona should feel medically credible, warm, and evidence-based, not childish. Include front/side character views, clinic consultation scene, "
            "hair follicle microscope motifs, diagnosis cards, short-form video column thumbnails, and Q&A stickers for social content. "
            "Use professional healthcare design cues: clean typography, white space, teal and green accents, precise line icons, textured hair-strand patterns. "
            "Do not use any real brand logo, Dingxiang Doctor design, cartoon mascot from existing campaigns, protected slogan, or trademarked IP. "
            "High quality concept board for a marketing proposal, 16:9 composition."
        ),
    },
    {
        "reference_brand": "雅萌x丁香医生皮肤颜究院",
        "score": 72,
        "design_part": "线下毛囊检测体验空间",
        "prompt": (
            "Create an original offline pop-up experience concept board for a hairline and scalp health consultation event. "
            "Scene: compact 'Hairline Priority Lab' in a mall, with scalp scan station, privacy consultation booth, progress wall, QR appointment kiosk, "
            "and a soft interactive light installation shaped like hair strands. Design should be premium, medical, calm, and trustworthy, avoiding cute student notebook style. "
            "Include floor zoning, materials, signage, user flow icons, and realistic rendered scene details. "
            "No real brand logo, no copied layout, no known campaign visuals, no readable copyrighted slogans."
        ),
    },
]

manifest_items = []
combined = []
for idx, item in enumerate(items, 1):
    base = f"设计参考_{item['reference_brand']}_{item['score']}_{item['design_part']}"
    prompt_path = OUT / f"{base}_PROMPT.txt"
    prompt_text = (
        f"编号：{idx}\n参考的策划案品牌：{item['reference_brand']}\n策划参考值：{item['score']}\n"
        f"设计的是哪一部分：{item['design_part']}\n\nPROMPT:\n{item['prompt']}\n"
    )
    prompt_path.write_text(prompt_text, encoding="utf-8")
    combined.append(prompt_text)
    record = {
        **item,
        "prompt_filename": prompt_path.name,
        "status": "pending",
        "image_filename": "",
        "dst_url": "",
        "error": "",
    }
    try:
        url, raw_url = run_image_generation(IMAGE_GENERATION_SCRIPT, item["prompt"], timeout=180)
        image_path = download_file(url, OUT / base)
        record.update({"status": "done", "image_filename": image_path.name, "dst_url": url, "dst_url_raw": raw_url})
    except Exception as exc:
        record.update({"status": "failed", "error": str(exc)})
    manifest_items.append(record)
    time.sleep(1)

(OUT / "设计参考图_PROMPTS.txt").write_text("\n\n" + "=" * 80 + "\n\n".join(combined), encoding="utf-8")
(OUT / "design_reference_manifest.json").write_text(
    json.dumps({"generated_at": dt.datetime.now().isoformat(timespec="seconds"), "items": manifest_items}, ensure_ascii=False, indent=2),
    encoding="utf-8",
)
with (OUT / "design_reference_manifest.csv").open("w", newline="", encoding="utf-8-sig") as f:
    writer = csv.DictWriter(f, fieldnames=list(manifest_items[0].keys()))
    writer.writeheader()
    writer.writerows(manifest_items)
zip_path = OUT / "design_reference_images.zip"
with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
    for path in OUT.iterdir():
        if path != zip_path and path.is_file():
            zf.write(path, arcname=path.name)
print(json.dumps({"out": str(OUT), "zip": str(zip_path), "items": manifest_items}, ensure_ascii=False, indent=2))
