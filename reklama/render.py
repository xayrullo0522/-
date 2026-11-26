"""reel.html -> Instagram Reels uchun MP4 (1080x1920, 30 fps).

Foydalanish:
  python render.py --bot "@navbat_bot" --tel "+998 90 123 45 67" --salon "Navbat bot" --taklif "1 oy bepul!"
"""
import argparse
import shutil
import subprocess
import tempfile
from pathlib import Path

from playwright.sync_api import sync_playwright

BAZA = Path(__file__).resolve().parent
DAVOMIYLIK = 16.0
FPS = 30


def main() -> None:
    ap = argparse.ArgumentParser()
    ap.add_argument("--bot", default="@navbat_bot")
    ap.add_argument("--tel", default="+998 __ ___ __ __")
    ap.add_argument("--salon", default="Online navbat")
    ap.add_argument("--taklif", default="🎁 Birinchi oy — bepul!")
    ap.add_argument("--chiqish", default="online_navbat_reel.mp4")
    ap.add_argument("--musiqa", help="ixtiyoriy: fon musiqasi (mp3)")
    a = ap.parse_args()

    html = (BAZA / "reel.html").read_text(encoding="utf-8")
    for k, v in {"BOT": a.bot, "TEL": a.tel, "SALON": a.salon, "TAKLIF": a.taklif}.items():
        html = html.replace("{{" + k + "}}", v)

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        (tmp / "reel.html").write_text(html, encoding="utf-8")
        with sync_playwright() as pw:
            b = pw.chromium.launch()
            page = b.new_page(viewport={"width": 1080, "height": 1920})
            page.goto((tmp / "reel.html").as_uri())
            page.evaluate("document.fonts.ready")
            page.evaluate("document.getAnimations().forEach(x => x.pause())")
            n = int(DAVOMIYLIK * FPS)
            for i in range(n):
                t = i * 1000 / FPS
                page.evaluate("t => document.getAnimations().forEach(x => x.currentTime = t)", t)
                page.screenshot(path=str(tmp / f"f{i:04d}.png"))
                if i == int(14.5 * FPS):
                    shutil.copy(tmp / f"f{i:04d}.png", BAZA / "muqova.png")
            b.close()

        chiqish = BAZA / a.chiqish
        cmd = ["ffmpeg", "-y", "-loglevel", "error", "-framerate", str(FPS), "-i", str(tmp / "f%04d.png")]
        if a.musiqa:
            cmd += ["-i", a.musiqa, "-shortest", "-c:a", "aac", "-b:a", "160k"]
        cmd += ["-c:v", "libx264", "-pix_fmt", "yuv420p", "-crf", "18", "-preset", "medium",
                "-movflags", "+faststart", str(chiqish)]
        subprocess.run(cmd, check=True)
    print(f"Tayyor: {chiqish}")


if __name__ == "__main__":
    main()
