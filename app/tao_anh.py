#!/usr/bin/env python3
"""Tạo ảnh anh.png (1080x1080) từ bai-dang.md: python3 app/tao_anh.py <đường dẫn bai-dang.md>"""
import html
import re
import shutil
import subprocess
import sys
import tempfile
import zlib
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
THEMES = [("#0b3d91", "#1877f2", "#ffd43b"), ("#0f5132", "#1f9d6b", "#ffe066"),
          ("#5f1a8b", "#a23bd6", "#ffd166"), ("#8a2b06", "#e8590c", "#fff3bf")]


def parse(text):
    lines = [s.strip() for s in text.splitlines() if s.strip()]
    head = re.match(r"\W*\[(.+?)\]\s*TUYỂN\s+(.+)", lines[0] if lines else "")
    if not head:
        raise SystemExit("Dòng đầu phải có dạng: 🔥 [ĐỊA ĐIỂM] TUYỂN <VỊ TRÍ> – <THU NHẬP>")
    title, _, income = head[2].rpartition(" – ")
    if not title or "THU NHẬP" not in income.upper():
        title, income = head[2], ""
    perks = [s.lstrip("✅ ") for s in lines if s.startswith("✅")]
    # Dòng thu nhập đã nằm ở ô nổi bật; ưu tiên quyền lợi ngắn cho dễ đọc.
    perks = [p for p in perks if not (income and p.lower().startswith("thu nhập"))]
    perks = [p for p in perks if len(p) <= 80][:4]
    place = next((s.split(":", 1)[1].strip() for s in lines
                  if s.startswith("📍") and ":" in s), head[1])
    return head[1], title, income, perks, place


def page(area, title, income, perks, place, theme):
    e = html.escape
    dark, light, accent = theme
    size = 92 if len(title) <= 25 else 74 if len(title) <= 45 else 58
    items = "".join(f"<li>{e(p)}</li>" for p in perks)
    money = f'<div class="money">{e(income)}</div>' if income else ""
    return f"""<!DOCTYPE html><meta charset="utf-8"><style>
*{{margin:0;padding:0;box-sizing:border-box}}
body{{width:1080px;height:1080px;overflow:hidden;font-family:'Noto Sans',sans-serif;color:#fff}}
main{{width:1080px;height:1080px;padding:72px;display:flex;flex-direction:column;position:relative;overflow:hidden;
  background:linear-gradient(145deg,{dark},{light})}}
i{{position:absolute;border-radius:50%;background:rgba(255,255,255,.09)}}
.area{{align-self:flex-start;border:3px solid {accent};color:{accent};border-radius:50px;padding:6px 30px;font-size:32px;font-weight:700}}
.hire{{margin-top:36px;font-size:40px;font-weight:700;letter-spacing:8px}}
h1{{font-size:{size}px;line-height:1.18;font-weight:900;text-transform:uppercase}}
.money{{align-self:flex-start;margin-top:28px;background:{accent};color:{dark};border-radius:18px;padding:14px 30px;font-size:40px;font-weight:900}}
ul{{list-style:none;margin-top:36px;font-size:31px;line-height:1.35}}
li{{margin-bottom:16px;padding-left:46px;position:relative}}
li::before{{content:"✓";position:absolute;left:0;color:{accent};font-weight:900}}
footer{{margin-top:auto;border-top:2px solid rgba(255,255,255,.35);padding-top:26px;font-size:28px}}
footer b{{display:block;color:{accent};font-size:34px}}
</style><main>
<i style="width:520px;height:520px;right:-180px;top:-180px"></i><i style="width:260px;height:260px;right:-60px;bottom:120px"></i>
<div class="area">{e(area)}</div>
<div class="hire">TUYỂN DỤNG</div>
<h1>{e(title)}</h1>
{money}
<ul>{items}</ul>
<footer><b>Bình luận hoặc nhắn tin cho Page để ứng tuyển</b>{e(place)}</footer>
</main>"""


def main():
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    source = Path(sys.argv[1]).resolve()
    if source.name != "bai-dang.md" or not source.is_relative_to(ROOT):
        raise SystemExit("Chỉ nhận file bai-dang.md trong thư mục dự án")
    text = source.read_text(encoding="utf-8")
    theme = THEMES[zlib.crc32(text.split("\n", 1)[0].encode()) % len(THEMES)]
    out = source.with_name("anh.png")
    out.unlink(missing_ok=True)
    chrome = shutil.which("google-chrome") or shutil.which("chromium")
    if not chrome:
        raise SystemExit("Không tìm thấy Chrome")
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "anh.html"
        src.write_text(page(*parse(text), theme), encoding="utf-8")
        # Hồ sơ tạm riêng để không đụng vào Chrome đang mở.
        subprocess.run([chrome, "--headless=new", f"--user-data-dir={tmp}/profile",
                        "--hide-scrollbars", "--force-device-scale-factor=1",
                        "--window-size=1080,1080", f"--screenshot={out}", src.as_uri()],
                       check=True, capture_output=True, timeout=60)
    print(out)


if __name__ == "__main__":
    main()
