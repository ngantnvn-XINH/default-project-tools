# -*- coding: utf-8 -*-
"""Xuat bao cao HTML truc quan tu file BC Hoan thue (P4)."""
import sys, html
from datetime import datetime
from pathlib import Path
import openpyxl

SRC = Path(r"C:\Users\Admin\OneDrive\Desktop\BC TRUOC HOAN P4 -thang 10.xlsx")
OUT_DIR = Path(r"C:\Users\Admin\OneDrive\Documents\Default Project\output")

# cot du lieu (chi so 0 tu cot A)
COL = dict(stt=0, noidung=1, mst=2, ten=3, mathang=4, tuky=5, denky=6,
           ngay_de_nghi=7, ngay_nhan_ho_so=8, so_tien_de_nghi=9,
           so_qd_kt=10, ngay_qd_kt=11, tuky_qd=12, denky_qd=13,
           so_qd_xu_ly=14, ngay_qd_xu_ly=15, so_qd_hoan=16, ngay_qd_hoan=17,
           tien_hoan=18, chuyen_khau_tru=19, khong_duoc_khau_tru=20,
           truy_thu=21, phat_cham_nop=22, ghi_chu=23, vi_pham=24, don_vi=25)

MONEY_COLS = ["so_tien_de_nghi", "tien_hoan", "chuyen_khau_tru",
              "khong_duoc_khau_tru", "truy_thu", "phat_cham_nop"]


def fmt_money(v):
    if v is None or v == "":
        return "—"
    try:
        return f"{int(round(float(v))):,}".replace(",", ".")
    except (TypeError, ValueError):
        return html.escape(str(v))


def fmt_date(v):
    if v is None or v == "":
        return "—"
    if isinstance(v, datetime):
        return v.strftime("%d/%m/%Y")
    return html.escape(str(v))


def cell(row, key):
    v = row[COL[key]]
    return v


def main():
    wb = openpyxl.load_workbook(SRC, data_only=True)
    ws = wb["Sheet1"]

    # tim dong tieu de STT
    header_row = None
    for r in range(1, 30):
        if ws.cell(r, 1).value == "STT":
            header_row = r
            break
    if header_row is None:
        sys.exit("Khong tim thay dong tieu de STT")

    # lay thong tin tieu de
    title = ws.cell(4, 1).value or ""
    period = ws.cell(5, 1).value or ""
    unit_note = "Đơn vị tính: đồng"

    # doc du lieu: bo qua cac dong tieu de (nam trong vung gop cua o STT)
    header_end = header_row
    for m in ws.merged_cells.ranges:
        if m.min_col == 1 and m.min_row == header_row:
            header_end = max(header_end, m.max_row)
    rows = []
    for r in range(header_end + 1, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, 27)]
        # dong du lieu phai co MST (cot C) va ten doanh nghiep (cot D)
        if vals[2] is not None and str(vals[2]).strip() != "" and \
           vals[3] is not None and str(vals[3]).strip() != "":
            rows.append(vals)

    # thong ke
    def total(key):
        s = 0
        for row in rows:
            v = row[COL[key]]
            if isinstance(v, (int, float)):
                s += v
        return s

    stats = {k: total(k) for k in MONEY_COLS}
    n_cases = len(rows)

    # ---- tao HTML ----
    def esc(v):
        return html.escape(str(v)) if v is not None else "—"

    # bang chi tiet
    detail_rows = []
    for row in rows:
        stt = row[COL["stt"]]
        stt_html = f'<td class="c">{esc(stt) if stt is not None else "—"}</td>'
        tds = [
            stt_html,
            f'<td>{esc(row[COL["noidung"]])}</td>',
            f'<td class="c mono">{esc(row[COL["mst"]])}</td>',
            f'<td class="name">{esc(row[COL["ten"]])}</td>',
            f'<td>{esc(row[COL["mathang"]])}</td>',
            f'<td class="c">{esc(row[COL["tuky"]])} – {esc(row[COL["denky"]])}</td>',
            f'<td class="c">{fmt_date(row[COL["ngay_de_nghi"]])}</td>',
            f'<td class="c">{fmt_date(row[COL["ngay_nhan_ho_so"]])}</td>',
            f'<td class="num">{fmt_money(row[COL["so_tien_de_nghi"]])}</td>',
            f'<td class="c">{esc(row[COL["so_qd_kt"]])}</td>',
            f'<td class="c">{fmt_date(row[COL["ngay_qd_kt"]])}</td>',
            f'<td class="c">{esc(row[COL["tuky_qd"]])} – {esc(row[COL["denky_qd"]])}</td>',
            f'<td class="c">{esc(row[COL["so_qd_xu_ly"]])}</td>',
            f'<td class="c">{fmt_date(row[COL["ngay_qd_xu_ly"]])}</td>',
            f'<td class="c">{esc(row[COL["so_qd_hoan"]])}</td>',
            f'<td class="c">{fmt_date(row[COL["ngay_qd_hoan"]])}</td>',
            f'<td class="num ok">{fmt_money(row[COL["tien_hoan"]])}</td>',
            f'<td class="num">{fmt_money(row[COL["chuyen_khau_tru"]])}</td>',
            f'<td class="num warn">{fmt_money(row[COL["khong_duoc_khau_tru"]])}</td>',
            f'<td class="num">{fmt_money(row[COL["truy_thu"]])}</td>',
            f'<td class="num">{fmt_money(row[COL["phat_cham_nop"]])}</td>',
            f'<td class="note">{esc(row[COL["ghi_chu"]])}</td>',
            f'<td>{esc(row[COL["vi_pham"]])}</td>',
            f'<td class="c">{esc(row[COL["don_vi"]])}</td>',
        ]
        detail_rows.append("<tr>" + "".join(tds) + "</tr>")

    # bieu do so sanh: de nghi hoan vs hoan tra vs chuyen khau tru vs khong duoc khau tru
    max_val = max([stats["so_tien_de_nghi"], stats["tien_hoan"],
                   stats["chuyen_khau_tru"], stats["khong_duoc_khau_tru"]] + [1])
    bar_items = [
        ("Số tiền đề nghị hoàn", stats["so_tien_de_nghi"], "#1d4ed8"),
        ("Đã hoàn trả NNT", stats["tien_hoan"], "#16a34a"),
        ("Chuyển khấu trừ kỳ sau", stats["chuyen_khau_tru"], "#f59e0b"),
        ("Không được khấu trừ", stats["khong_duoc_khau_tru"], "#dc2626"),
    ]
    bars_html = ""
    for label, val, color in bar_items:
        pct = val / max_val * 100
        bars_html += f"""
        <div class="bar-row">
          <div class="bar-label">{label}</div>
          <div class="bar-track"><div class="bar-fill" style="width:{pct:.1f}%;background:{color}"></div></div>
          <div class="bar-val" style="color:{color}">{fmt_money(val)}</div>
        </div>"""

    # theo doanh nghiep
    per_co_html = ""
    for row in rows:
        ten = esc(row[COL["ten"]])
        mst = esc(row[COL["mst"]])
        de_nghi = row[COL["so_tien_de_nghi"]] or 0
        hoan = row[COL["tien_hoan"]] or 0
        try:
            de_nghi = float(de_nghi); hoan = float(hoan)
        except (TypeError, ValueError):
            de_nghi = hoan = 0
        pct = (hoan / de_nghi * 100) if de_nghi else 0
        per_co_html += f"""
        <div class="co-item">
          <div class="co-head"><span class="co-name">{ten}</span><span class="co-mst">MST {mst}</span></div>
          <div class="co-track"><div class="co-fill" style="width:{min(pct,100):.1f}%"></div></div>
          <div class="co-nums">Hoàn trả <b>{fmt_money(hoan)}</b> / Đề nghị <b>{fmt_money(de_nghi)}</b>
            <span class="co-pct">({pct:.1f}%)</span></div>
        </div>"""

    html_doc = f"""<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Báo cáo kết quả kiểm tra hoàn thuế – {esc(period)}</title>
<style>
  :root {{ --blue:#1d4ed8; --dark:#0f172a; --line:#e2e8f0; }}
  * {{ box-sizing:border-box; }}
  body {{ font-family:'Segoe UI',Arial,sans-serif; margin:0; background:#f1f5f9; color:#0f172a; }}
  .wrap {{ max-width:1500px; margin:0 auto; padding:24px; }}
  .header {{ background:linear-gradient(135deg,#1e3a8a,#1d4ed8); color:#fff; border-radius:14px;
             padding:28px 32px; margin-bottom:20px; box-shadow:0 4px 14px rgba(30,58,138,.25); }}
  .header .org {{ text-align:center; font-weight:700; letter-spacing:.5px; }}
  .header .org small {{ display:block; font-weight:400; opacity:.85; margin-top:2px; }}
  .header h1 {{ text-align:center; font-size:21px; margin:14px 0 6px; line-height:1.45; }}
  .header .meta {{ text-align:center; opacity:.9; font-size:14px; }}
  .cards {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(200px,1fr)); gap:14px; margin-bottom:20px; }}
  .card {{ background:#fff; border-radius:12px; padding:16px 18px; box-shadow:0 1px 4px rgba(15,23,42,.08);
           border-top:4px solid var(--blue); }}
  .card .lbl {{ font-size:12.5px; color:#64748b; text-transform:uppercase; letter-spacing:.4px; }}
  .card .val {{ font-size:20px; font-weight:700; margin-top:6px; }}
  .card.green {{ border-top-color:#16a34a; }} .card.green .val {{ color:#16a34a; }}
  .card.amber {{ border-top-color:#f59e0b; }} .card.amber .val {{ color:#d97706; }}
  .card.red {{ border-top-color:#dc2626; }} .card.red .val {{ color:#dc2626; }}
  .card.navy {{ border-top-color:#0f172a; }} .card.navy .val {{ color:#0f172a; }}
  .panel {{ background:#fff; border-radius:12px; padding:20px 22px; margin-bottom:20px;
            box-shadow:0 1px 4px rgba(15,23,42,.08); }}
  .panel h2 {{ font-size:16px; margin:0 0 16px; color:#1e3a8a; border-left:4px solid var(--blue);
               padding-left:10px; }}
  .bar-row {{ display:grid; grid-template-columns:220px 1fr 150px; gap:12px; align-items:center; margin-bottom:12px; }}
  .bar-label {{ font-size:13.5px; color:#334155; }}
  .bar-track {{ background:#eef2f7; border-radius:6px; height:22px; overflow:hidden; }}
  .bar-fill {{ height:100%; border-radius:6px; }}
  .bar-val {{ text-align:right; font-weight:700; font-size:13.5px; }}
  .co-item {{ margin-bottom:16px; }}
  .co-head {{ display:flex; justify-content:space-between; font-size:13.5px; margin-bottom:5px; }}
  .co-name {{ font-weight:600; }} .co-mst {{ color:#64748b; }}
  .co-track {{ background:#eef2f7; border-radius:6px; height:14px; overflow:hidden; }}
  .co-fill {{ height:100%; background:linear-gradient(90deg,#16a34a,#22c55e); border-radius:6px; }}
  .co-nums {{ font-size:12.5px; color:#475569; margin-top:4px; }}
  .co-pct {{ color:#16a34a; font-weight:700; }}
  .table-scroll {{ overflow-x:auto; }}
  table {{ border-collapse:collapse; width:100%; font-size:12.5px; min-width:1400px; }}
  th, td {{ border:1px solid #cbd5e1; padding:7px 9px; vertical-align:top; }}
  thead th {{ background:#1e3a8a; color:#fff; text-align:center; font-weight:600; }}
  thead tr:nth-child(2) th {{ background:#2b4ea2; }}
  tbody tr:nth-child(even) {{ background:#f8fafc; }}
  tbody tr:hover {{ background:#eff6ff; }}
  td.c {{ text-align:center; }} td.num {{ text-align:right; font-variant-numeric:tabular-nums; white-space:nowrap; }}
  td.num.ok {{ color:#16a34a; font-weight:600; }} td.num.warn {{ color:#dc2626; }}
  td.name {{ font-weight:600; min-width:200px; }} td.note {{ min-width:180px; color:#475569; }}
  td.mono {{ font-family:Consolas,monospace; }}
  .footer {{ text-align:center; color:#94a3b8; font-size:12px; margin-top:24px; }}
  @media print {{ body {{ background:#fff; }} .panel,.card {{ box-shadow:none; border:1px solid var(--line); }} }}
</style>
</head>
<body>
<div class="wrap">
  <div class="header">
    <div class="org">CỤC THUẾ<small>THUẾ THÀNH PHỐ HỒ CHÍ MINH</small></div>
    <h1>{esc(title)}</h1>
    <div class="meta">{esc(period)} &nbsp;|&nbsp; {esc(unit_note)}</div>
  </div>

  <div class="cards">
    <div class="card navy"><div class="lbl">Số vụ</div><div class="val">{n_cases}</div></div>
    <div class="card"><div class="lbl">Tổng đề nghị hoàn</div><div class="val">{fmt_money(stats['so_tien_de_nghi'])}</div></div>
    <div class="card green"><div class="lbl">Đã hoàn trả NNT</div><div class="val">{fmt_money(stats['tien_hoan'])}</div></div>
    <div class="card amber"><div class="lbl">Chuyển khấu trừ kỳ sau</div><div class="val">{fmt_money(stats['chuyen_khau_tru'])}</div></div>
    <div class="card red"><div class="lbl">Không được khấu trừ</div><div class="val">{fmt_money(stats['khong_duoc_khau_tru'])}</div></div>
    <div class="card red"><div class="lbl">Truy thu &amp; phạt/chậm nộp</div><div class="val">{fmt_money(stats['truy_thu'] + stats['phat_cham_nop'])}</div></div>
  </div>

  <div class="panel">
    <h2>Tổng quan kết quả xử lý</h2>
    {bars_html}
  </div>

  <div class="panel">
    <h2>Tỷ lệ hoàn trả theo doanh nghiệp</h2>
    {per_co_html}
  </div>

  <div class="panel">
    <h2>Bảng chi tiết</h2>
    <div class="table-scroll">
    <table>
      <thead>
        <tr>
          <th rowspan="2">STT</th>
          <th rowspan="2">Nội dung</th>
          <th colspan="7">Thông tin chung</th>
          <th colspan="3">Thông tin ban hành QĐ kiểm tra</th>
          <th colspan="10">Kết quả xử lý</th>
          <th rowspan="2">Hành vi vi phạm</th>
          <th rowspan="2">Đơn vị</th>
        </tr>
        <tr>
          <th>MST</th><th>Tên doanh nghiệp</th><th>Mặt hàng / Mã dự án</th>
          <th>Thời kỳ đề nghị hoàn</th><th>Ngày đề nghị hoàn</th><th>Ngày nhận đủ hồ sơ</th>
          <th>Số tiền đề nghị hoàn</th>
          <th>Số QĐ kiểm tra</th><th>Ngày QĐ kiểm tra</th><th>Thời kỳ trên QĐ</th>
          <th>Số QĐ xử lý / KL xử lý</th><th>Ngày QĐ xử lý / KL</th>
          <th>Số QĐ hoàn trả</th><th>Ngày QĐ</th>
          <th>Số tiền hoàn trả NNT</th><th>Thuế chuyển khấu trừ kỳ sau</th>
          <th>Số thuế không được khấu trừ</th><th>Số truy thu</th>
          <th>Phạt &amp; chậm nộp</th><th>Ghi chú</th>
        </tr>
      </thead>
      <tbody>
        {''.join(detail_rows)}
      </tbody>
    </table>
    </div>
  </div>

  <div class="footer">Nguồn: {esc(SRC.name)} — xuất lúc {datetime.now().strftime('%d/%m/%Y %H:%M')}</div>
</div>
</body>
</html>"""

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out = OUT_DIR / f"BC_TRUOC_HOAN_P4_thang10_{ts}.html"
    out.write_text(html_doc, encoding="utf-8")
    print(f"OK: {out}")
    print(f"So vu: {n_cases}")
    for k in MONEY_COLS:
        print(f"  {k}: {fmt_money(stats[k])}")


if __name__ == "__main__":
    main()
