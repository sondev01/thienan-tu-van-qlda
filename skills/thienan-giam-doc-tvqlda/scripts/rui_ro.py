#!/usr/bin/env python3
"""Lượng hóa rủi ro dự án: giá trị kỳ vọng và mô phỏng mức dự phòng.

python rui_ro.py rui_ro.csv --du-phong 1500 -o rui_ro.xlsx
Cột: ma, rui_ro, xac_suat (%), tac_dong_thap, tac_dong_kha_di, tac_dong_cao  (tùy chọn: bien_phap, phu_trach, han, dau_hieu, khi_xay_ra, loai)
loai: rui_ro (mặc định) | chac_chan (đã hoặc chắc chắn xảy ra: tính vào chi phí) | tach_rieng (hiếm mà quá lớn, hoặc chết người:
      xử lý bằng thiết kế, bảo hiểm, hợp đồng). Để trống mà xác suất từ 90% thì coi là chac_chan.
"""
import argparse
import random

from openpyxl import Workbook

from xlsx_chung import (NEN_CANH_BAO, NEN_NHOM, TIEN, LoiDuLieu, an_toan, chay, chu, chuan_hoa, doc_bang, ghi_canh_bao, ghi_hang, hang_tieu_de, luu, so,
                        tieu_de, trang_in)


def mo_phong(rr, n, hat=2027):
    """rr: [(xác suất 0-1, thấp, khả dĩ, cao)] -> tổng thiệt hại đã sắp xếp. Rủi ro độc lập, tác động tam giác."""
    g = random.Random(hat)
    return sorted(sum(g.triangular(a, c, b) for p, a, b, c in rr if g.random() < p) for _ in range(n))


def phan_vi(x, p):
    return x[min(int(len(x) * p), len(x) - 1)]


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("bang")
    p.add_argument("--du-phong", type=float, help="dự phòng hiện có, để biết đủ ở mức nào")
    p.add_argument("--so-lan", type=int, default=20000)
    p.add_argument("-o", "--ra", default="rui_ro.xlsx")
    a = p.parse_args()
    if a.so_lan < 1000:
        p.error("cần ít nhất 1000 lần mô phỏng")
    ds, rieng, cb = [], [], []
    for d in doc_bang(a.bang, ["ma", "rui_ro", "xac_suat", "tac_dong_thap", "tac_dong_kha_di", "tac_dong_cao"]):
        x, t, k, c = (so(d, v) for v in ("xac_suat", "tac_dong_thap", "tac_dong_kha_di", "tac_dong_cao"))
        ma = chu(d, "ma")
        if x > 100 or not t <= k <= c:
            raise LoiDuLieu(f"Dòng {d['_hang']}: xác suất phải 0-100 và thấp <= khả dĩ <= cao")
        loai = chuan_hoa(d.get("loai")) or ("chac_chan" if x >= 90 else "rui_ro")
        if loai not in ("rui_ro", "chac_chan", "tach_rieng"):
            raise LoiDuLieu(f"Dòng {d['_hang']}: loai phải là rui_ro, chac_chan hoặc tach_rieng")
        bp, pt = chu(d, "bien_phap"), chu(d, "phu_trach")
        if not bp or not pt:
            cb.append(f"{ma}: thiếu biện pháp hoặc người phụ trách")
        elif "de_xuat" in chuan_hoa(bp + pt):
            cb.append(f"{ma}: biện pháp hoặc người phụ trách mới là đề xuất, chưa giao ai")
        if loai != "rui_ro":
            rieng.append((loai, ma, chu(d, "rui_ro"), x, t, k, c, bp, pt, chu(d, "han")))
            if loai == "chac_chan" and not chu(d, "loai"):
                cb.append(f"{ma}: xác suất {x:g}%, đã chuyển sang chi phí chắc chắn, không mô phỏng")
            continue
        ds.append((x / 100 * (t + k + c) / 3, ma, chu(d, "rui_ro"), x, t, k, c, chu(d, "bien_phap"), chu(d, "phu_trach"), chu(d, "han"), chu(d, "dau_hieu"), chu(d, "khi_xay_ra")))
    if not ds:
        raise LoiDuLieu("Không còn rủi ro nào để mô phỏng")
    chac = sum(x[5] for x in rieng if x[0] == "chac_chan")
    ds.sort(key=lambda x: -x[0])
    kq = mo_phong([(x[3] / 100, *x[4:7]) for x in ds], a.so_lan)
    pv = {f"P{int(q * 100)}": phan_vi(kq, q) for q in (0.5, 0.8, 0.9)}

    wb = Workbook()
    ws = wb.active
    ws.title = "Sổ rủi ro"
    tieu_de(ws, "SỔ RỦI RO DỰ ÁN", 13)
    hang_tieu_de(ws, 3, ["Mã", "Rủi ro", "Xác suất (%)", "Thấp", "Khả dĩ", "Cao", "Giá trị kỳ vọng", "% tổng", "Biện pháp làm ngay", "Phụ trách", "Hạn", "Dấu hiệu kích hoạt", "Khi xảy ra thì"],
                 [9, 44, 9, 14, 14, 14, 16, 9, 40, 18, 12, 28, 32])
    c = 3 + len(ds)
    for i, x in enumerate(ds, 4):
        ghi_hang(ws, i, [an_toan(x[1]), an_toan(x[2]), *x[3:7], f"=C{i}/100*(D{i}+E{i}+F{i})/3", f"=IF(G${c + 1}=0,0,G{i}/G${c + 1})", *map(an_toan, x[7:])],
                 {4: TIEN, 5: TIEN, 6: TIEN, 7: TIEN, 8: "0%"})
        for j in (9, 10):
            if not x[j - 2]:
                ws.cell(i, j).fill = NEN_CANH_BAO
    ghi_hang(ws, c + 1, [None, "TỔNG KỲ VỌNG", None, None, None, None, f"=SUM(G4:G{c})"], {7: TIEN}, dam=True, nen=NEN_NHOM)
    dong = [(f"Dự phòng mức {k} (mô phỏng {a.so_lan:,} lần)", v) for k, v in pv.items()] + [("Xấu nhất nếu mọi rủi ro cùng xảy ra", sum(x[6] for x in ds))]
    muc = None
    if a.du_phong is not None:
        muc = sum(v <= a.du_phong for v in kq) / len(kq)
        dong.append((f"Dự phòng hiện có (đủ trong {muc * 100:.0f}% trường hợp)", a.du_phong))
    if chac:
        dong.append(("Chi phí chắc chắn, phải đưa vào giá vốn (mức khả dĩ)", chac))
        if a.du_phong is not None:
            con = a.du_phong - chac
            muc2 = sum(v <= con for v in kq) / len(kq)
            dong.append((f"Dự phòng còn lại nếu phải trả luôn các khoản chắc chắn (đủ trong {muc2 * 100:.0f}% trường hợp)", con))
        dong += [(f"Tổng cần: chi phí chắc chắn + dự phòng {q}", chac + pv[q]) for q in ("P80", "P90")]
    for i, (t, v) in enumerate(dong, c + 3):
        ghi_hang(ws, i, [None, t, None, None, None, None, v], {7: TIEN}, dam=True)
    ws.cell(c + 4 + len(dong), 2, "Kết quả mô phỏng là số tĩnh; đổi dữ liệu thì chạy lại. Giả định các rủi ro độc lập.")

    if rieng:
        r = wb.create_sheet("Tách riêng")
        tieu_de(r, "KHÔNG ĐƯA VÀO DỰ PHÒNG", 10)
        hang_tieu_de(r, 3, ["Loại", "Mã", "Nội dung", "Xác suất (%)", "Thấp", "Khả dĩ", "Cao", "Biện pháp", "Phụ trách", "Hạn"],
                     [24, 9, 44, 9, 14, 14, 14, 40, 18, 12])
        for i, x in enumerate(sorted(rieng), 4):
            ghi_hang(r, i, [{"chac_chan": "Đưa vào chi phí", "tach_rieng": "Phải ngăn, không chấp nhận"}[x[0]], *map(an_toan, x[1:])], {5: TIEN, 6: TIEN, 7: TIEN})
        trang_in(r)
    print(f"Đã ghi {a.ra}: {len(ds)} rủi ro, tổng kỳ vọng {sum(x[0] for x in ds):,.0f}")
    print("  " + "; ".join(f"{k} {v:,.0f}" for k, v in pv.items()) + (f"; dự phòng {a.du_phong:,.0f} đủ trong {muc * 100:.0f}% trường hợp" if muc is not None else ""))
    if chac:
        print(f"  Chi phí chắc chắn {chac:,.0f}: tổng cần nếu dự phòng P80 là {chac + pv['P80']:,.0f}, P90 là {chac + pv['P90']:,.0f}"
              + (f"; lấy dự phòng trả luôn thì còn {con:,.0f}, đủ trong {muc2 * 100:.0f}% trường hợp" if a.du_phong is not None else ""))
    for x in ds[:5]:
        print(f"  {x[1]} {x[2]}: kỳ vọng {x[0]:,.0f}, xấu nhất {x[6]:,.0f}")
    if a.du_phong is not None:
        for q in ("P80", "P90"):
            if 0 <= a.du_phong - pv[q] < 0.05 * pv[q]:
                cb.append(f"Dự phòng chỉ vừa sát {q} ({pv[q]:,.0f}); ước thấp một chút là không còn đủ")
    if chac:
        cb.append(f"Khoản chắc chắn tính theo mức khả dĩ; có thể từ {sum(x[4] for x in rieng if x[0] == 'chac_chan'):,.0f} đến {sum(x[6] for x in rieng if x[0] == 'chac_chan'):,.0f}")
    for x in ds:
        if x[6] > 2 * pv["P80"]:
            cb.append(f"{x[1]}: tác động xấu nhất {x[6]:,.0f} vượt xa mức dự phòng; xử lý bằng bảo hiểm, hợp đồng hoặc né tránh")
    ghi_canh_bao(ws, c + 6 + len(dong), cb, 2)
    trang_in(ws)
    luu(wb, a.ra)


if __name__ == "__main__":
    chay(main)
