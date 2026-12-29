#!/usr/bin/env python3
"""Giá trị thu được (EVM) của một dự án theo kỳ và theo hạng mục, kèm đường cong S.

python evm.py ke_hoach.csv thuc_te.csv --gia-hd 12000 -o evm.xlsx
ke_hoach.csv: ma, ten, gia_von_kh, bat_dau, ket_thuc
thuc_te.csv : ngay, ma, pct_tt, chi_phi     (lũy kế đến ngày báo cáo; tùy chọn: dieu_chinh, ly_do)
   dieu_chinh: cộng hoặc trừ vào chi phí sổ sách, cũng lũy kế. Đặt cọc hàng chưa về: số âm; nợ chưa ghi sổ: số dương
"""
import argparse
import datetime as dt

from openpyxl import Workbook
from openpyxl.chart import Reference, ScatterChart, Series

from xlsx_chung import (NEN_CANH_BAO, NEN_NHOM, TIEN, LoiDuLieu, an_toan, chay, chu, doc_bang, ghi_canh_bao, ghi_hang, hang_tieu_de,
                        luu, ngay, so, tieu_de, trang_in)


def ty_le_kh(bd, kt, d):
    """Phần kế hoạch phải xong đến hết ngày d, phân bổ đều."""
    return min(max((d - bd).days + 1, 0) / ((kt - bd).days + 1), 1)


def chi_so(bac, pv, ev, ac):
    cpi = ev / ac if ac else None
    spi = ev / pv if pv else None
    eac = ac if ev >= bac else bac / cpi if cpi else ac + bac - ev
    con_tien = bac - ac
    tcpi = (bac - ev) / con_tien if con_tien > 0 and ev < bac else None
    return cpi, spi, eac, tcpi


def du_bao(muc, tong_kh, ky):
    """muc: [(giá vốn gốc, EV, AC)]; ky: [(ngày, PV, EV, AC)]. Các cách dự báo giá vốn cuối."""
    ev, ac = ky[-1][2], ky[-1][3]
    kq = [("Phần còn lại đúng giá vốn gốc", ac + tong_kh - ev),
          ("Từng hạng mục giữ hiệu quả của chính nó (dưới 25% khối lượng thì tính theo kế hoạch)", sum(c + (g - e) * (c / e if e >= 0.25 * g and c > 0 else 1) for g, e, c in muc)),
          ("Cả dự án giữ hiệu quả từ đầu đến nay", ac + (tong_kh - ev) * ac / ev if ev and ac else ac + tong_kh - ev)]
    if len(ky) > 1 and ev > ky[-2][2] and ac > ky[-2][3]:
        kq.append(("Giữ hiệu quả của kỳ gần nhất", ac + (tong_kh - ev) * (ac - ky[-2][3]) / (ev - ky[-2][2])))
    return kq


def cuoi_thang(a, b):
    d = a
    while d < b:
        sau = (d.replace(day=1) + dt.timedelta(32)).replace(day=1)
        d = sau - dt.timedelta(1)
        if d < b:
            yield d
        d = sau


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("ke_hoach")
    p.add_argument("thuc_te")
    p.add_argument("--gia-hd", type=float, help="giá hợp đồng chưa VAT, để tính lãi")
    p.add_argument("-o", "--ra", default="evm.xlsx")
    a = p.parse_args()

    kh = {}
    for d in doc_bang(a.ke_hoach, ["ma", "ten", "gia_von_kh", "bat_dau", "ket_thuc"]):
        ma, b, k = chu(d, "ma"), ngay(d["bat_dau"]), ngay(d["ket_thuc"])
        if not ma or ma in kh or k < b:
            raise LoiDuLieu(f"Dòng {d['_hang']}: mã trống, trùng, hoặc ngày kết thúc trước ngày bắt đầu")
        kh[ma] = (chu(d, "ten"), so(d, "gia_von_kh"), b, k)
    bac = sum(v[1] for v in kh.values())
    if bac <= 0:
        raise LoiDuLieu("Tổng giá vốn kế hoạch phải lớn hơn 0")
    tt, dc, ly_do = {}, {}, {}
    for d in doc_bang(a.thuc_te, ["ngay", "ma", "pct_tt", "chi_phi"]):
        ma, n, pct = chu(d, "ma"), ngay(d["ngay"]), so(d, "pct_tt")
        if ma not in kh:
            raise LoiDuLieu(f"Dòng {d['_hang']}: mã {ma} không có trong kế hoạch")
        if pct > 100 or ma in tt.get(n, {}):
            raise LoiDuLieu(f"Dòng {d['_hang']}: phần trăm trên 100 hoặc mã {ma} lặp trong cùng ngày")
        x = so(d, "dieu_chinh", 0.0, am=True)
        if so(d, "chi_phi") + x < 0:
            raise LoiDuLieu(f"Dòng {d['_hang']}: điều chỉnh làm chi phí âm")
        tt.setdefault(n, {})[ma] = (pct, so(d, "chi_phi") + x)
        dc[n, ma], ly_do[n, ma] = x, chu(d, "ly_do")

    cb, hien, ky = [], {m: (0.0, 0.0) for m in kh}, []
    for n in sorted(tt):
        for m in kh:
            if m in tt[n]:
                moi = tt[n][m]
                if moi[0] < hien[m][0] or moi[1] < hien[m][1]:
                    cb.append(f"{m} ngày {n:%d/%m/%Y}: số lũy kế giảm so với kỳ trước, kiểm tra lại")
                hien[m] = moi
            elif hien[m] != (0.0, 0.0) and hien[m][0] < 100:
                cb.append(f"{m} ngày {n:%d/%m/%Y}: không có số liệu, đang dùng số kỳ trước")
            elif kh[m][2] <= n and hien[m] == (0.0, 0.0) and n == max(tt):
                cb.append(f"{m} {kh[m][0]}: đã đến ngày bắt đầu {kh[m][2]:%d/%m/%Y} mà chưa có số liệu, đang tính là chưa làm")
        ky.append((n, sum(v[1] * ty_le_kh(v[2], v[3], n) for v in kh.values()),
                   sum(kh[m][1] * hien[m][0] / 100 for m in kh), sum(x[1] for x in hien.values())))
    cuoi = ky[-1][0]

    wb = Workbook()
    ws = wb.active
    ws.title = "Theo kỳ"
    tieu_de(ws, "GIÁ TRỊ THU ĐƯỢC THEO KỲ", 9)
    ghi_hang(ws, 2, ["Giá vốn gốc", bac, "Giá hợp đồng", a.gia_hd], {2: TIEN, 4: TIEN})
    hang_tieu_de(ws, 4, ["Ngày", "Kế hoạch (PV)", "Làm được (EV)", "Chi phí (AC)", "CPI", "SPI", "Dự báo giá vốn", "TCPI", "Lãi dự báo"],
                 [13, 18, 18, 18, 9, 9, 18, 9, 18])
    for i, (n, pv, ev, ac) in enumerate(ky, 5):
        ghi_hang(ws, i, [n, pv, ev, ac, f'=IF(D{i}=0,"",C{i}/D{i})', f'=IF(B{i}=0,"",C{i}/B{i})',
                         f"=IF(C{i}>=$B$2,D{i},IF(OR(C{i}=0,D{i}=0),D{i}+$B$2-C{i},$B$2/E{i}))",
                         f'=IF(OR($B$2<=D{i},C{i}>=$B$2),"",($B$2-C{i})/($B$2-D{i}))', f"=$D$2-G{i}" if a.gia_hd else None],
                 {1: "dd/mm/yyyy", 2: TIEN, 3: TIEN, 4: TIEN, 5: "0.00", 6: "0.00", 7: TIEN, 8: "0.00", 9: TIEN})

    hm = wb.create_sheet("Theo hạng mục")
    tieu_de(hm, f"THEO HẠNG MỤC ĐẾN {cuoi:%d/%m/%Y}", 11)
    hang_tieu_de(hm, 3, ["Mã", "Hạng mục", "Giá vốn gốc", "% KH", "% TT", "PV", "EV", "AC", "Lệch chi phí (EV-AC)", "Lệch tiến độ (EV-PV)", "CPI"],
                 [12, 36, 17, 8, 8, 17, 17, 17, 18, 18, 8])
    ct = []
    for m, (ten, g, b, k) in kh.items():
        ct.append((g * hien[m][0] / 100 - hien[m][1], m, ten, g, ty_le_kh(b, k, cuoi) * 100, *hien[m]))
    ct.sort(key=lambda x: x[0])
    for i, (cv, m, ten, g, pk, pt, ac) in enumerate(ct, 4):
        ghi_hang(hm, i, [an_toan(m), an_toan(ten), g, pk, pt, f"=C{i}*D{i}/100", f"=C{i}*E{i}/100", ac, f"=G{i}-H{i}", f"=G{i}-F{i}",
                         f'=IF(H{i}=0,"",G{i}/H{i})'], {3: TIEN, 4: "0.0", 5: "0.0", 6: TIEN, 7: TIEN, 8: TIEN, 9: TIEN, 10: TIEN, 11: "0.00"})
        if cv < 0:
            hm.cell(i, 9).fill = NEN_CANH_BAO
    c = 3 + len(ct)
    ghi_hang(hm, c + 1, [None, "TỔNG"] + [f"=SUM({x}4:{x}{c})" if x in "CFGHIJ" else f'=IF(H{c + 1}=0,"",G{c + 1}/H{c + 1})' if x == "K" else None
                                          for x in "CDEFGHIJK"], {k: TIEN for k in (3, 6, 7, 8, 9, 10)} | {11: "0.00"}, dam=True, nen=NEN_NHOM)

    db = du_bao([(g, g * hien[m][0] / 100, hien[m][1]) for m, (_, g, *_) in kh.items()], bac, ky)
    dbs = wb.create_sheet("Dự báo cuối kỳ")
    tieu_de(dbs, f"DỰ BÁO KHI HOÀN THÀNH, SỐ LIỆU ĐẾN {cuoi:%d/%m/%Y}", 3)
    hang_tieu_de(dbs, 3, ["Giả định cho phần việc còn lại", "Giá vốn cuối", "Lãi (+) / lỗ (-)"], [52, 20, 20])
    for i, (t, v) in enumerate([("Kế hoạch gốc", bac), *db], 4):
        ghi_hang(dbs, i, [t, v, a.gia_hd - v if a.gia_hd else None], {2: TIEN, 3: TIEN})
    moi_nhat = {m: max(n for n, x in dc if x == m) for _, m in dc}
    sua = [(m, dc[n, m], ly_do[n, m]) for m, n in moi_nhat.items() if dc[n, m]]
    if sua:
        h = 5 + len(db)
        ghi_hang(dbs, h + 1, ["Đã điều chỉnh so với sổ kế toán", "Số tiền", "Lý do"], dam=True, nen=NEN_NHOM)
        for i, (m, x, ld) in enumerate(sua, h + 2):
            ghi_hang(dbs, i, [an_toan(f"{m} {kh[m][0]}"), x, an_toan(ld)], {2: TIEN})

    s = wb.create_sheet("Đường cong S")
    hang_tieu_de(s, 1, ["Ngày", "Kế hoạch", "Làm được", "Chi phí"], [13, 16, 16, 16])
    bd, kt = min(v[2] for v in kh.values()), max(v[3] for v in kh.values())
    tra = {n: (ev, ac) for n, _, ev, ac in ky}
    moc = sorted({bd, kt, *cuoi_thang(bd, kt), *tra})
    for i, d in enumerate(moc, 2):
        ghi_hang(s, i, [d, sum(v[1] * ty_le_kh(v[2], v[3], d) for v in kh.values()), *(tra.get(d) or (None, None))],
                 {1: "dd/mm/yy", 2: TIEN, 3: TIEN, 4: TIEN})
    bd_ = ScatterChart()
    bd_.title, bd_.height, bd_.width, bd_.dispBlanksAs = "Đường cong S (lũy kế)", 10, 22, "span"
    bd_.style = 13
    for c_ in (2, 3, 4):
        bd_.series.append(Series(Reference(s, min_col=c_, min_row=1, max_row=1 + len(moc)),
                                 Reference(s, min_col=1, min_row=2, max_row=1 + len(moc)), title_from_data=True))
    bd_.x_axis.number_format, bd_.x_axis.majorUnit = "dd/mm/yy", 61
    bd_.x_axis.scaling.min, bd_.x_axis.scaling.max = ((x - dt.date(1899, 12, 30)).days for x in (moc[0], moc[-1]))
    bd_.x_axis.delete = bd_.y_axis.delete = False
    bd_.y_axis.number_format = "#,##0"
    for ser, mau in zip(bd_.series, ("7F7F7F", "2E75B6", "C00000")):
        ser.graphicalProperties.line.solidFill = mau
        ser.graphicalProperties.line.width = 28000
        ser.smooth = False
        ser.marker.symbol = "none" if mau == "7F7F7F" else "circle"
    s.add_chart(bd_, "F2")

    f = lambda x: "-" if x is None else f"{x:.2f}"  # noqa: E731
    print(f"Đã ghi {a.ra}")
    for n, pv, ev, ac in ky:
        cpi, spi, eac, tcpi = chi_so(bac, pv, ev, ac)
        print(f"  {n:%d/%m/%Y}: PV {pv:,.0f} EV {ev:,.0f} AC {ac:,.0f} | CPI {f(cpi)} SPI {f(spi)} TCPI {f(tcpi)} | dự báo giá vốn {eac:,.0f}"
              + (f", lãi {a.gia_hd - eac:,.0f}" if a.gia_hd else ""))
    print("  Dự báo giá vốn cuối: " + "; ".join(f"{t}: {v:,.0f}" + (f" (lãi {a.gia_hd - v:,.0f})" if a.gia_hd else "") for t, v in db))
    so_sach = ky[-1][3] - sum(x for _, x, _ in sua)
    print(f"  Đã làm {ky[-1][2] / bac * 100:.1f}% ngân sách, đã chi {ky[-1][3] / bac * 100:.1f}%" + (f" (theo sổ chưa chỉnh: chi {so_sach / bac * 100:.1f}%, CPI {ky[-1][2] / so_sach:.2f}"
          + (f", lãi {a.gia_hd - bac * so_sach / ky[-1][2]:,.0f}" if a.gia_hd and ky[-1][2] else "") + ")" if sua and so_sach > 0 else ""))
    if sua:
        print("  Chi phí đã điều chỉnh so với sổ: " + "; ".join(f"{m} {x:+,.0f}" for m, x, _ in sua))
    for x in ct[:3]:
        if x[0] < 0:
            print(f"  Vượt chi: {x[1]} {x[2]}: {-x[0]:,.0f}")
    if ky[-1][3] >= bac and ky[-1][2] < bac:
        cb.append("Đã chi hết giá vốn gốc mà chưa xong khối lượng")
    if ky[-1][2] < 0.1 * bac:
        cb.append("Mới dưới 10% khối lượng, dự báo theo CPI chưa đáng tin")
    if len(ky) >= 3:
        x = [chi_so(bac, *k[1:])[0] for k in ky[-3:]]
        if None not in x and x[0] > x[1] > x[2]:
            cb.append("CPI giảm ba kỳ liên tiếp")
    ghi_canh_bao(ws, 6 + len(ky), cb)
    for w in (ws, hm, dbs, s):
        trang_in(w)
    luu(wb, a.ra)


if __name__ == "__main__":
    chay(main)
