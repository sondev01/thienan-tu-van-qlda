#!/usr/bin/env python3
"""Lập bảng diễn giải khối lượng có công thức sống.

python boc_khoi_luong.py dien_giai.csv -o khoi_luong.xlsx
Cột: ma, cong_tac, dvt, dien_giai, so_ck, dai, rong, cao, he_so  (tùy chọn: nhom, nguon)
Ô kích thước không dùng thì để trống. Khấu trừ: he_so = -1.
Kích thước mờ, thiếu, chưa rõ: ghi dấu ? (dòng tính bằng 0, tô vàng, đưa vào sheet "Cần làm rõ").
Số liệu mâu thuẫn: tính theo một số, ghi phần chênh thành dòng riêng với he_so = 0.
"""
import argparse

from openpyxl import Workbook

from xlsx_chung import (KL, NEN_NHAP, NEN_NHOM, LoiDuLieu, an_toan, chay, chu, doc_bang, ghi_canh_bao, ghi_hang,
                        hang_tieu_de, luu, so, tieu_de, trang_in)

KICH_THUOC = ["so_ck", "dai", "rong", "cao", "he_so"]


def nhom_cong_tac(bang):
    nhom = {}
    for d in bang:
        khoa = (chu(d, "nhom"), chu(d, "ma"), chu(d, "cong_tac"), chu(d, "dvt"))
        if not khoa[2] or not khoa[3]:
            raise LoiDuLieu(f"Dòng {d['_hang']}: thiếu tên công tác hoặc đơn vị tính")
        kt = ["?" if chu(d, c) == "?" else so(d, c, am=(c == "he_so")) if chu(d, c) else None for c in KICH_THUOC]
        if all(x is None for x in kt):
            raise LoiDuLieu(f"Dòng {d['_hang']}: không có kích thước nào để tính")
        kl = 1.0
        for x in kt:
            kl *= 1 if x is None else 0 if x == "?" else x
        nhom.setdefault(khoa, []).append((chu(d, "dien_giai"), kt, chu(d, "nguon"), kl))
    # Cùng mã mà khác tên/đơn vị thường là gõ nhầm, dễ làm lệch tổng.
    theo_ma = {}
    for (_, ma, ten, dvt) in nhom:
        if ma:
            theo_ma.setdefault(ma, set()).add((ten, dvt))
    canh_bao = [f"Mã {m} có nhiều tên/đơn vị khác nhau: {sorted(v)}" for m, v in theo_ma.items() if len(v) > 1]
    canh_bao += [f"{k[1]} {k[2]}: tổng khối lượng âm hoặc bằng 0" for k, v in nhom.items() if sum(x[3] for x in v) <= 0 and not any("?" in x[1] for x in v)]
    return nhom, canh_bao


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("bang")
    p.add_argument("-o", "--ra", default="khoi_luong.xlsx")
    p.add_argument("--cong-trinh", default="")
    a = p.parse_args()
    nhom, canh_bao = nhom_cong_tac(doc_bang(a.bang, ["cong_tac", "dvt"]))

    wb = Workbook()
    ct, ro = wb.active, []
    ct.title = "Diễn giải"
    tieu_de(ct, f"BẢNG DIỄN GIẢI KHỐI LƯỢNG {a.cong_trinh}".strip(), 12)
    hang_tieu_de(ct, 3, ["STT", "Mã hiệu", "Công tác / diễn giải", "ĐVT", "Số CK", "Dài", "Rộng", "Cao",
                         "Hệ số", "KL từng phần", "Tổng KL", "Nguồn (bản vẽ, trục)"],
                 [6, 13, 48, 8, 8, 9, 9, 9, 9, 13, 13, 24])
    th = wb.create_sheet("Tổng hợp")
    tieu_de(th, f"BẢNG TỔNG HỢP KHỐI LƯỢNG {a.cong_trinh}".strip(), 6)
    hang_tieu_de(th, 3, ["STT", "Nhóm", "Mã hiệu", "Công tác", "ĐVT", "Khối lượng"], [6, 22, 13, 55, 8, 15])

    h = 4
    for stt, ((ten_nhom, ma, ten, dvt), dong) in enumerate(nhom.items(), 1):
        dau, cuoi = h + 1, h + len(dong)
        ghi_hang(ct, h, [stt, an_toan(ma), an_toan(ten), dvt, None, None, None, None, None, None,
                         f"=SUM(J{dau}:J{cuoi})", None], {11: KL}, dam=True, nen=NEN_NHOM)
        ghi_hang(th, 3 + stt, [stt, an_toan(ten_nhom), an_toan(ma), an_toan(ten), dvt, f"='Diễn giải'!K{h}"], {6: KL})
        for i, (dg, kt, nguon, _) in enumerate(dong, dau):
            cho = "?" in kt or 0 in kt
            ghi_hang(ct, i, [None, None, an_toan(dg), None, *kt, f'=IF(COUNTIF(E{i}:I{i},"~?")>0,0,PRODUCT(E{i}:I{i}))', None, an_toan(nguon)],
                     {k: "#,##0.###" for k in range(5, 10)} | {10: KL}, nen=NEN_NHAP if cho else None)
            if cho:
                thieu = [t for t, x in zip(("số cấu kiện", "dài", "rộng", "cao", "hệ số"), kt) if x == "?"]
                khac = 1.0
                for x in kt:
                    khac *= 1 if x in (None, "?", 0) else x
                ro.append((ten, dg, "Thiếu " + ", ".join(thieu) if thieu else "Đang nhân với 0, chờ xác nhận", nguon, i,
                           f"{khac:,.3f} {dvt} cho mỗi " + ("cấu kiện" if thieu == ["số cấu kiện"] else "mét" if len(thieu) == 1 and thieu[0] != "hệ số" else "đơn vị của các ô còn thiếu nhân với nhau") if thieu else f"{khac:,.3f} {dvt} nếu tính vào"))
        h = cuoi + 1
    if ro:
        r = wb.create_sheet("Cần làm rõ")
        tieu_de(r, "CẦN LÀM RÕ TRƯỚC KHI DÙNG SỐ LIỆU", 6)
        hang_tieu_de(r, 3, ["Công tác", "Diễn giải", "Vấn đề", "Ảnh hưởng", "Nguồn", "Dòng ở sheet Diễn giải"], [36, 40, 30, 32, 26, 14])
        for i, (ten, dg, vd, ng, dong_, ah) in enumerate(ro, 4):
            ghi_hang(r, i, [an_toan(ten), an_toan(dg), vd, ah, an_toan(ng), dong_])
        trang_in(r)
        canh_bao.insert(0, f"{len(ro)} dòng chưa tính vào tổng, xem sheet Cần làm rõ: " + "; ".join(dict.fromkeys(x[0] for x in ro)))
        for x in ro:
            print(f"  CẦN LÀM RÕ {x[0]} - {x[1] or 'dòng ' + str(x[4])}: {x[2]}; {x[5]}")
    trang_in(ct)
    trang_in(th, ngang=False)
    ghi_canh_bao(th, 5 + len(nhom), canh_bao, 2)
    luu(wb, a.ra)

    print(f"Đã ghi {a.ra}: {len(nhom)} công tác")
    for (_, ma, ten, dvt), dong in nhom.items():
        print(f"  {ma or '-'} | {ten} | {sum(x[3] for x in dong):,.3f} {dvt}")


if __name__ == "__main__":
    chay(main)
