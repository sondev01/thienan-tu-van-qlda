#!/usr/bin/env python3
"""Sổ thay đổi, phát sinh của dự án.

python so_thay_doi.py thay_doi.csv --gia-hd 100000 --ngay 2027-01-11 --han-thong-bao 7 -o thay_doi.xlsx
--han-thong-bao: số ngày lịch hợp đồng cho phép thông báo phát sinh. --vai chu_dau_tu khi làm cho chủ đầu tư, tư vấn quản lý dự án.
--ngan-sach, --rui-ro: in dự báo giá trị cuối và so ngân sách.
Cột: ma, noi_dung, nguon, ngay, gia_de_nghi, gia_duyet, chi_phi, so_ngay, trang_thai (moi/da_gui/duyet/tu_choi/loi_minh), da_lam (co/khong/mot_phan)
     (tùy chọn: ngay_thong_bao: ngày đã gửi thông báo bằng văn bản cho chủ đầu tư; kha_nang: % khả năng được duyệt, dùng cho dự báo cuối)
loi_minh: lỗi của nhà thầu, không đòi được; ghi để biết chi phí. Với --vai chu_dau_tu: lỗi của nhà thầu hoặc tư vấn, xem quyền đòi lại.
"""
import argparse
import datetime as dt

from openpyxl import Workbook

from xlsx_chung import (NEN_CANH_BAO, NEN_NHOM, TIEN, LoiDuLieu, an_toan, chay, chu, chuan_hoa, doc_bang, ghi_canh_bao, ghi_hang,
                        hang_tieu_de, luu, ngay, so, tieu_de, trang_in)

TEN = {"moi": "Mới ghi nhận", "da_gui": "Đã gửi, chờ duyệt", "duyet": "Đã duyệt", "tu_choi": "Bị từ chối", "loi_minh": "Lỗi của mình"}


def tong_hop(ds):
    """ds: dict có tt, dn (đề nghị), d (duyệt), cp (chi phí), lam (đã làm), ng (ngày đề nghị)."""
    cho = [x for x in ds if x["tt"] in ("moi", "da_gui")]
    return {"duyet": sum(x["d"] for x in ds if x["tt"] == "duyet"),
            "cho": sum(x["dn"] for x in cho),
            "treo": sum(x["cp"] for x in cho if x["lam"]),
            "loi": sum(x["cp"] for x in ds if x["tt"] == "loi_minh"),
            "mat": sum(x["cp"] for x in ds if x["tt"] == "tu_choi" and x["lam"]),
            "ngay_cho": sum(x["ng"] for x in cho)}


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("bang")
    p.add_argument("--gia-hd", type=float, required=True, help="giá hợp đồng gốc, chưa gồm thay đổi trong bảng")
    p.add_argument("--ngay", default=dt.date.today().isoformat())
    p.add_argument("--cho-lau", type=int, default=30, help="chờ quá số ngày này thì cảnh báo")
    p.add_argument("--han-thong-bao", type=int, help="số ngày lịch hợp đồng cho phép thông báo, kể từ ngày phát sinh")
    p.add_argument("--tran", type=float, help="trần chi phí đã làm mà chưa được duyệt")
    p.add_argument("-o", "--ra", default="thay_doi.xlsx")
    p.add_argument("--vai", choices=["nha_thau", "chu_dau_tu"], default="nha_thau")
    p.add_argument("--ngan-sach", type=float, help="ngân sách được duyệt, để so với dự báo cuối")
    p.add_argument("--rui-ro", type=float, default=0, help="khoản rủi ro cộng vào dự báo cuối")
    a = p.parse_args()
    if a.vai == "chu_dau_tu":
        TEN["loi_minh"] = "Lỗi nhà thầu, tư vấn"
    if a.gia_hd <= 0:
        p.error("giá hợp đồng phải lớn hơn 0")
    moc, ds, cb, thieu_cp = ngay(a.ngay), [], [], 0
    for d in doc_bang(a.bang, ["ma", "noi_dung", "nguon", "ngay", "gia_de_nghi", "gia_duyet", "chi_phi", "so_ngay", "trang_thai", "da_lam"]):
        tt, lam, ma = chuan_hoa(d["trang_thai"]), chuan_hoa(d["da_lam"]), chu(d, "ma")
        if tt not in TEN or lam not in ("co", "khong", "mot_phan"):
            raise LoiDuLieu(f"Dòng {d['_hang']}: trang_thai hoặc da_lam không đúng giá trị cho phép")
        if tt == "duyet" and not chu(d, "gia_duyet"):
            raise LoiDuLieu(f"Dòng {d['_hang']}: đã duyệt thì phải có gia_duyet")
        co_gia = bool(chu(d, "gia_de_nghi"))
        x = {"ma": ma, "nd": chu(d, "noi_dung"), "nguon": chu(d, "nguon"), "n": ngay(d["ngay"], f"Dòng {d['_hang']}, cột ngay"), "dn": so(d, "gia_de_nghi", 0.0, am=True),
             "d": so(d, "gia_duyet", 0.0, am=True), "cp": so(d, "chi_phi", 0.0, am=True), "ng": so(d, "so_ngay", 0.0), "tt": tt, "lam": lam != "khong"}
        x["tuoi"] = (moc - x["n"]).days
        ds.append(x)
        if tt in ("moi", "da_gui"):
            if x["lam"] and (a.vai == "nha_thau" or chu(d, "chi_phi")):
                cb.append(f"{ma}: đã làm {'một phần ' if lam == 'mot_phan' else ''}khi chưa được duyệt, chi phí " + (f"{x['cp']:,.0f}" if chu(d, "chi_phi") else "CHƯA BIẾT"))
            if x["tuoi"] > a.cho_lau:
                cb.append(f"{ma}: {'chưa gửi' if tt == 'moi' else 'chờ duyệt'} đã {x['tuoi']} ngày")
            if a.han_thong_bao is not None:
                het = x["n"] + dt.timedelta(a.han_thong_bao)
                tb = ngay(d["ngay_thong_bao"]) if chu(d, "ngay_thong_bao") else None
                if tb and tb > het:
                    cb.append(f"{ma}: đã thông báo trễ {(tb - het).days} ngày so với hạn {het:%d/%m/%Y}")
                elif not tb and moc > het:
                    cb.append(f"{ma}: QUÁ HẠN thông báo {(moc - het).days} ngày (hạn {het:%d/%m/%Y}) hoặc chưa ghi ngay_thong_bao; gửi ngay và tìm bằng chứng họ đã biết")
                elif not tb:
                    cb.append(f"{ma}: còn {(het - moc).days} ngày để thông báo, hạn {het:%d/%m/%Y}" + (", rơi vào cuối tuần hoặc 01/01, gửi trước đó" if het.weekday() > 4 or (het.month, het.day) == (1, 1) else ""))
            thieu_cp += x["lam"] and not chu(d, "chi_phi")
            if not co_gia:
                cb.append(f"{ma}: chưa có giá đề nghị")
        x["kn"] = so(d, "kha_nang") if chu(d, "kha_nang") else None
        if x["kn"] is not None and x["kn"] > 100:
            raise LoiDuLieu(f"{ma}: kha_nang là phần trăm từ 0 đến 100")
        if tt == "duyet" and chu(d, "chi_phi") and x["d"] < x["cp"]:
            cb.append(f"{ma}: giá duyệt thấp hơn chi phí {x['cp'] - x['d']:,.0f}")
    ds.sort(key=lambda x: (list(TEN).index(x["tt"]) if x["tt"] != "moi" or not x["lam"] else -1, -x["cp"]))
    k = tong_hop(ds)
    if a.tran is not None and k["treo"] > a.tran:
        cb.insert(0, f"Chi phí chưa được duyệt {k['treo']:,.0f} vượt trần {a.tran:,.0f}")

    wb = Workbook()
    ws = wb.active
    ws.title = "Sổ thay đổi"
    tieu_de(ws, f"SỔ THAY ĐỔI DỰ ÁN ĐẾN {moc:%d/%m/%Y}", 11)
    hang_tieu_de(ws, 3, ["Mã", "Nội dung", "Nguồn", "Ngày", "Giá đề nghị", "Giá duyệt", "Chi phí", "Gia hạn (ngày)", "Trạng thái", "Đã làm", "Tuổi (ngày)"],
                 [10, 46, 18, 12, 16, 16, 16, 9, 19, 9, 9])
    for i, x in enumerate(ds, 4):
        ghi_hang(ws, i, [an_toan(x["ma"]), an_toan(x["nd"]), an_toan(x["nguon"]), x["n"], x["dn"], x["d"] if x["tt"] == "duyet" else None, x["cp"],
                         x["ng"], TEN[x["tt"]], "Có" if x["lam"] else "Không", x["tuoi"]], {4: "dd/mm/yyyy", 5: TIEN, 6: TIEN, 7: TIEN},
                 nen=NEN_CANH_BAO if x["lam"] and x["tt"] in ("moi", "da_gui") else None)
    c = 3 + len(ds)
    r = lambda x: f"${x}$4:${x}${c}"  # noqa: E731
    cho = lambda x, them="": "+".join(f'SUMIFS({r(x)},{r("I")},"{TEN[t]}"{them})' for t in ("moi", "da_gui"))  # noqa: E731
    lam = f',{r("J")},"Có"'
    th = [("Giá hợp đồng gốc", a.gia_hd), ("Thay đổi đã duyệt", f'=SUMIFS({r("F")},{r("I")},"{TEN["duyet"]}")'),
          ("Giá hợp đồng hiện tại", f"=C{c + 3}+C{c + 4}"), ("Đang chờ, theo giá đề nghị", "=" + cho("E")),
          ("CHI PHÍ ĐÃ LÀM, CHƯA ĐƯỢC DUYỆT", "=" + cho("G", lam)), ("Đã làm nhưng bị từ chối", f'=SUMIFS({r("G")},{r("I")},"{TEN["tu_choi"]}"{lam})'),
          ("Chi phí do lỗi của " + ("mình" if a.vai == "nha_thau" else "nhà thầu, tư vấn"), f'=SUMIFS({r("G")},{r("I")},"{TEN["loi_minh"]}")'),
          ("Số ngày gia hạn đang chờ (cộng đơn thuần)", "=" + cho("H"))]
    for i, (t, v) in enumerate(th, c + 3):
        ghi_hang(ws, i, [None, t, v], {3: TIEN}, dam=True, nen=NEN_NHOM)
    trang_in(ws)

    print(f"Đã ghi {a.ra}: {len(ds)} thay đổi")
    print(f"  Giá hợp đồng: gốc {a.gia_hd:,.0f}, đã duyệt {k['duyet']:+,.0f}, hiện tại {a.gia_hd + k['duyet']:,.0f}")
    print(f"  Đang chờ duyệt {k['cho']:,.0f}; chi phí đã làm chưa được duyệt {k['treo']:,.0f}{f' + {thieu_cp} khoản chưa có số' if thieu_cp else ''}; đã làm bị từ chối {k['mat']:,.0f}; lỗi của mình {k['loi']:,.0f}")
    print(f"  Khi báo cáo cấp trên: giá hợp đồng là {a.gia_hd + k['duyet']:,.0f}, khoản đang chờ ghi riêng, không cộng vào")
    cho = [x for x in ds if x["tt"] in ("moi", "da_gui")]
    if a.ngan_sach is not None or any(x["kn"] is not None for x in cho):
        ky = sum(x["dn"] * (100 if x["kn"] is None else x["kn"]) / 100 for x in cho)
        cuoi = a.gia_hd + k["duyet"] + ky + a.rui_ro
        ghi_hang(ws, c + 11, [None, f"Dự báo giá trị cuối (đã duyệt {a.gia_hd + k['duyet']:,.0f} + chờ theo khả năng {ky:,.0f} + rủi ro {a.rui_ro:,.0f})", cuoi], {3: TIEN}, dam=True)
        if a.ngan_sach is not None:
            ghi_hang(ws, c + 12, [None, "Ngân sách được duyệt trừ dự báo (âm là vượt)", f"={a.ngan_sach!r}-C{c + 11}"], {3: TIEN}, dam=True)
        print(f"  Dự báo giá trị cuối: {cuoi:,.0f} = hiện tại {a.gia_hd + k['duyet']:,.0f} + đang chờ theo khả năng {ky:,.0f} + rủi ro {a.rui_ro:,.0f}"
              + (f"; so ngân sách {a.ngan_sach:,.0f}: {'VƯỢT' if cuoi > a.ngan_sach else 'còn'} {abs(cuoi - a.ngan_sach):,.0f}" if a.ngan_sach is not None else ""))
    print(f"  Gia hạn đang chờ: {k['ngay_cho']:g} ngày cộng đơn thuần (các sự kiện có thể trùng nhau, phải phân tích đường găng)")
    ghi_canh_bao(ws, c + 14, cb, 2)
    luu(wb, a.ra)


if __name__ == "__main__":
    chay(main)
