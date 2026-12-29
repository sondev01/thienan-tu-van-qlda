#!/usr/bin/env python3
"""Tính tiến độ theo phương pháp đường găng (CPM), xuất Excel có sơ đồ ngang.

python tien_do_cpm.py cong_viec.csv --bat-dau 2027-01-04 --ngay-tuan 6 --nghi le.txt --han 2027-06-30 --toi-da-nguoi 40 -o tien_do.xlsx
--han: ngày hoàn thành theo hợp đồng, công cụ báo trễ, số ngày phải rút, ngày khởi công muộn nhất. --toi-da-nguoi: báo các ngày vượt số người.
Cột: ma, ten, thoi_gian, truoc   (tùy chọn: nhan_cong)
  thoi_gian: số ngày LÀM VIỆC; 0 là mốc.
  truoc: các việc đi trước, cách nhau dấu chấm phẩy: A;B FS+2;C SS+3;D FF-1  (mặc định FS)
         Chờ theo NGÀY LỊCH (bê tông đủ cường độ...) thêm chữ L: G FS+14L = nghỉ đủ 14 ngày lịch giữa hai việc
Tệp nghỉ: mỗi dòng một ngày hoặc khoảng ngày: 2027-02-04..2027-02-12
"""
import argparse
import datetime as dt
import re

from openpyxl import Workbook
from openpyxl.styles import Alignment, PatternFill
from openpyxl.utils import get_column_letter

from xlsx_chung import (LoiDuLieu, an_toan, chay, chu, doc_bang, ghi_hang, hang_tieu_de, luu, ngay, so, tieu_de, trang_in)

LIEN_HE = re.compile(r"^(.+?)(?:\s+(FS|SS|FF|SF)\s*([+-]\s*\d+)?|\s*([+-]\s*\d+))?(L)?$", re.I)


def tach_truoc(chuoi, ma_co):
    kq = []
    for phan in filter(None, (x.strip() for x in chuoi.split(";"))):
        if phan in ma_co:
            kq.append((phan, "FS", 0))
            continue
        m = LIEN_HE.match(phan)
        if not m or m.group(1).strip() not in ma_co:
            raise LoiDuLieu(f"Không hiểu việc đi trước '{phan}' (mã không tồn tại hoặc sai cú pháp)")
        tre = (m.group(3) or m.group(4) or "0").replace(" ", "")
        loai = (m.group(2) or "FS").upper()
        if m.group(5) and (loai != "FS" or int(tre) < 0):
            raise LoiDuLieu(f"'{phan}': chờ theo ngày lịch (L) chỉ dùng với FS và số dương")
        kq.append((m.group(1).strip(), loai + ("L" if m.group(5) else ""), int(tre)))
    return kq


def cpm(viec):
    """viec: {ma: (thoi_gian, [(truoc, loai, tre)])}. Trả {ma: (ES, EF, LS, LF)} và tổng thời gian."""
    sau = {m: [] for m in viec}
    bac = {m: len(t) for m, (_, t) in viec.items()}
    for m, (_, t) in viec.items():
        for i, loai, tre in t:
            sau[i].append((m, loai, tre))
    hang = [m for m in viec if bac[m] == 0]
    thu_tu, es = [], {m: 0 for m in viec}
    while hang:
        i = hang.pop(0)
        thu_tu.append(i)
        ef = es[i] + viec[i][0]
        for j, loai, tre in sau[i]:
            dj = viec[j][0]
            som = {"FS": ef + tre, "SS": es[i] + tre, "FF": ef + tre - dj, "SF": es[i] + tre - dj}[loai]
            es[j] = max(es[j], som)
            bac[j] -= 1
            if bac[j] == 0:
                hang.append(j)
    if len(thu_tu) < len(viec):
        raise LoiDuLieu("Quan hệ công việc bị vòng lặp ở: " + ", ".join(m for m in viec if m not in thu_tu))
    tong = max(es[m] + viec[m][0] for m in viec)
    ls = {m: tong - viec[m][0] for m in viec}
    for i in reversed(thu_tu):
        di = viec[i][0]
        for j, loai, tre in sau[i]:
            dj = viec[j][0]
            muon = {"FS": ls[j] - tre - di, "SS": ls[j] - tre, "FF": ls[j] + dj - tre - di, "SF": ls[j] + dj - tre}[loai]
            ls[i] = min(ls[i], muon)
    return {m: (es[m], es[m] + viec[m][0], ls[m], ls[m] + viec[m][0]) for m in viec}, tong


def giai_lich(viec, bat_dau, ngay_tuan, nghi):
    """Đổi độ trễ ngày lịch (FSL) sang ngày làm việc theo đúng ngày kết thúc việc trước, lặp đến khi ổn định."""
    tre = {(m, i): t for m, (_, tr) in viec.items() for i, loai, t in tr if loai == "FSL"}
    for _ in range(50):
        v = {m: (d, [(i, loai[:2], tre.get((m, i), t) if loai == "FSL" else t) for i, loai, t in tr]) for m, (d, tr) in viec.items()}
        kq, tong = cpm(v)
        if not tre:
            return kq, tong
        ds = lich(bat_dau, tong + 1, ngay_tuan, nghi)
        moi = {}
        for (m, i), _ in tre.items():
            goc = next(t for x, loai, t in viec[m][1] if x == i and loai == "FSL")
            xong = ds[max(kq[i][1] - 1, 0)]
            moi[m, i] = sum(xong < d <= xong + dt.timedelta(goc) for d in ds)
        if moi == tre:
            return kq, tong
        tre = moi
    raise LoiDuLieu("Không quy đổi được thời gian chờ theo ngày lịch; kiểm tra lại quan hệ công việc")


def khoi_cong_muon_nhat(viec, bat_dau, han, ngay_tuan, nghi, toi_da=365):
    """Lùi ngày khởi công từng ngày đến khi kịp hạn, giữ nguyên thời gian các việc. None nếu không tìm được."""
    for k in range(1, toi_da):
        d = bat_dau - dt.timedelta(k)
        if d.weekday() >= ngay_tuan or d in nghi:
            continue
        _, tong = giai_lich(viec, d, ngay_tuan, nghi)
        if lich(d, tong, ngay_tuan, nghi)[-1] <= han:
            return d
    return None


def doc_nghi(tep):
    kq = set()
    if tep:
        for dong in open(tep, encoding="utf-8-sig"):
            dong = dong.split("#")[0].strip()
            if dong:
                a, _, b = dong.partition("..")
                x, y = ngay(a, "ngày nghỉ"), ngay(b or a, "ngày nghỉ")
                if y < x:
                    raise LoiDuLieu(f"Khoảng nghỉ ngược: {dong}")
                while x <= y:
                    kq.add(x)
                    x += dt.timedelta(1)
    return kq


def lich(bat_dau, so_ngay, ngay_tuan, nghi):
    kq, d = [], bat_dau
    while len(kq) < max(so_ngay, 1):
        if d.weekday() < ngay_tuan and d not in nghi:
            kq.append(d)
        d += dt.timedelta(1)
    return kq


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("bang")
    p.add_argument("--bat-dau", required=True)
    p.add_argument("--ngay-tuan", type=int, choices=[5, 6, 7], default=6, help="số ngày làm mỗi tuần tính từ thứ Hai")
    p.add_argument("--nghi", help="tệp ngày nghỉ lễ, Tết")
    p.add_argument("--han", help="ngày phải hoàn thành theo hợp đồng")
    p.add_argument("--toi-da-nguoi", type=float, help="số nhân công tối đa bố trí được")
    p.add_argument("--tieu-de", default="TIẾN ĐỘ THI CÔNG")
    p.add_argument("-o", "--ra", default="tien_do.xlsx")
    a = p.parse_args()

    bang = doc_bang(a.bang, ["ma", "ten", "thoi_gian", "truoc"])
    ma = [chu(d, "ma") for d in bang]
    if "" in ma or len(set(ma)) < len(ma):
        raise LoiDuLieu("Mã công việc bị trống hoặc trùng")
    viec, nc = {}, {}
    for m, d in zip(ma, bang):
        t = so(d, "thoi_gian")
        if t != int(t):
            raise LoiDuLieu(f"{m}: thời gian phải là số ngày nguyên")
        viec[m] = (int(t), tach_truoc(chu(d, "truoc"), set(ma)))
        nc[m] = so(d, "nhan_cong", 0.0)
    nghi = doc_nghi(a.nghi)
    kq, tong = giai_lich(viec, ngay(a.bat_dau), a.ngay_tuan, nghi)
    ngay_lam = lich(ngay(a.bat_dau), tong, a.ngay_tuan, nghi)

    def ngay_bd_kt(es, ef):
        if ef == es:  # mốc: cuối ngày làm việc liền trước
            d = ngay_lam[max(es - 1, 0)]
            return d, d
        return ngay_lam[es], ngay_lam[ef - 1]

    buoc = 1 if tong <= 90 else 6 if a.ngay_tuan == 6 else a.ngay_tuan
    so_o = -(-tong // buoc) or 1
    wb = Workbook()
    ws = wb.active
    ws.title = "Tiến độ"
    tieu_de(ws, a.tieu_de, 9)
    cot = ["Mã", "Công việc", "Số ngày", "Đi trước", "Bắt đầu", "Kết thúc", "Dự trữ (ngày)", "Găng", "Nhân công"]
    hang_tieu_de(ws, 3, cot + [ngay_lam[k * buoc].strftime("%d/%m") for k in range(so_o)],
                 [9, 42, 8, 16, 12, 12, 9, 7, 9] + [3.2 if buoc == 1 else 5.5] * so_o)
    for k in range(so_o):
        ws.cell(3, 10 + k).alignment = Alignment(text_rotation=90, horizontal="center")
    do, xanh = PatternFill("solid", fgColor="C00000"), PatternFill("solid", fgColor="5B9BD5")
    for i, (m, d) in enumerate(zip(ma, bang), 4):
        es, ef, ls, _ = kq[m]
        bd, kt = ngay_bd_kt(es, ef)
        ghi_hang(ws, i, [an_toan(m), an_toan(chu(d, "ten")), viec[m][0], an_toan(chu(d, "truoc")), bd, kt, ls - es,
                         "x" if ls == es else "", nc[m] or None], {5: "dd/mm/yyyy", 6: "dd/mm/yyyy"}, dam=ls == es)
        for k in range(so_o):
            if es < (k + 1) * buoc and ef > k * buoc:
                ws.cell(i, 10 + k).fill = do if ls == es else xanh
            elif es == ef and k == max(es - 1, 0) // buoc:
                ws.cell(i, 10 + k, "◆")
    if any(nc.values()):
        h = 4 + len(ma)
        ghi_hang(ws, h, [None, "Nhân công cao nhất trong kỳ"], dam=True)
        dem = [sum(nc[m] for m in ma if kq[m][0] <= t < kq[m][1]) for t in range(tong)]
        for k in range(so_o):
            ws.cell(h, 10 + k, max(dem[k * buoc:(k + 1) * buoc])).alignment = Alignment(text_rotation=90)
        print(f"Nhân công cao nhất: {max(dem):g} người, ngày {ngay_lam[dem.index(max(dem))]:%d/%m/%Y}")
        if a.toi_da_nguoi:
            vuot = [t for t in range(tong) if dem[t] > a.toi_da_nguoi]
            doan = []
            for t in vuot:
                if doan and t == doan[-1][1] + 1:
                    doan[-1][1] = t
                else:
                    doan.append([t, t])
            for x, y in doan:
                print(f"  VƯỢT {a.toi_da_nguoi:g} người: {ngay_lam[x]:%d/%m/%Y} - {ngay_lam[y]:%d/%m/%Y}, cao nhất {max(dem[x:y + 1]):g}")
            if not doan:
                print(f"  Không ngày nào vượt {a.toi_da_nguoi:g} người")
    ws.freeze_panes = "C4"
    trang_in(ws)
    ws.print_area = f"A1:{get_column_letter(9 + so_o)}{4 + len(ma)}"
    luu(wb, a.ra)

    cuoi = ngay_lam[max(tong - 1, 0)]
    print(f"Đã ghi {a.ra}: {len(ma)} việc, {tong} ngày làm việc, {ngay_lam[0]:%d/%m/%Y} - {cuoi:%d/%m/%Y}")
    for m, d in zip(ma, bang):
        b_, k_ = ngay_bd_kt(*kq[m][:2])
        print(f"  {m} {chu(d, 'ten')}: {viec[m][0]} ngày, {b_:%d/%m}-{k_:%d/%m/%Y}, dự trữ {kq[m][2] - kq[m][0]}" + (" GĂNG" if kq[m][2] == kq[m][0] else ""))
    print("Đường găng:", " -> ".join(sorted((m for m in ma if kq[m][0] == kq[m][2]), key=lambda m: kq[m][0])))
    ss = [f"{i} -> {m}" for m in ma for i, loai, _ in viec[m][1] if loai == "SS" and kq[i][0] == kq[i][2] and kq[m][0] == kq[m][2]]
    if ss:
        print(f"Lưu ý: {'; '.join(ss)} găng vì ngày BẮT ĐẦU (quan hệ SS); rút ngắn việc trước có thể không làm việc sau xong sớm hơn")
    if not nghi:
        print("CẢNH BÁO: chưa khai báo ngày nghỉ lễ, Tết (--nghi)")
    if a.han and cuoi > ngay(a.han):
        print(f"CẢNH BÁO: chậm hạn hợp đồng {(cuoi - ngay(a.han)).days} ngày lịch, phải rút ít nhất {sum(d > ngay(a.han) for d in ngay_lam)} ngày làm việc trên đường găng "
              "(có thể nhiều hơn do chờ ngày lịch hoặc vướng Tết; sửa thời gian rồi chạy lại để kiểm)")
        som = khoi_cong_muon_nhat(viec, ngay(a.bat_dau), ngay(a.han), a.ngay_tuan, nghi)
        if som:
            print(f"  Giữ nguyên thời gian các việc thì phải khởi công muộn nhất {som:%d/%m/%Y}")
    elif a.han:
        print(f"Kịp hạn hợp đồng, dư {(ngay(a.han) - cuoi).days} ngày lịch")


if __name__ == "__main__":
    chay(main)
