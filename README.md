# Skill Đoàn Tư vấn Quản lý dự án

8 người, 7 chức danh. Mỗi vị trí có skill phụ trách, cộng một skill ghi góp ý.

| Vị trí | Skill | Công cụ Excel |
|---|---|---|
| Giám đốc Ban Quản lý dự án; Phó Giám đốc Ban Quản lý dự án | `thienan-giam-doc-tvqlda` | evm, rui_ro, theo_doi_han |
| Phụ trách pháp lý dự án (tương đương Trưởng nhóm) | `thienan-phap-ly-du-an` | theo_doi_han |
| Cán bộ QLDA Hồ sơ khối lượng | `thienan-ho-so-khoi-luong` | bang_thanh_toan, boc_khoi_luong |
| Cán bộ QLDA xây dựng; Cán bộ Ban quản lý Dự án | `thienan-qlda-xay-dung` | theo_doi_han, tien_do_cpm |
| Kỹ sư QS | `thienan-qs-tvqlda` | so_thay_doi, evm, bang_thanh_toan |
| Cả phòng | `thienan-gop-y-tu-van-qlda` | |

> Phần việc từng vị trí đang suy từ tên chức danh và thông lệ ngành. Người phụ trách phòng cần duyệt và điền `shared/quy-dinh-phong.md` trước khi dùng rộng. Căn cứ pháp lý rà ngày 29/12/2026, chưa đối chiếu bản ký số.

## Cài đặt

Ứng dụng Claude: **Plugin › Thêm › Thêm marketplace**, nhập `sondev01/thienan-tu-van-qlda`.

Claude Code:

```
/plugin marketplace add sondev01/thienan-tu-van-qlda
/plugin install thienan-tu-van-qlda@thienan-tu-van-qlda
```

## Skill tốt lên như thế nào

1. Nhân viên sửa câu trả lời, skill góp ý tạo ra một dòng chuẩn.
2. Người giữ sổ dán dòng đó vào `gop-y/so-gop-y.csv`.
3. Mỗi tuần chạy `python tools/tong_hop_gop_y.py` để gom các góp ý trùng nhau.
4. Người phụ trách duyệt hoặc từ chối, ghi vào cột `trang_thai`, `nguoi_duyet`.
5. Sửa skill hoặc `shared/quy-dinh-phong.md`, chạy lại `kiem-thu/tinh-huong.md`.
6. Tăng số phiên bản, ghi `CHANGELOG.md`, đẩy lên GitHub.

Skill không tự thay đổi khi chưa duyệt.

## Sửa repo

`shared/` là bản gốc. Sửa xong chạy:

```
python tools/dong_bo.py && python tools/kiem_tra.py && python -m unittest discover tests
```

Repo để riêng tư. Không đưa giá mua, tên người, số tài khoản lên đây.
