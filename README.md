# ongviet-qr4marks

Macro CorelDRAW 2022 (VBA) "Tạo điểm nhận diện thông minh" V20 — Quảng cáo và nội thất Ong Việt.

Chức năng:
- QR vector, 4 điểm nhận diện tròn (mark), mũi tên tam giác định vị (chỉ khi tạo mark).
- Mã vạch máy cắt decal (SWPBarCode, SignWorkPro), ô Mã ngẫu nhiên.
- Xuất PLT đúng định dạng máy cắt decal (SignWorkPro "Save"), có tùy chọn ghi số mã vạch, bỏ mũi tên định vị.
- Đường may nét đứt: đổi vector đang chọn thành các nét cắt rời (nét liền / hở, mm).

Cấu trúc:
- `src/Tao_Diem_Nhan_Dien_Thong_Minh_V20.bas` — mã nguồn (nhập vào dự án GMS `OngVietQR4Marks`).
- `installer/` — `OngVietQR4Marks.gms` + icon + `CAI_DAT.bat` + `HUONG_DAN.txt` để cài sang máy khác.
- `tools/swp_convert.py` — bộ chuyển HPGL Corel → định dạng SignWorkPro (tham chiếu).

Tình trạng kiểm tra: đường may mới thử trên một hình elip; xuất PLT chưa thử trên máy cắt thật;
hằng số căn tọa độ PLT (16 / 33) suy từ một job mẫu.

## V20.14 - Viền ảnh
Nút "Viền ảnh" tạo vector viền từ ảnh bitmap (tách nền theo ngưỡng, làm mịn, lọc đốm, giữ/lấp lỗ, cách mép mm, góc Tròn/Nhọn). Mã nguồn: `src/ModContour.bas` (module riêng `ModContour`, vào bằng `OVC_Show`; form `frmOVContour1` dựng bằng `OVC_SetupUI`).

## V20.15 - Chọn máy SignWorkPro / MyCut
Hàng "Máy:" ngay dưới ô Mã. MyCut: có mark = cắt bế (header `CR;SC1;MN4;TB25;...;CT1;`, gốc theo tâm mark, bỏ mark + mũi tên; chia pass = xuất nguyên HPGL Corel), không mark = cắt thường (`CR;IN;PA;`, gốc theo khung bao). Khớp từng byte với file mẫu MyCut; chưa thử trên máy thật. Form mới `frmOVTool19`.

## V20.16 - Sua dut loi mat icon thanh cong cu
- Nguyen nhan: khi Corel nap lai workspace chi giu ID macro cua nut, mat icon + ten + tooltip -> hien icon "macro" mac dinh.
- Icon nhung san trong macro (base64), tu ghi ra `%APPDATA%\OngViet\QR4Marks\icons` (khong con phu thuoc Downloads / thu muc GMS).
- `QR4Marks_FixIcons_V20`: nhan dien nut theo ten macro/tooltip tren MOI thanh cong cu + Property bar, dat lai caption, tooltip, icon.
- Chay tu dong khi Corel khoi dong (`ThisMacroStorage.GlobalMacroStorage_Start`) va moi lan mo bang QR4Marks. Chay tay: `Module1.QR4Marks_FixIcons_V20`.
- Form doi ten `frmOVTool20`.
- Them nut "Vien anh" (icon con ong Ong Viet) o DAU thanh cong cu, mo bang `ModContour.OVC_Show` (macro `QR4Marks_BtnContour_V20`). Chay lai `QR4Marks_AddToolbar_V20` de tao lai thanh (du 9 nut).
- Icon luu theo ten co hau to phien ban (`_v3`) vi Corel giu khoa file icon cu.

## V20.17 - Vien anh: anh -> den trang tu dong, vector -> contour truc tiep
- Chon VECTOR: ham ung vao ban sao (ConvertToCurves + Weld thanh 1 hinh) roi Contour ra ngoai theo "Cach mep (mm)"; khong qua bitmap. Tieu de form ghi "VECTOR".
- Chon ANH bitmap: tu chuyen anh thanh den trang (khac mau nen + canh Sobel + dong ke ho) de tach nen de, lap lo, ra silhouette ngoai. Tieu de form ghi "ANH".
- Thanh "Nguong tach nen (Tolerance)" giong Dau Trau: CAO = lay nhieu hon (vung gan trang cung la vat the); mac dinh 215.
- O "Xem den trang (Mask)": xem mask den/trang + duong vien do. Keo thanh truot -> xem truoc cap nhat NGAY (thoi gian thuc).
- Form viền doi ten `frmOVContour4`. Cai thu cong: Import `src/ModContour.bas`, chay `OVC_SetupUI`.

## V20.18 - Vien anh: doan thang khong con bi cong
- Lam min giu gia tri o mep anh (duong thang cham mep khong bi co vao).
- Doan nao cac diem day nam sat day cung (<= 1.2 px) thi giu THANG (tay nam Bezier nam tren day cung), khong bi phong thanh cung.

## V20.19 - Vien anh: doc kenh trong suot (alpha) cho sticker / PNG nen trong suot
- Xuat vung chon 2 lan (nen den va nen trang, hinh chu nhat tam phia sau) -> suy ra alpha -> mat na chinh xac theo vien trang cua sticker. Anh khong trong suot thi giu cach cu.
- Anh trong suot: khong "dong ke ho", lam min nhe hon -> cac sticker sat nhau khong bi dinh thanh khoi.
- Do phan giai xem truoc 600 px, ap dung 1400 px (truoc: 400 / 900).
- Da thu: to sticker 10 hinh -> vien bam sat tung hinh nhu Dau Trau.

## V20.20 - Sua loi nap Module1 + icon tu dung sau khi mo lai Corel
- Loi "An error occurred while loading 'Module1'": VBA khong nap lai duoc module chua khoi base64 icon rat lon tu file `.gms`. Da bo khoi base64 (`QR4Marks_Ico_*`, `DecodeB64`); icon doc tu file `.ico` (`installer/ovqr_*.ico`, `CAI_DAT.bat` chep vao thu muc GMS; macro chep tiep sang `%APPDATA%\OngViet\QR4Marks\icons\ovqr_<ten>_v3.ico`).
- Icon da bi mat sau khi Corel khoi dong vi thanh cong cu dung sau macro Start: `QR4Marks_FixIcons_V20` tu dat timer (user32 SetTimer) chay lai sau 6s/14s/22s. Chay tay: `QR4Marks_FixIconsNow_V20`.
- Nhat ky: `Downloads\qr4marks_fix.log`. Kiem tra: khoi dong lai Corel -> log `fixed=15`, 9 nut dung icon.
