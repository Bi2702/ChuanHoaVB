# Chuẩn hóa thể thức văn bản (Word + Excel)

Add-in cho Microsoft Word và Excel giúp trình bày văn bản đúng thể thức:

- **Khối Đảng**: theo Hướng dẫn 05-HD/VPTW.
- **Chính quyền, Công an, Quân đội, MTTQ**: theo Nghị định 30/2020/NĐ-CP; riêng Quân đội theo thêm Thông tư 68/2023/TT-BQP.
- **Excel**: căn chỉnh trang in A4 cho bảng tính.

Không cần mã kích hoạt. Add-in không dùng mạng, không gửi thông tin máy hay đơn vị đi đâu.

Tác giả: **Lê Cường Việt** - Văn phòng Đảng uỷ xã Kon Plông

---

## Mục lục

- [Tải về](#tải-về)
- [Cài đặt](#cài-đặt-làm-1-lần)
- [Sử dụng trên Word](#sử-dụng-trên-word)
  - [1. Đơn vị ban hành](#1-đơn-vị-ban-hành-làm-1-lần)
  - [2. Chuẩn hóa văn bản có sẵn](#2-chuẩn-hóa-một-văn-bản-có-sẵn)
  - [3. Chỉ kiểm tra, không sửa](#3-chỉ-kiểm-tra-không-sửa)
  - [4. Văn bản chép từ web, PDF, Zalo](#4-văn-bản-chép-từ-web-pdf-zalo)
  - [5. Số trang và phụ lục](#5-số-trang-và-phụ-lục)
  - [6. Tạo mục lục](#6-tạo-mục-lục)
  - [7. Tạo văn bản mẫu](#7-tạo-văn-bản-mẫu)
  - [8. Tùy chọn thể thức](#8-tùy-chọn-thể-thức)
- [Sử dụng trên Excel](#sử-dụng-trên-excel)
- [Cập nhật bản mới](#cập-nhật-bản-mới)
- [Gỡ cài đặt](#gỡ-cài-đặt)
- [Gặp lỗi?](#gặp-lỗi)
- [Các phiên bản](#các-phiên-bản)

---

## Tải về

👉 **[Tải bộ cài ChuanHoaVB_KonPlong.zip (bản mới nhất)](https://github.com/Bi2702/ChuanHoaVB/releases/latest/download/ChuanHoaVB_KonPlong.zip)**

Hoặc vào trang [Releases](https://github.com/Bi2702/ChuanHoaVB/releases) và tải tệp `ChuanHoaVB_KonPlong.zip`
ở mục **Assets** (không tải mục *Source code*).

**Yêu cầu:** Windows, Microsoft Word và Excel bản cài trên máy (Office 2010 trở lên / Microsoft 365).

## Cài đặt (làm 1 lần)

1. **Bỏ chặn tệp:** chuột phải `ChuanHoaVB_KonPlong.zip` → **Properties** → tích **Unblock** (Bỏ chặn) → **OK**.
2. **Giải nén:** chuột phải tệp .zip → **Extract All** (Giải nén tất cả).
3. **Lưu và đóng hết** Word, Excel.
4. Mở thư mục vừa giải nén, **nhấp đúp `CaiDat.bat`**. Thấy dòng *"Cai dat xong"* là được.
5. Mở lại Word sẽ thấy tab **THỂ THỨC VĂN BẢN** (và nhóm nút ở tab Home), mở Excel sẽ thấy tab **CHUẨN HÓA IN**.

> Không nhấp đúp mở trực tiếp tệp `.dotm` / `.xlam`, hãy luôn cài bằng `CaiDat.bat`.
>
> Nếu Windows hiện cảnh báo "Windows protected your PC", bấm **More info** → **Run anyway**.

## Sử dụng trên Word

### 1. Đơn vị ban hành (làm 1 lần)

Bấm nút **Cài đặt** (tab **THỂ THỨC VĂN BẢN** hoặc tab Home), thẻ **Đơn vị ban hành**. Mỗi khối (Đảng, Chính quyền, Công an, Quân đội, MTTQ)
có tối đa **9 đơn vị**, mỗi đơn vị có thông tin và tùy chọn thể thức riêng.

- Khối Đảng có sẵn 4 đơn vị: **Đảng ủy xã, Văn phòng Đảng ủy, Ban Xây dựng Đảng, Ủy ban Kiểm tra**.
- Chọn khối ở ô **Khối**, bấm một dòng để chọn đơn vị, bấm **Sửa** (hoặc bấm đúp) rồi điền: *Tên gọi* (tên ngắn trong
  danh sách, không in ra), *Cấp trên, Cơ quan, Viết tắt, Địa danh, Thẩm quyền, Chức vụ, Họ tên* người ký. Trang A4 bên phải
  cho xem trước; phần tô vàng là chữ đang nhập. Bấm **Lưu**.
- **Dùng**: chọn đơn vị đứng tên khi tạo mẫu và Chuẩn hóa (dòng có dấu ✓ Đang dùng). Đổi nhanh ở ô **Đơn vị** trên Ribbon.
- **+ Thêm đơn vị**: tạo đơn vị mới. **Xóa**: bấm 2 lần để xóa đơn vị đang chọn.
- Thẻ **Tùy chọn thể thức**: cỡ chữ, lề, giãn dòng riêng của đơn vị đang dùng (chỉ chọn trong khoảng quy định cho phép).
- Thẻ **Cấu hình**: hiện/ẩn nhóm nút ở tab Home; **Xuất cấu hình** ra tệp để cất giữ hoặc chép sang máy khác
  (máy kia bấm **Nhập cấu hình**); chữ TCVN3 và kiểu đặt dấu (xem mục 2).

Cách điền:

| Ô | Ví dụ |
|---|---|
| Cấp trên (Đảng ủy xã) | `ĐẢNG BỘ TỈNH QUẢNG NGÃI` |
| Cấp trên (Văn phòng, các ban của Đảng ủy) | `ĐẢNG ỦY XÃ KON PLÔNG` |
| Cơ quan | `ĐẢNG ỦY XÃ KON PLÔNG`, `BAN XÂY DỰNG ĐẢNG`, `ỦY BAN NHÂN DÂN \| XÃ KON PLÔNG` |
| Viết tắt (trong số, ký hiệu) | `ĐU`, `VPĐU`, `UBND` |
| Thẩm quyền | `T/M BAN THƯỜNG VỤ`, `TM. ỦY BAN NHÂN DÂN`, `KT. CHỦ TỊCH`; để trống nếu ký trực tiếp |
| Chức vụ | `BÍ THƯ`, `TRƯỞNG BAN`, `PHÓ CHỦ TỊCH` |

- Tên dài muốn xuống dòng thì gõ dấu `|`.
- Cách nhanh: mở 1 văn bản đã đúng thể thức của đơn vị → bấm **Lấy từ văn bản đang mở** (trong trang Sửa đơn vị).

### 2. Chuẩn hóa một văn bản có sẵn

1. Mở văn bản, ô **Khối** để *Tự động nhận diện* (khuyên dùng): có "ĐẢNG CỘNG SẢN VIỆT NAM" là khối Đảng,
   có Quốc hiệu thì xét tên cơ quan để chọn Chính quyền / Công an / Quân đội / MTTQ.
2. Bấm **Chuẩn hóa thể thức**. Cửa sổ tiến trình hiện các bước đang làm. Add-in sửa khổ A4, lề, phông chữ, Quốc hiệu – Tiêu ngữ / tiêu đề Đảng,
   số ký hiệu, ngày tháng, tên loại, trích yếu, Kính gửi, nội dung, chữ ký, Nơi nhận, số trang;
   gom chữ lẻ cuối đoạn; dọn văn bản chép về.
   Thể thức Đảng và Nhà nước không bao giờ áp lẫn: ô **Khối** chọn khác thì add-in vẫn theo khối của văn bản.
3. Đọc **báo cáo** hiện ra: phần *Đã chuẩn hóa* và các điểm *Cần kiểm tra trước khi trình ký*.
4. Không ưng ý: bấm **Ctrl+Z** một lần để hoàn tác toàn bộ.

**Chữ TCVN3 và kiểu dấu** (Cài đặt → Cấu hình):
- Văn bản cũ gõ phông **.VnTime, .VnTimeH**: Chuẩn hóa tự đổi sang chữ Unicode, phông Times New Roman (giữ in đậm, nghiêng).
- **Kiểu đặt dấu thanh**: giữ nguyên (mặc định), kiểu cũ *hòa, khỏe, thủy* hoặc kiểu mới *hoà, khoẻ, thuỷ*.
  Chỉ đổi vần oa, oe, uy ở cuối từ; không đụng *hoàn, quý*.

Mẹo: phần đầu văn bản và phần chữ ký nên đặt trong bảng không viền (như văn bản mẫu của add-in).
Văn bản gõ phần đầu bằng Tab, dấu cách hay mỗi dòng một đoạn (không có bảng) vẫn chuẩn hóa được: add-in tự
dựng lại bảng tiêu đề; đường kẻ gõ bằng ký tự (`────`, `-----`) được bỏ và kẻ lại đúng chuẩn.

**Văn bản khổ ngang** (biểu mẫu, phụ lục bảng biểu): chỉ chuẩn hóa phần đầu (tên cơ quan, tiêu đề, ngày tháng,
tên loại); lề trang, nội dung và bảng giữ nguyên.

**Tên cơ quan dài bị rớt dòng:** chọn ở ô **Tên cơ quan dài** (Cài đặt → Tùy chọn thể thức), rồi bấm Chuẩn hóa lại:
- *Hạ cỡ chữ* (khuyên dùng): nới cột tên cơ quan; khối Nhà nước hạ Quốc hiệu 12, Tiêu ngữ và ngày tháng 13, tên cơ quan 12.
- *Lấn lề trái*: giữ cỡ chữ, bảng tiêu đề lấn sang lề trái tối đa 15 mm.

**Ngày tháng:** khối Đảng đặt ngay dưới dòng "ĐẢNG CỘNG SẢN VIỆT NAM" (ô bên phải dòng số ký hiệu để trống);
khối Chính quyền đặt ở hàng dưới, ngang dòng "Số:", cách hàng Quốc hiệu - Tiêu ngữ 6pt.
Trích yếu **V/v** của khối Chính quyền in đứng, cỡ 13, cách dòng số, ký hiệu 6pt (chọn cỡ 12 hoặc 13 ở ô **Cỡ trích yếu V/v**, Cài đặt → Tùy chọn thể thức).

**Kính gửi / Kính trình nhiều nơi:** gõ mỗi nơi nhận một dòng, bắt đầu bằng dấu `-`:

```
Kính gửi: - Chi bộ thôn 1;
          - Chi bộ thôn 2;
          - Chi bộ Trường Tiểu học và THCS;
```

Khối Đảng: sau mỗi nơi nhận là dấu chấm phẩy, kể cả dòng cuối (HD 05). Các khối khác: dòng cuối là dấu chấm (NĐ 30).
Gõ dấu khác, hoặc quên dấu, thì add-in tự sửa.

Khi chuẩn hóa, các dòng được canh thẳng hàng với nơi nhận đầu tiên (gõ "Kính gửi:" riêng một dòng, hay dùng
phím Tab sau dấu ":" đều được); tên dài xuống dòng thì thẳng với chữ sau dấu `-`.
Nếu "Kính gửi" được đặt trong bảng tiêu đề, add-in tự đưa ra ngoài bảng rồi canh như trên.

**Các trường hợp khác khi chuẩn hóa:**
- Danh sách **đánh số tự động** (1., 2., gạch đầu dòng) trong nội dung được đổi thành gõ tay để thẳng lề như đoạn văn. Muốn giữ số tự động thì tích ô
  **Giữ số, gạch đầu dòng tự động của Word** ở Cài đặt > Cấu hình.
- Dòng ghi chú trong ngoặc đơn có chữ "kèm theo", ví dụ *(có danh sách trích ngang kèm theo)*: giữ canh giữa, in nghiêng.
- **Đường kẻ, hình vẽ bằng Shapes** (Insert → Shapes): đường gạch chân dưới "Nơi nhận" được thay bằng gạch chân thật (khối Nhà nước: bỏ);
  đường kẻ dưới trích yếu thay bằng `-----` (khối Đảng) hoặc đường kẻ gắn liền dòng chữ (khối Nhà nước). Ô vuông đánh dấu, sơ đồ,
  khung chữ, con dấu được giữ đúng chỗ.

**Soát chính tả:** bấm nút **Soát chính tả** (không chạy trong Chuẩn hóa). Khung bên phải liệt kê từ nghi sai
(*quy đinh, trãi nghiệm, nghành, xâydựng, can bo*, lặp chữ, tên xã / phường gõ sai, thiếu dấu cách sau dấu phẩy, ngày 31/6...)
kèm lý do và gợi ý, chia 3 nhóm **Lỗi / Nên sửa / Lưu ý**. Soát cả ghi chú cuối trang, khung chữ, đầu trang.
Bấm vào dòng để tích chọn và xem câu trong văn bản (trước và sau khi sửa); **Chọn hết** rồi **Sửa các mục đã chọn**
để sửa nhiều chỗ một lần (Ctrl+Z một lần là hoàn tác cả lượt), hoặc **Bỏ qua**. Tên 34 tỉnh và 3.321 xã, phường, đặc khu có sẵn nên không bị báo sai.

### 3. Chỉ kiểm tra, không sửa

Dùng khi rà văn bản nơi khác gửi đến, hoặc muốn biết sai chỗ nào trước khi sửa. Mở văn bản → bấm **Chỉ kiểm tra**.
Khung bên phải liệt kê từng chỗ chưa đúng thể thức, **không sửa gì trong văn bản**:

- **Sai quy định**: khác quy định trong Hướng dẫn 05-HD/VPTW hoặc Nghị định 30/2020/NĐ-CP (lề, cỡ chữ, kiểu chữ, giãn dòng, số trang, thiếu đường kẻ...).
- **Nên xem lại**: quy định không nêu rõ, người soạn tự quyết (dấu cách thừa, dòng trống, chữ màu, chỗ `[ ... ]` chưa điền...).
- Bấm một dòng để xem đúng chỗ trong văn bản và câu quy định tương ứng; **Chỗ trước / Chỗ sau** khi sai nhiều chỗ.
- **Chép kết quả** để dán vào Zalo, email; **Chuẩn hóa văn bản này** nếu muốn sửa luôn; sửa tay xong bấm **Kiểm tra lại**.

Văn bản đang khóa sửa vẫn kiểm tra được.

### 4. Văn bản chép từ web, PDF, Zalo

Khi chuẩn hóa, phần nội dung được dọn tự động:

- Ngắt dòng bằng **Shift+Enter** giữa câu (làm chữ giãn rộng khi căn đều) → nối lại thành câu liền.
- Mỗi dòng bị tách thành một đoạn riêng → nối lại (khi dòng trên chưa kết câu và dòng dưới bắt đầu bằng chữ thường).
- **Dòng trống** chen giữa các đoạn → bỏ (khoảng cách đoạn đã do giãn đoạn đảm nhiệm).
- Khoảng trắng thừa, dấu cách cứng, tab, dấu cách trước dấu câu → bỏ.

Phần đầu, tên loại, trích yếu, chữ ký và mục lục được giữ nguyên.

### 5. Số trang và phụ lục

- Số trang bằng chữ số Ả-rập, **ở giữa đầu trang, cách mép trên 10 mm**, trang thứ nhất không hiện số.
- **Phụ lục đánh số riêng:** mỗi dòng tiêu đề bắt đầu bằng `PHỤ LỤC` nằm sau phần *Nơi nhận* được tách sang
  trang mới và đánh số lại từ 1.
- Số trang cũ ở chân trang (VD "Trang 1") được bỏ.

### 6. Tạo mục lục

Đặt con trỏ vào chỗ muốn chèn (một dòng trống) → bấm **Tạo mục lục**. Add-in tự nhận các đề mục
*Phần, Chương, Mục, I., Điều 1., 1. (in đậm), PHỤ LỤC* và lập mục lục có số trang, không đổi chữ hay định dạng
nội dung. Sửa văn bản xong, bấm lại nút để cập nhật đề mục và số trang.

### 7. Tạo văn bản mẫu

Bấm **Tạo văn bản mẫu** (hoặc *Mẫu khối Đảng / Nhà nước / MTTQ* khi để Tự động nhận diện) và chọn loại.
Thông tin lấy từ **đơn vị đang chọn**; chỗ cần điền được tô vàng trong dấu `[ ... ]`, số và ngày tháng để trống cho văn thư.

| Khối | Mẫu |
|---|---|
| Đảng (18) | Nghị quyết, Quyết định, Kế hoạch, Báo cáo, Thông báo, Tờ trình, Công văn, Giấy mời, Biên bản, Quy định, Quy chế, Chỉ thị, Kết luận, Hướng dẫn, Chương trình, Thông tri, Đề án, Giấy giới thiệu |
| Nhà nước (20) | Quyết định, Kế hoạch, Báo cáo, Thông báo, Tờ trình, Công văn, Giấy mời, Biên bản, Quyết định ban hành / phê duyệt văn bản, Quy định kèm theo quyết định, Quy chế kèm theo quyết định, Hướng dẫn, Chương trình, Quyết định ủy quyền, Giấy giới thiệu, Công điện, Phiếu chuyển, Nghị quyết (cá biệt), Chỉ thị, Giấy nghỉ phép |
| MTTQ (12) | Kế hoạch, Báo cáo, Thông báo, Công văn, Giấy mời, Tờ trình, Quyết định, Chương trình phối hợp, Hướng dẫn, Nghị quyết hội nghị, Biên bản, Giấy giới thiệu |

### 8. Tùy chọn thể thức

Bấm **Cài đặt** → thẻ **Tùy chọn thể thức** (nhóm *Cỡ chữ* và *Trang, đoạn*), lưu riêng cho **đơn vị đang dùng**. Bấm **Lưu tùy chọn** để ghi.
Chỉ chọn được trong khoảng quy định cho phép; *Mặc định* là thông số chuẩn của khối.

| Tùy chọn | Khối Đảng | Khối Nhà nước |
|---|---|---|
| Cỡ chữ nội dung | 14 – 15 | 13 – 14 |
| Tên loại | 15 – 16 | 13 – 14 |
| Trích yếu | 14 – 15 | 13 – 14 |
| Quốc hiệu / tên cơ quan | cố định 15 / 14 | 12 – 13 |
| Lề trên, dưới / trái / phải | 20–25 / 30–35 / 15–20 mm | như khối Đảng |
| Lùi đầu dòng | 1 cm hoặc 1,27 cm | như khối Đảng |
| Giãn dòng | chính xác 18 – 22 pt | dòng đơn đến 1,5 dòng |
| Giãn đoạn | 6, 9, 12 pt | như khối Đảng |

- **Gom chữ lẻ cuối đoạn** (bật sẵn): đoạn có dòng cuối chỉ còn 1 chữ thì co nhẹ khoảng cách chữ (tối đa 0,5 pt) để kéo chữ đó lên.
- **Về mặc định**: bỏ hết tùy chọn của đơn vị đang dùng.
- **Hiện nhóm nút ở tab Home** (Cài đặt → Cấu hình): bỏ tích nếu muốn tab Home gọn hơn.

## Sử dụng trên Excel

Mở bảng tính cần in → tab **CHUẨN HÓA IN** → bấm **Chuẩn hóa trang in** (sheet đang mở) hoặc **Chuẩn hóa mọi sheet**
(mọi sheet đang hiện trong tệp). Add-in tự:

- Bật xuống dòng, giãn hàng để không che chữ (kể cả ô gộp); nới cột số bị hiện `####`.
- Tên biểu, ghi chú dài quá trang in: gộp ô sang phải và xuống dòng.
- Chọn A4 dọc hoặc ngang theo độ rộng bảng, vừa 1 trang theo chiều ngang.
- Lặp dòng tiêu đề bảng ở các trang sau, kéo phần người ký về chung trang với cuối bảng.
- Đánh số "Trang x/y" khi từ 2 trang trở lên; cảnh báo nếu chữ in ra quá nhỏ.

Hàng, cột đang ẩn vẫn giữ ẩn. Khi làm mọi sheet: sheet ẩn, trống, bị khóa, biểu đồ thì bỏ qua và ghi rõ trong báo cáo.
Muốn trả lại như cũ: bấm **Hoàn tác** (trước khi đóng Excel; trả lại mọi sheet vừa làm). Sheet đang khóa thì bỏ khóa trước.

## Cập nhật bản mới

Từ bản 2.6.0, add-in không dùng mạng: không tự kiểm tra, không tự tải, không tự cài bản mới.

1. Bấm nút **Cập nhật**: cửa sổ hiện ra ghi số bản đang dùng. Bấm **Mở trang tải**, trình duyệt mở trang phát hành, có ghi bản mới nhất và nội dung.
2. Trên trang có bản lớn hơn bản đang dùng: tải tệp `ChuanHoaVB_KonPlong.zip` ở mục Assets.
3. Chuột phải tệp vừa tải → Properties → tích *Unblock* → OK, rồi giải nén.
4. Lưu văn bản, đóng hết Word và Excel, chạy `CaiDat.bat`. Thấy *"Cai dat xong"* là được.

- Đang dùng bản 1.1.0 – 2.5.0: bấm **Cập nhật** trong Word như trước cũng lên được bản mới, bản đó vẫn tự tải và tự cài.
- Máy không có Internet: tải tệp `.zip` ở máy khác, chép sang bằng USB, giải nén rồi chạy `CaiDat.bat`.
- Thông tin đơn vị và tùy chọn thể thức được giữ nguyên.

## Gỡ cài đặt

Đóng Word, Excel rồi nhấp đúp `GoCaiDat.bat` trong thư mục bộ cài.

## Gặp lỗi?

- **Không thấy tab trên Word/Excel:** đóng hẳn Word/Excel rồi chạy lại `CaiDat.bat`; nhớ bước *Unblock* trước khi giải nén.
- **Trình duyệt hoặc phần mềm diệt vi-rút báo có vi-rút khi tải** (tên có chữ *Macro*, *HEUR*, *Trojan*): các bản trước bị báo nhầm vì add-in biết tự tải bản mới và mở, chép nhiều tệp một lượt. Bản 2.6.0 đã bỏ cả hai; hãy tải bản mới nhất. Vẫn bị báo thì đừng tắt phần mềm diệt virus, hãy chụp màn hình có tên virus và tên phần mềm, gửi cho tác giả.
- **Mở Word báo không đọc được tệp `.dotm`, hoặc mất tab THỂ THỨC VĂN BẢN:** Windows Defender đã xóa nhầm add-in của bản cũ. Tải bản mới nhất ở mục [Tải về](#tải-về) rồi cài lại; thông tin đơn vị đã nhập vẫn còn.
- **Mở Word hiện hộp lỗi "Run-time error '-2146697211 (800c0005)'":** lỗi của bản 2.4.2 trở về trước trên máy không có Internet. Bấm *End* là dùng tiếp được; cài bản 2.5.0 trở lên thì hết.
- **Báo macro bị chặn:** xóa bộ cài cũ, tải lại, làm đủ bước *Unblock* rồi cài lại.
- **Không thấy nhóm nút ở tab Home:** vào tab THỂ THỨC VĂN BẢN → **Cài đặt** → **Cấu hình**, tích lại ô *Hiện nhóm nút THỂ THỨC VĂN BẢN ở tab Home*.
- **Bấm Cập nhật ở bản cũ không chạy:** tải bộ cài mới ở mục [Tải về](#tải-về) và cài lại bằng `CaiDat.bat`.
- Hướng dẫn chi tiết có trong tệp `HuongDan.txt` đi kèm bộ cài.

## Các phiên bản

**2.7.3** (chỉ cần người làm bên quân đội cập nhật; các khối khác và Excel giữ nguyên như 2.7.0)
- Khối **Quân đội:** đường kẻ dưới trích yếu dài trong khoảng 1/3 - 2/3 dòng chữ, cân đối ở giữa; đường có sẵn dài quá, ngắn quá, bị lệch thì tự kẻ lại.

**2.7.2** (chỉ cần người làm bên quân đội cập nhật; các khối khác và Excel giữ nguyên như 2.7.0)
- Khối **Quân đội** theo thêm **Thông tư 68/2023/TT-BQP:** cỡ chữ cố định cho từng thành phần (Quốc hiệu, Tiêu ngữ, ngày tháng 13; "V/v" 12; nội dung 14).
- Nhắc khi trước họ tên người ký thiếu cấp bậc hoặc ghi học hàm, học vị; Cài đặt có cấp bậc thì tự thêm.
- Tên cơ quan viết tắt "BỘ CHQS", "BAN CHQS" không còn bị nhận nhầm là khối Chính quyền.

**2.7.0**
- Nút mới **Chuẩn hóa in 1 trang:** văn bản dôi sang trang 2 một ít thì thu lề dưới, giãn đoạn cho vừa một trang; báo cáo ghi rõ lề đã thu.
- **Người ký theo Cài đặt:** tên cơ quan trùng đơn vị đã nhập mà người ký khác thì đổi theo Cài đặt; cấp phó, khác chức vụ, văn bản năm trước thì hỏi trước.
- **Tên cơ quan 5 - 6 chữ** ("CÔNG AN PHƯỜNG TRƯƠNG QUANG TRỌNG") nằm trên một dòng; tên đơn vị quân đội mỗi dòng tới 10 chữ.
- **Kính gửi, Kính trình** lùi vào 3,5 cm.
- Cài đặt > Cấu hình: ô **Giữ số, gạch đầu dòng tự động của Word** (mặc định tắt).

**2.6.1**
- **Soát chính tả bớt sót lỗi:** so với 6.000 cụm từ hay dùng nên bắt được "quy đinh", "chi đạo", "trãi nghiệm", "tần lớp"; bắt thêm chữ viết dính, gõ sót dấu, lặp cụm từ, thiếu dấu cách sau dấu phẩy, sau dấu chấm chưa viết hoa, thiếu dấu đóng ngoặc, ngày tháng không có thật; soát cả ghi chú cuối trang, khung chữ, đầu trang; ghi rõ lý do từng chỗ.
- Rà lại theo từng mục của **Hướng dẫn 05-HD/VPTW** (chỉ khối Đảng):
  - họ tên người ký gõ IN HOA không còn bị mất in đậm;
  - sau mỗi nơi nhận ở *Kính gửi*, *Kính trình* tự chuyển thành dấu chấm phẩy, kể cả khi đặt trong bảng; mỗi căn cứ có gạch ngang ở đầu, dấu chấm phẩy ở cuối;
  - đúng đậm nhạt khi ký kiêm nhiệm, hai cơ quan cùng ký, xác nhận chữ ký; đúng tên cơ quan ở văn bản của đại hội;
  - ngày tháng luôn nằm ngay dưới dòng "ĐẢNG CỘNG SẢN VIỆT NAM"; thiếu dấu phẩy sau địa danh thì tự thêm;
  - đúng cỡ chữ, kiểu chữ "Dự thảo lần 2", "TÀI LIỆU HỘI NGHỊ", tên người soạn thảo, địa chỉ liên hệ; tên phụ lục, tên phần, chương, tên điều in đậm;
  - mẫu Quy định ghi ký hiệu QĐ; giấy tờ khổ A5 giữ nguyên khổ giấy.
- Mọi khối: chức vụ, họ tên người ký gõ thêm dấu cách ở đầu dòng tự về đúng giữa; tên cơ quan dài được ngắt dòng theo nghĩa, không ngắt giữa một từ; ngày tháng, nơi nhận không còn bị rớt chữ cuối xuống dòng dưới.
- Báo cáo và nút **Chỉ kiểm tra** nhắc thêm: họ tên viết IN HOA hoặc có học vị, quân hàm; chức vụ ghi kèm tên cơ quan; tờ trình ghi "Kính gửi" thay vì "Kính trình"; "Như kính gửi" thay vì "Như trên"; tên phần, chương chưa viết IN HOA; cách đánh số phụ lục, thứ tự các điểm.
- Mọi khối: phần ký chia hai cột bằng Columns không còn bị dồn sang trái; câu có nhắc "Đảng Cộng sản Việt Nam" không còn bị in đậm như tiêu đề; trích yếu không mất đậm một nửa.
- Mọi khối: quyền hạn và chức vụ gõ chung một dòng được tách đôi; Nơi nhận có mục viết hai dòng không bị chèn dấu chấm phẩy ở giữa; văn bản khổ ngang không còn bị đẩy họ tên người ký sang trang sau.
- Mọi khối: chữ xám chép từ web, Zalo tự về màu đen; số trang nằm trong khung chữ của mẫu cũ được thay lại; phần chữ ký đặt trong bảng nổi không còn bị đảo sang trái; bỏ trang trắng thừa ở cuối, ở giữa văn bản và trước Phụ lục.
- Mọi khối: số, ký hiệu gõ thừa dấu cách được viết liền; dòng trống trong văn bản soạn bằng Google Docs không còn bị coi là đường kẻ; tệp có nhiều văn bản nối nhau thì chuẩn hóa trọn văn bản đầu tiên và nhắc tách tệp.
- Word và Excel: các nút chép chữ (Góp ý, Ủng hộ, Chép kết quả) không còn lúc báo "Đã chép" mà dán ra trống.
- Khối Nhà nước: trích yếu công văn "V/v ..." cách dòng số, ký hiệu 6pt, cỡ 12 - 13 (bỏ lựa chọn cỡ 14) theo Nghị định 30; dòng "Số" và ngày tháng luôn ngang nhau; số, ký hiệu dài được chừa đủ chỗ trên một dòng.

**2.6.0**
- Bỏ nút **Cả thư mục**, vì Viettel Endpoint nghi nhầm tệp add-in Word là mã độc rồi xóa. Cần làm nhiều văn bản thì mở từng tệp rồi bấm **Chuẩn hóa thể thức**.
- Add-in không còn dùng mạng: bỏ hẳn tự kiểm tra, tự tải, tự cài bản mới, vì phần mềm diệt virus báo nhầm bộ cài là "Macro.Downloader". Nút **Cập nhật** hiện các bước và mở trang tải bằng trình duyệt; nút **Các phiên bản** mở trang phát hành.
- Bỏ ô *Tự thông báo khi có bản mới* trong Cài đặt. Cách chuẩn hóa văn bản không thay đổi.
- Sửa lỗi **Xuất cấu hình**, **Nhập cấu hình** không dùng được với thư mục có tên tiếng Việt có dấu (báo "Bad file name or number").

**2.5.0**
- Làm lại phần cập nhật: bấm **Cập nhật**, xem bản mới có gì, bấm **Tải và cài** một lần; đóng hết Word, Excel là tự cài. Bỏ hẳn tập lệnh PowerShell chạy ẩn, là điểm dễ bị phần mềm diệt virus nghi nhất.
- Không tự hiện thông báo bản mới nữa: add-in chỉ kiểm tra khi bấm nút **Cập nhật**. Muốn được báo thì tích ô *Tự thông báo khi có bản mới* ở Cài đặt → Cấu hình.
- Sửa lỗi máy không có Internet mở Word hiện hộp lỗi "Run-time error '-2146697211 (800c0005)'"; mạng nội bộ chặn Internet thì bấm **Cập nhật** không còn làm Word đứng.
- `CaiDat.bat`: Word, Excel đang mở thì chờ, đóng xong tự cài tiếp, không phải chạy lại.
- Cửa sổ *Các phiên bản*, *Góp ý*, *Ủng hộ* mở nhanh hơn.

**2.4.2**
- Bỏ một dòng lệnh dễ bị nghi trong `CaiDat.bat`, vì trình duyệt báo "Đã phát hiện thấy vi-rút", không cho tải bộ cài. Chức năng không thay đổi.

**2.4.1**
- Tệp soạn bằng WPS Office: phần đầu văn bản không còn bị lệch, khuất chữ; các đoạn lùi đầu dòng đều nhau.
- Bản kê khai, phiếu, đơn, bản kiểm điểm: dòng ghi chú trong ngoặc dưới tên văn bản vẫn nằm giữa trang; không thêm dấu `-----` khi không có trích yếu.
- Ngày tháng, chức vụ, họ tên đặt bên phải ở cuối văn bản, "Đơn vị tính: đồng", tên phụ lục căn giữa được giữ đúng chỗ.
- Có dòng trống giữa trích yếu và dấu `-----` thì bỏ dòng trống, không thêm dấu `-----` thứ hai.

**2.4.0**
- Gạch chân "Nơi nhận", đường kẻ dưới trích yếu vẽ bằng Shapes không còn đè lên chữ sau khi chuẩn hóa: được thay bằng gạch chân, dấu ngăn cách thật theo từng khối.
- Ô vuông đánh dấu, sơ đồ, khung chữ, con dấu vẽ bằng Shapes giữ đúng chỗ.
- Phần chữ ký: chỗ chừa để ký giữ như bản gốc, chức vụ và họ tên không bị cắt sang hai trang; ngắt dòng Shift+Enter, bảng mỗi nơi nhận một hàng, ký tự ẩn được xử lý đúng.
- Phần đầu: dòng "Số" không còn cách xa dấu `*`; tên cơ quan dài, tên cấp trên nhiều dòng giữ đúng đậm nhạt, ngày tháng không bị rớt dòng.
- Word không còn tắt ngang khi văn bản có đường kẻ vẽ tay phải đổi chữ .VnTime hoặc kiểu đặt dấu.
- Văn bản gõ dấu rời (Unicode tổ hợp) được nhận đúng khối, không còn nhầm khối Chính quyền thành khối Đảng.

**2.3.0**
- Nút **Chỉ kiểm tra**: liệt kê chỗ chưa đúng thể thức kèm câu quy định, bấm từng dòng để xem trong văn bản; không sửa gì trong văn bản.
- Nút **Cả thư mục**: chuẩn hóa hoặc kiểm tra một lượt mọi tệp Word trong thư mục; làm trên bản sao, có báo cáo từng tệp.
- Excel: nút **Mọi sheet**; hàng, cột đang ẩn vẫn giữ ẩn; tên biểu, ghi chú dài tự xuống dòng; chữ ký không bị ép vào cột hẹp; chạy nhanh hơn với máy in mạng.
- Sửa lỗi bản 2.2.0: đề mục "1. ...", "a) ..." in đậm ngay dưới trích yếu bị gộp vào trích yếu.
- Công văn gõ trích yếu "Về ..." ngoài bảng được đưa đúng chỗ; Tiêu ngữ gõ sai được sửa lại; tên cơ quan cấp trên không bị in đậm khi trùng tên đơn vị đang chọn.
- Cập nhật an toàn hơn: tệp tải về phải đúng mã SHA-256 mới cài; báo rõ khi Word, Excel còn chạy ngầm nên chưa cài được.

**2.2.0**
- Nút **Góp ý**: gõ góp ý, báo lỗi rồi gửi cho tác giả qua Zalo (nội dung được sao chép sẵn, chỉ cần dán và gửi). Văn bản đang mở không được gửi kèm.
- Giao diện các cửa sổ bo góc, mềm hơn.
- Chuẩn hóa khối Chính quyền (rà soát trên văn bản thật): hàng số / ngày tháng không còn cách xa phần đầu; trích yếu nhiều dòng giữ đúng định dạng; văn bản kèm theo nhận đúng tên loại, trích yếu; Nơi nhận ngắt dòng Shift+Enter hoặc sau dấu ngắt trang được sửa đúng; bảng chữ ký giữ trên một trang; Kính gửi một nơi nhận nằm gọn một dòng; Quốc hiệu tệp .doc cũ không rớt dòng; chuẩn hóa lần 2 không báo sửa lại.

**2.1.4**
- Sửa lỗi nút **Ủng hộ** trong Excel báo "Sub or Function not defined".

**2.1.3**
- Nút **Các phiên bản**: xem các bản đã phát hành và nội dung cập nhật của từng bản ngay trong Word, Excel.
- Nút **Ủng hộ**: mã QR chuyển khoản ủng hộ tác giả.

**2.1.2**
- Nút Cập nhật không còn báo "Không tải được bản mới" khi mạng chập chờn: tự tải lại nhiều lần, không được thì tải tiếp ở chế độ nền sau khi đóng Word.

**2.1.1**
- Tách rõ khối Đảng và khối Nhà nước: văn bản có Quốc hiệu luôn theo khối Chính quyền, văn bản có "ĐẢNG CỘNG SẢN VIỆT NAM" luôn theo khối Đảng, không hỏi, không áp lẫn.
- Gom Quốc hiệu và Tiêu ngữ đang chia 2 hàng; gom bảng chữ ký chia nhiều hàng; văn bản kèm theo (Quy chế, Phụ lục) bắt đầu ở trang mới; bỏ bảng nổi đè chữ.
- Trích yếu dài căn giữa, in đậm; sửa "Kính gửi" lệch khi có đường kẻ vẽ tay.
- Hộp "Đã cập nhật xong" hiện luôn nội dung bản mới; sửa đường dẫn bị lỗi 404.

**2.1.0**
- Văn bản có hai người ký gõ bằng dấu cách, Tab: tự dựng bảng chữ ký 2 cột, họ tên hai bên ngang nhau (trước đây dính thành một dòng).
- Soát chính tả: không báo nhầm từ tiếng Anh thông dụng và các cụm đúng (điện tử, tiến hành, chi tiêu…); bắt thêm khoảng 70 lỗi hay gặp (cập nhập, sẳn sàng, đột suất, thực tiển…).

**2.0.0 – bản hoàn thiện**
- Bản ổn định, đã kiểm thử đầy đủ trên Word, Excel và 40 văn bản thật.
- Nhanh hơn 2–4 lần với văn bản dài, nhiều bảng (VD 92 trang: 74 giây còn 27 giây).
- Chuẩn hóa một lần là xong: dòng trống dính khung viền không còn bị nhận nhầm là đường kẻ dưới trích yếu.
- Bảng tiêu đề tách nhiều hàng (cấp trên / tên cơ quan / dấu * / Số): chỉ còn một dấu *, bỏ hàng trống.

**1.2.10**
- Mở Word: tự hiện thông báo khi có bản mới (mỗi ngày kiểm tra một lần).
- Dấu * gõ ở hàng dưới cùng ô "Số" không còn bị nhân đôi.
- Bỏ dấu cách thừa ở "ĐẢNG CỘNG SẢN VIỆT NAM", Quốc hiệu, tên cơ quan; báo các đoạn còn nhiều dấu cách liền nhau (kèm số trang).

**1.2.9**
- Bảng trong nội dung (lịch công tác, số liệu...) và bảng ở phụ lục sau trang ký giữ nguyên đường kẻ, định dạng; không còn bị nhận nhầm là bảng chữ ký.
- Văn bản có phụ lục sau trang ký: nhận đúng phần chữ ký của văn bản chính.
- Tách tên cấp trên và tên cơ quan gõ liền một dòng; tách chữ ký gõ chung dòng với Nơi nhận thành bảng chữ ký.

**1.2.8**
- Nơi nhận: gạch đầu dòng tự động đổi thành "- " gõ tay sát lề, bỏ mục trống; các mục kết thúc bằng ";", mục cuối bằng ".".

**1.2.7**
- Khối Đảng: cuối văn bản "./." tự đổi thành "." (khối Chính quyền, MTTQ giữ "./.").
- Bỏ khung viền (Borders) dính ở đoạn văn chép về.
- Bỏ dòng trống thừa giữa phần đầu và tên loại văn bản (BÁO CÁO, TỜ TRÌNH...).

**1.2.6**
- Thông báo sau khi cập nhật đẹp, rõ hơn (dấu ✔, số phiên bản, liên kết xem nội dung bản mới). Hiện từ lần cập nhật sau bản 1.2.6.

**1.2.5**
- Tab THỂ THỨC VĂN BẢN gọn hơn: nút Cài đặt rộng hơn; nhóm mới **Thông tin** gồm nút Cập nhật, tên tác giả và số phiên bản.

**1.2.4**
- Văn bản ký trực tiếp (không có T/M, K/T): dòng chức vụ dưới Nơi nhận (VD "CHÁNH VĂN PHÒNG") được đưa vào đúng cột chữ ký bên phải; tự thêm họ tên theo Cài đặt.

**1.2.3**
- Sửa lỗi Word bị đứng, Ctrl+Z bị khựng sau khi chuẩn hóa: chuẩn hóa nhanh hơn, Ctrl+Z trả văn bản về như cũ.
- Tự thêm tên cơ quan cấp trên, chức vụ và họ tên người ký theo Cài đặt đơn vị khi văn bản còn thiếu.
- Trích yếu V/v dài được đưa vào đúng chỗ dưới dòng "Số"; văn bản chép về bị mất bảng chữ ký được dựng lại (Nơi nhận bên trái, chữ ký bên phải).

**1.2.2**
- Bỏ dòng trống (gõ Enter) trong bảng tiêu đề khi chuẩn hóa.
- Văn bản Dự thảo: chữ "DỰ THẢO" (kể cả có ngoặc kép) luôn đặt ngay dưới dòng "Số", giữ nguyên chữ.

**1.2.1**
- Sửa lỗi bảng tiêu đề 3 hàng (cấp trên | cơ quan, ngày tháng | "*", số) bị 2 dấu "*", ngày tháng lệch; "(Dự thảo)" giữ in nghiêng.
- Hộp Cài đặt rộng hơn; ô chọn dùng danh sách xổ xuống kiểu mới.

**1.2.0**
- Giao diện mới kiểu kính: cửa sổ tiến trình khi Chuẩn hóa; hộp **Cài đặt** gom đơn vị ban hành (có trang xem trước), tùy chọn thể thức, xuất / nhập cấu hình; Ribbon gọn hơn.
- Soát chính tả: nhóm Lỗi / Nên sửa / Lưu ý, tích chọn để sửa nhiều chỗ một lần, xem câu trước và sau khi sửa.
- Chuẩn hóa tự đổi chữ TCVN3 (.VnTime) sang Unicode; chọn kiểu đặt dấu hòa / hoà.

**1.1.7**
- Tên cơ quan để ở hai hàng của bảng tiêu đề (cấp trên hàng 1, cơ quan ban hành hàng 2): gom về một ô, cấp trên không đậm, dấu "*" đúng chỗ; tự bỏ dấu "*" bị chèn nhầm trước đó.

**1.1.6**
- Sửa lỗi từ văn bản thật: tên Đảng ủy xã mất in đậm khi đang chọn một ban; dòng "DỰ THẢO", "MẬT", "KHẨN" bị nhận nhầm là tên loại; dòng trống nhỏ bị giãn to; "T/M ĐẢNG ỦY" bị đổi thành "TM.".

**1.1.5**
- Nút riêng **Soát chính tả** với khung liệt kê từ nghi sai bên phải; nhận tên 34 tỉnh, 3.321 xã, phường, đặc khu; bắt tên địa danh gõ sai.
- Hỏi trước khi văn bản lệch khối đang chọn; báo rõ khi văn bản ở chế độ chỉ xem / bị khóa; tạm tắt Theo dõi thay đổi khi chuẩn hóa.
- Sửa lỗi đánh số trang ở một số biên bản, lỗi xóa nhầm chữ trước Shift+Enter / cuối đoạn, dấu chấm tròn danh sách; cập nhật qua proxy.

**1.1.4**
- Khối Chính quyền: trích yếu V/v in đứng, cỡ 13 (chọn 13-14); ngày tháng ngang dòng "Số:", cách hàng trên 16pt.
- Phần đầu gõ bằng Tab / dấu cách / Shift+Enter (không có bảng) được tự dựng lại bảng tiêu đề; đường kẻ gõ bằng ký tự được kẻ lại chuẩn.
- Nhận thêm tên loại (Bản tự đánh giá, Bản kiểm điểm, Danh sách...); dòng trên "-----" căn giữa; giữ nguyên dòng "PHỤ LỤC" trên bảng tiêu đề.
- Văn bản khổ ngang: chỉ chuẩn hóa phần đầu. Sửa giãn đoạn quá xa ở văn bản chép từ web.

**1.1.3**
- Chuẩn hóa dò thêm từ nghi sai chính tả (sai cấu tạo âm tiết, cụm từ hay viết sai, gõ lặp từ), ghi chú bên lề kèm gợi ý sửa.
- Văn bản được đặt ngôn ngữ tiếng Việt, Word không gạch đỏ theo từ điển tiếng Anh.

**1.1.2**
- Kính gửi đặt trong bảng tiêu đề được đưa ra ngoài và canh thẳng hàng.
- Ngày tháng chuyển lên dưới Tiêu ngữ không còn dính đường kẻ; giữ khoảng trống điền ngày.
- Đánh số tự động đổi thành gõ tay cho thẳng lề; dòng "(... kèm theo)" giữ canh giữa.

**1.1.1**
- Ngày tháng nằm ngay dưới tiêu đề (cả khối Đảng, Nhà nước, MTTQ).
- Kính gửi / Kính trình nhiều nơi canh thẳng hàng; mẫu Công văn, Tờ trình có sẵn dạng gửi nhiều nơi.

**1.1.0**
- Nhiều đơn vị ban hành cho mỗi khối (tối đa 9); khối Đảng có sẵn Đảng ủy xã, Văn phòng, Ban Xây dựng Đảng, Ủy ban Kiểm tra.
- Tùy chọn thể thức theo từng đơn vị, chỉ trong khoảng quy định.
- 50 mẫu văn bản: Đảng 18, Nhà nước 20, MTTQ 12.
- Số trang theo hướng dẫn: giữa đầu trang, cách mép trên 10 mm, phụ lục đánh số riêng.
- Nút **Tạo mục lục**.
- Dọn văn bản chép từ web, PDF, Zalo (ngắt dòng, dòng trống, khoảng trắng); gom chữ lẻ cuối đoạn.
- Tự kiểm tra và tự cài bản mới; tùy chọn hiện nhóm nút ở tab Home.

**1.0.0** — Bản đầu tiên.
