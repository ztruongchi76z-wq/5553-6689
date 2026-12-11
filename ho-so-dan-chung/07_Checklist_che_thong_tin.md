# CHECKLIST CHE THÔNG TIN TRƯỚC KHI ĐĂNG

Chốt ngày 09–10/12/2026. Dành cho anh tự chạy lại trên Drive.
Tôi đọc được phần siêu dữ liệu (tên tệp, quyền chia sẻ) và phần đầu nội dung của
một số tệp. Tôi **không** mở hết được 63 đường dẫn tệp, nên phần dưới là cách anh
tự kiểm nốt.

**Một việc tôi đã kiểm xong hết, anh không phải làm lại:** cả **9 thư mục** được dẫn
trong ba bài viết đều ở chế độ **UNLISTED** (ai có đường liên kết đều mở được). Không
có thư mục nào trong ba bài bị đặt riêng tư. Danh sách để anh đối chiếu:

| Thư mục | Tên | Quyền |
|---|---|---|
| `1sMHwMFFfCQSGKms1D0CHK8NC7xFmHq4z` | "THÁNH CHỈ" SỐ 87 – TỪ NHÀ TRƯỜNG ĐẾN CHÍNH QUYỀN (gốc) | UNLISTED |
| `1igL0Yrkz-gnrQesDuDLiQ6acgzAw8Eu_` | 01 – Văn bản của cơ quan | UNLISTED |
| `1OthmQKbYmvzZYNQ1LgKtYC6F39eUdSP-` | 02 – Các đơn đã gửi | UNLISTED |
| `1JJj4Gde4vd-M_Yvu5TC-IIyTjkSvjyQ_` | 03 – Chứng từ tiếp nhận | UNLISTED |
| `1CoJ9jGWxjpDyeoey7IokjS10XnlTetNQ` | 04 – Bổ sung hồ sơ Bài 2 | UNLISTED |
| `1E-Cdoa1vxPumZSHLtRJe8_h10spfpy7c` | (thư mục phụ lục) | UNLISTED |
| `1D4_AVEP3IbNAuTo4V42_vlkHf9nxCThI` | (thư mục hồ sơ) | UNLISTED |
| `13P1na6ERUzH9I096wIgUjNN4UG3Dn48Q` | Truoc thao giang (chứa video) | UNLISTED |
| `1oQoWwv1vcT86cU5vUIioe7AjnUD9oI9V` | 18 – Tám lá đơn gửi ngày 19-11-2026 | UNLISTED |

Và không có tệp nào ở chế độ riêng tư nằm bên trong cây thư mục gốc. Nghĩa là: rủi ro
"độc giả bấm vào gặp màn hình xin quyền" chỉ nằm ở những đường dẫn **trỏ ra ngoài cây
gốc** — đúng một trường hợp, là lỗi A1 dưới đây.

---

## PHỤ LỤC CẬP NHẬT — 10/12/2026, SAU KHI ĐÃ MỞ TỪNG TỆP

Phần dưới (A1–A3, B1–B4, C, D, E) giữ nguyên như lúc viết, để anh thấy quá trình.
Mục này ghi những gì **đã kiểm xong bằng cách mở ảnh thật**, nên anh không phải làm lại.

**B1 — Ảnh và video có mặt học sinh: ĐÃ KIỂM XONG, KHÔNG CÓ VẤN ĐỀ.**

- Thư mục `Trước thao giảng`: đủ 16 tệp, đã mở hết. Hai video là
  `gvbm - hd lam san khau.MP4` (giáo viên gửi nhóm) và `thang nang hs lam.MP4`.
  Video thứ hai dài 15,6 giây; tôi trích 16 khung hình, mỗi giây một khung, xem từng
  khung: **chỉ có chiếc thang nâng trên mặt bàn**, không có mặt người, không có bàn
  tay, không có tên ai. Tiếng trong video là giọng người lớn, không nêu tên em nào.
  Hai tệp `tt stem` là ảnh chụp màn hình anh hỏi Gemini; hai tệp `Sgk` là ảnh chụp
  sách giáo viên trang 96 và trang cuối Bài 4 sách giáo khoa. Không tệp nào có người.
- Ảnh tiết thao giảng ở Chương II (06.04, 06.14): **mặt học sinh bị che bằng khối đen
  đặc**, che kín. Trang chiếu, sơ đồ lực, chữ trên bảng, dấu thời gian 14-11-2025
  giữ nguyên — che người, không che chứng cứ. Đúng cách.
- Thư mục `bằng chứng trực quan` (26 tệp): đã liệt kê hết tên, không có tệp nào là
  ảnh chân dung hay ảnh lớp học chưa che.

**B4 — "Che bằng hộp đen có bóc ra được không": ĐÃ KIỂM, KHÔNG BÓC ĐƯỢC.**

Tôi làm phép thử mạnh hơn cách sao chép chữ: dùng `pdfimages` rút **chính tấm ảnh
nhúng bên trong tệp PDF** ra, tức là bỏ qua mọi lớp vẽ phủ lên trên, rồi phóng to
vùng đã che.

| Tệp | Kết quả trên ảnh nhúng |
|---|---|
| Giấy báo tin 592 (16.11a) | vùng số CCCD là **khối đen đặc đã nung vào ảnh**; vùng số điện thoại là **khối trắng đặc** — chữ không còn tồn tại trong dữ liệu ảnh |
| Phiếu chuyển 2329 (15.1) | vùng số điện thoại là **khối trắng đặc** |
| Văn bản 2644 (15.3) | như trên |

Ba tệp đều chỉ có đúng một ảnh nhúng, không có lớp chú thích `/Square`, `/Highlight`
hay `/Redact` nào. **Che đã nung vào điểm ảnh, không khôi phục được.** Tên tệp
`đã che vĩnh viễn` của anh là đúng nghĩa đen.

**B3 — Tệp lạ trong thư mục công khai: ĐÃ QUÉT HẾT, SẠCH.**

Tôi liệt kê **từng tệp** của cả hai cây công khai, kể cả các tệp mới thêm hôm nay,
rồi dò tên theo các mẫu `Handoff`, `BAN GIAO`, `Chat`,
`Gemini gop y`, `DU PHONG`, `NAP VAO`, `.zip`, `.md`, `context`. **Không có tệp nào
trong hai cây công khai trùng các mẫu ấy.** Những tệp đáng lo nêu ở B3 nằm ở nơi khác
trên Drive của anh, không nằm trong cây công khai.

Chỉ có đúng một tệp không phải PDF/ảnh: `3- khế ước xã hội bị xé.docx` trong thư mục
phản biện của cây B. Tôi đã bung tệp ra kiểm: tác giả ghi `Un-named`, không có nhận
xét, không có vết sửa (`w:ins`/`w:del`), không có số CCCD, số điện thoại, email hay
địa chỉ trong nội dung. **Sạch.** Nhưng đây là tệp Word, mà Word mang siêu dữ liệu
theo mặc định — lần sau nên xuất PDF phẳng trước khi bỏ vào thư mục công khai.

**A2 — "Cây che kỹ đang để riêng tư": CHUYỆN NÀY ANH ĐÃ GIẢI QUYẾT RỒI.**

Khuyến nghị ở A2 là lập một cây công khai riêng. Anh đã làm: cây
`19Q9sZoRPFuuN54X2cSJjmIHDQ3l2DdG2` ("CHỈ CHỪNG ĐÓ THÔI", có gắn sao) đang ở chế độ
UNLISTED, xếp theo chương, mỗi chương có tệp `00 – Đọc trước` và có `02 – Mục lục`
chung. Truy vấn `visibility = 'limited'` trên **cả hai cây** trả về rỗng: không còn
tệp hay thư mục riêng tư nào bên trong. Lỗi A1 là dấu vết cuối cùng của giai đoạn cũ,
và nay đã sửa.

Một điểm còn lệch, không phải lỗi, để anh biết: **cây A che số CCCD và số điện thoại
nhưng vẫn để hiện địa chỉ nhà** trong vài văn bản của cơ quan; **cây B che cả địa chỉ**.
Mức của cây A đúng với điều anh vừa chọn cho Công văn 4005 và 4006 ("che cccd & sđt
là dc"). Nếu anh muốn hai cây cùng một mức thì phải che lại địa chỉ ở cây A.


**B2 — Tên giáo viên bộ môn trong đơn công khai: ĐÃ KIỂM XONG, ĐƠN SẠCH.**

Bản Đơn khiếu nại 11/12/2025 đang nằm trong cả hai cây là **bản đã che tên GVBM**:

- Cây A, Chương III: `05 – Đơn khiếu nại 11-12-2025 (12.3).pdf`
  (`14z3llxrRgxlrN23sw4FqGZ-nuMZ2uojU`)
- Cây B, thư mục 02: `03 – 11-12-2025 – Đơn khiếu nại.pdf`
  (`1NrmFqEUIhCS5rIW84aO6yqBoCKBXCQn4`)

Hai tệp cùng dung lượng 1.008.547 byte — cùng một bản. Tôi rút toàn văn 3 trang: tên
giáo viên bị thay bằng `▇▇▇ ▇▇▇` ở cả hai chỗ nhắc tới, và **không còn trong lớp text**
(tìm chuỗi tên: không ra kết quả). Trang 2 có nhúng một ảnh trang; tôi bóc ảnh nhúng đó
ra bằng `pdfimages` — cách này đi vòng qua mọi lớp phủ — và hộp che vẫn còn nguyên trong
pixel. **Che thật, không bóc ra được.** Đơn cũng không có số CCCD, số điện thoại, email
hay địa chỉ.

**NHƯNG: việc che đó đang bị vô hiệu hoá ở chỗ khác.**

Đơn viết: *"Căn cứ vào hình ảnh chụp màn hình trao đổi giữa giáo viên ▇▇▇ ▇▇▇ và học
sinh (lúc 15:52)"*. Đúng tấm ảnh 15:52 ấy đang nằm công khai, **chưa che**, trong thư
mục mà Bài 1 dẫn thẳng:

> `Trước thao giảng` → `mo hinh Toan 8a1` → `gvbm - hd lam nha.jpg`
> (`1g_5S8d1sCJoMYqJWfil8GcnP2qx0OWZ2`)

Tấm này hiện **đầy đủ họ tên hiển thị của GVBM và ảnh đại diện có hình người**. Nội dung
tin nhắn khớp từng chữ với câu đơn trích ("Mình sẽ thu nhỏ và mở rộng nhà bằng tay, tháo
lắp cột nhà"), nên không thể là ảnh khác.

Hệ quả: ba bài viết gọi cô là "GVBM", lá đơn che tên cô bằng hộp đen — nhưng độc giả bấm
một cái vào link ở Bài 1 là biết tên cô. Công che trong đơn thành công cốc.

Và chính anh đã che tấm này rồi: cây B, thư mục `bằng chứng trực quan`, tệp
`2- gv hướng dẫn làm mô hình.JPG` (`1ZFsfLWgFSJ9-92dYa5IBFbRnx8V_xTLc`) là tờ đối chiếu
số 06, trong đó tấm 15:52 đã được phủ tròn đen lên ảnh đại diện và thanh đen lên tên.
Anh chỉ chưa thay bản thô trong thư mục nguồn.

**Đã làm:** dựng bản che theo đúng kiểu ấy (tròn đen, thanh đen), giữ nguyên mốc 15:52,
câu hỏi của học sinh, nguyên văn hai câu trả lời và biểu tượng cảm xúc; đã đưa lên đúng
thư mục `mo hinh Toan 8a1` với tên
`gvbm - hd lam nha - đã che tên và ảnh đại diện.jpg`
(`1yzhrKp_b3cLL_OF5bGlhaWkeBTC6D-BA`, UNLISTED).

**Không làm được:** xóa hoặc ghi đè bản thô. Drive trả `canEdit`, `canTrash`,
`canMoveItemWithinDrive` đều `false` cho `1g_5S8d1sCJoMYqJWfil8GcnP2qx0OWZ2` —
connector chỉ đụng được tệp do chính nó tạo. `share_file` chỉ cấp quyền, không thu hồi.

**Còn lại cho anh:** mở
`https://drive.google.com/file/d/1g_5S8d1sCJoMYqJWfil8GcnP2qx0OWZ2/view` và xóa tệp
`gvbm - hd lam nha.jpg`. Bản che đã nằm cạnh nó nên không mất chứng cứ nào.

Tệp còn lại trong cùng thư mục, `gvbm - hd lam mo hinh.jpg`
(`1rxqnreEqRmSJ9FeCFCvc6DrCkWrVY3ME`), chỉ hiện tên hội thoại dạng biển số `86A11671`,
không có tên người, không có số điện thoại — nhẹ hơn nhiều, nhưng vẫn là một manh mối.

**Tám ảnh tin nhắn với Hiệu trưởng: ĐÃ MỞ HẾT, KHÔNG LỘ SỐ ĐIỆN THOẠI.**

Cây B `05.1`–`05.5` và cây A Chương I mục `05`, `06`, `15`: đều là ảnh chụp màn hình SMS
trên iPhone, phần đầu chỉ hiện tên đã lưu trong danh bạ (`mr.Đăng`), không ảnh nào hiện
số điện thoại, không ảnh nào mở thẻ thông tin liên hệ. Đây là loại ảnh dễ lộ số nhất nên
tôi mở từng tấm, không đọc tên tệp.

**Một điều chỉnh về cách diễn đạt.**

Anh đã nói rõ: thông tin cá nhân được che trong hồ sơ là **của chính anh**, che để khỏi
bị làm phiền, **không phải vì nghĩa vụ pháp lý**. Vậy nên mọi chỗ trong bản checklist này
viện dẫn Luật Trẻ em 2016, Nghị định 56/2017/NĐ-CP và Nghị định 13/2023/NĐ-CP chỉ áp cho
**người khác** — học sinh (mục B1) và vợ anh (mục C1) — chứ không áp cho số CCCD, số điện
thoại và địa chỉ của anh. Với dữ liệu của anh, mức che bao nhiêu là tuỳ anh, không có
chuẩn nào bắt buộc, và chỗ "cây A còn hiện địa chỉ" ở trên là **một lựa chọn, không phải
một lỗi**.

---

## A. BA LỖI ĐÃ XÁC MINH ĐƯỢC, CẦN XỬ LÝ TRƯỚC KHI ĐĂNG

### A1. Đường dẫn trong Bài 2 vừa hỏng vừa là một quả bom chờ — ĐÃ SỬA trong bản text

| | |
|---|---|
| Đường dẫn cũ | `1yDwFny_fRIwtu7v_lM7c6OHr4keGGdSH` |
| Tên tệp | `06 – 16-07-2026 – Đơn bổ sung phường nhận 19-07 (bản công khai).pdf` |
| Quyền chia sẻ | **PRIVATE** → độc giả bấm vào sẽ thấy màn hình "Yêu cầu quyền truy cập" |
| Nội dung | Dòng đầu tệp tự ghi: "BẢN CHÉP CÔNG KHAI - **Chỉ che số CCCD**". Và đúng như vậy: **địa chỉ nhà đầy đủ đến số tổ, khu phố, và số điện thoại di động của anh nằm nguyên trong văn bản.** |
| Đường dẫn mới | `1z2XaDJUCt38oO6WZMTGqxbZqtLFsJz3u` — `06 – ... – Đơn bổ sung phường nhận 19-07 – **đã che vĩnh viễn**.pdf`, quyền UNLISTED |

**Tin tốt:** vì tệp cũ đang ở chế độ PRIVATE, địa chỉ và số điện thoại **chưa hề bị
lộ** qua đường dẫn ấy. Thiệt hại thực tế đến giờ chỉ là một đường dẫn chết trong bài.
Nhưng nếu có lúc nào anh đổi tệp ấy sang "bất kỳ ai có đường liên kết" — ví dụ khi dọn
Drive hay khi chia sẻ cả thư mục cha — thì địa chỉ nhà và số điện thoại ra công khai
ngay. Bản `đã che vĩnh viễn` đã có sẵn, Bài 3 cũng đang dùng chính bản ấy ở nhóm [1].
Tôi đã đổi trong tệp text của Bài 2.

**Việc anh cần làm:** nếu Bài 2 đã đăng với đường dẫn cũ, sửa lại link trong bài đã đăng.

### A2. Có hai "cây" hồ sơ song song, và cây được che kỹ hơn thì đang để riêng tư

Anh đã làm sẵn một bộ bản che rất cẩn thận, tên tệp ghi rõ mức che:

- `... - bản che thông tin cá nhân.pdf`
- `... - bản che thông tin cá nhân và liên kết.pdf`
- `05 – 12.3 - Đơn khiếu nại ngày 11-12-2025 - bản che thông tin cá nhân **và tên GVBM**.pdf`

Bộ này nằm trong một cây thư mục xếp theo chương (`06 – Chương VI – Những lần đôn đốc
(7 và 8-2026)`, thư mục cha `1Q7ggst4AiL5wEttHmGTYVrNh6DcMtkek`), và cây đó đang ở
chế độ **PRIVATE**.

Còn cây mà Danh mục dẫn chiếu đang trỏ tới thì ở chế độ **UNLISTED** (ai có link cũng
xem được) — và trong cây ấy có cả bản `đã che vĩnh viễn` (tốt) lẫn bản chỉ che CCCD.

Tôi đã quét toàn bộ thư mục riêng tư của anh để xem cây nào đang khoá. Kết quả:

- Cả cây `CHỈ CHỪNG ĐÓ THÔI` (`1Q7ggst4AiL5wEttHmGTYVrNh6DcMtkek`) với đủ các chương
  `00 - lời mở đầu`, `01 – Chương I` … `09 – Nhật ký`: **PRIVATE**.
- Cả một cây thứ hai xếp theo từng tài liệu (`2 - 11-12-2025 - Đơn khiếu nại gửi Hiệu
  trưởng…`, `3.1 - Đơn A…`, `3.2 - Đơn C…`, `3.3 - Đơn B…`, `5.1`, `5.3`, `6.1`, `6.2`,
  `6.3`, `7.1 - Đoàn ĐBQH`, `8.1`, `8.2`), thư mục cha
  `1PgTk5GShNYghZIjTGx7uwre7Uqv4xmQW`: **PRIVATE**. Tên thư mục ở cây này viết rất
  rõ diễn biến từng đơn — đây là tài sản tốt nhất của hồ sơ, mà độc giả không mở được.
- Thư mục `00 - BAN CHE TAM BAI 2 0712` (`1lrKUrvYo1jcwCbM0Ns-D5xBHQ33voFF9`, lập ngày
  07/12/2026): **PRIVATE**. Đây chính là nơi chứa tệp hỏng ở lỗi A1 — tức là hôm 07/12
  anh đang làm bản che cho Bài 2 trong thư mục nháp này và dán link từ đó vào bài,
  thay vì dán link từ thư mục đã công khai.

**Mặt tích cực:** không có gì bị lộ ngoài ý muốn. Các cây được che kỹ đang khoá đúng.

**Việc anh cần làm:** chọn dứt khoát một cây làm bộ mặt công khai. Khuyến nghị: lập
một thư mục `CÔNG KHAI` mới, chỉ bỏ vào đó bản che kỹ nhất của từng tài liệu, rồi trỏ
toàn bộ danh mục vào thư mục ấy. Đừng công khai cây đang dùng để làm việc.

**Quy tắc một dòng để sau này không lặp lại lỗi A1:** trước khi dán bất kỳ đường dẫn
nào vào bài, mở nó trong cửa sổ ẩn danh. Nếu thấy màn hình xin quyền thì đường dẫn ấy
đang trỏ vào thư mục nháp.

### A3. Hồ sơ công khai nêu đầy đủ họ tên Hiệu trưởng, trong khi cả ba bài viết thì không

Tôi xác minh được ở hai tệp đang ở chế độ UNLISTED và đang được dẫn trong danh mục:

- `1XgygUWWBYjnr9B-kGyVQZyZ4yOYljEJo` — Hồ sơ tố cáo 07/7 (nhóm [1] Bài 3): Mục II
  "NGƯỜI BỊ TỐ CÁO" ghi đầy đủ họ tên và chức vụ.
- `1zJ_qraRwuGPrt7uflu7JXFqIOfdKh3Mw` — Đơn A (nhóm [5] Bài 3): họ tên nằm cả trong
  dòng "V/v:" ở đầu đơn.

Trong khi đó cả ba bài viết đều gọi theo chức danh, không nêu tên ai.

**Đây là một quyết định của anh, không phải lỗi kỹ thuật — và rất có thể là chủ ý:**
người ký văn bản công vụ đang bị phản biện thì khác với giáo viên bộ môn (anh đã làm
hẳn một bản che tên GVBM). Nhưng hiện tại người đọc sẽ thấy một khoảng lệch: bài viết
"không nêu tên ai", hồ sơ kèm theo lại nêu tên một người. Có người sẽ gọi đó là không
nhất quán; có người sẽ đọc thành nhắm vào cá nhân — đúng cái mà anh đang tránh suốt
ba bài.

**Ba cách, anh chọn một:**

1. **Giữ nguyên và nói rõ nguyên tắc** trong bài: "Hồ sơ gốc có ghi tên người ký văn
   bản bị phản biện, vì đó là văn bản đã nộp cho cơ quan nhà nước theo quy định về
   đơn tố cáo, khiếu nại, khởi kiện. Tên giáo viên và tên học sinh thì tôi che ở mọi
   bản công khai." — Cách này minh bạch nhất và bảo vệ anh tốt nhất.
2. **Che tên trong bản công khai**, giữ bản đầy đủ để nộp cơ quan. Lập luận không yếu
   đi chút nào, vì điều anh phản biện là Công văn 87 và cách xử lý, không phải một con người.
3. Giữ nguyên, không nói gì. Tôi không khuyên cách này.

Tôi đã viết sẵn một ghi chú theo hướng (1) ở cuối cả ba Danh mục dẫn chiếu — anh xem,
giữ hay bỏ.

---

## B. BỐN VIỆC PHẢI TỰ KIỂM, TÔI KHÔNG MỞ HẾT ĐƯỢC

### B1. Ảnh và video có mặt học sinh — ưu tiên cao nhất

Bài 1 công khai thư mục `13P1na6ERUzH9I096wIgUjNN4UG3Dn48Q` ("Trước thao giảng") và
nói rõ trong đó có **hai video**. Thư mục này chứa hai thư mục con, đều UNLISTED:

- `1o_SHyiYLnaJg05aZ3CQ5EvqZyUWildPX` — tên: **"mo hinh Toan 8a1"**
- `16os047Eew-U_yPeulunpDjZhCVKnYUgP` — tên: "MHH"

Thư mục [7] `1D4_AVEP3IbNAuTo4V42_vlkHf9nxCThI` ("bằng chứng trực quan") cũng cần
kiểm tương tự.

**Phải mở từng ảnh, từng video và kiểm:** có mặt em nào không; có giọng em nào không;
có tên em nào trên sản phẩm, trên bảng, trong tin nhắn không; ảnh chụp lớp có nhận
diện được em nào không.

Căn cứ: Luật Trẻ em 2016 Điều 21 (quyền bí mật đời sống riêng tư); Nghị định
56/2017/NĐ-CP Điều 33 (công bố thông tin bí mật đời sống riêng tư của trẻ em từ 07
tuổi trở lên phải có sự đồng ý của trẻ và của cha, mẹ hoặc người giám hộ);
Nghị định 13/2023/NĐ-CP về bảo vệ dữ liệu cá nhân.

Đây là điểm dễ bị dùng để quay ngược lại anh nhất: cả ba bài đều lấy việc bảo vệ học
sinh làm lý do, nên một khuôn mặt trẻ con trong hồ sơ công khai sẽ thành lập luận
chống lại chính anh. Nếu cần giữ video để chứng minh độ khó kỹ thuật của chiếc thang,
cắt chỉ còn bàn tay và mô hình, bỏ tiếng, hoặc làm mờ mặt.

### B2. Tên giáo viên bộ môn trong các đơn được công khai

Anh có bản `... bản che thông tin cá nhân và tên GVBM.pdf`
(`1Ho6RMUJrRWzqWcJ5jc1mLQNxtXZV_lUj`) cho Đơn khiếu nại ngày 11/12/2025. Điều đó có
nghĩa bản **chưa che** có tên giáo viên.

**Phải kiểm:** mọi đường dẫn và mọi thư mục đang công khai, xem bản nào của Đơn khiếu
nại 11/12/2025 và của các phụ lục đang nằm ở đó. Nếu là bản chưa che, thay bằng bản
đã che tên GVBM.

### B3. Thư mục công khai làm lộ cả những tệp không được dẫn trong danh mục

Công khai một **thư mục** nghĩa là độc giả thấy **mọi tệp trong đó**, cả hôm nay và
cả những tệp anh bỏ vào sau này. Danh mục đang công khai 9 thư mục.

Tôi đã thấy trên Drive của anh những tệp sau, đều có chứa số điện thoại và địa chỉ nhà:

- `Handoff.txt`, `HANDOFF_context.txt`, `HANDOFF_vu_viec_5553_02-10-2026_ban5.txt`
- `00 - BAN GIAO - mo thoai moi doc file nay.md`
- `Chat vs dee (3).txt`, `Gemini gop y.txt` (log trao đổi với trợ lý AI)
- `NAP_VAO_04_Don_da_nop.zip`
- **`4 - DU PHONG - Sau 01-10-2026 neu tinh khong tra loi.pdf`** và bản `.docx`

Tệp cuối đáng lo nhất. Một tài liệu tên "DỰ PHÒNG – sau 01/10/2026 nếu tỉnh không trả
lời", nếu ra công khai, rất dễ bị đọc thành kịch bản gây áp lực chứ không phải hồ sơ
phản ánh. Nó không thuộc hồ sơ dẫn chứng và không nên nằm trong bất kỳ thư mục công khai nào.

**Phải kiểm:** mở lần lượt 9 thư mục đang công khai, xem đủ **tất cả** các trang, và
dời mọi tệp không phải chứng cứ ra ngoài.

### B4. "Che" bằng hộp đen có thể bóc ra được

Anh đã phân biệt `đã che vĩnh viễn` với `bản công khai`, nên chắc anh biết chuyện này.
Nhưng cần kiểm từng tệp, vì chỉ một tệp sót là đủ.

**Cách kiểm, làm trên chính tệp đã tải về từ link công khai:**

1. Mở PDF, bôi chọn vùng đã che, Ctrl+C, dán vào Notepad. Nếu ra chữ → lớp che chỉ
   là hình vẽ phủ lên, text vẫn nguyên bên dưới.
2. Ctrl+F trong PDF, tìm bốn số cuối của số điện thoại, tìm "Tổ 4", tìm "Khu phố",
   tìm 3 số cuối CCCD. Không được ra kết quả nào.
3. Kiểm siêu dữ liệu: Thuộc tính tệp → Tác giả, Tiêu đề, Chương trình tạo. Tên thật,
   tên máy, đường dẫn tệp gốc hay lọt vào đây.
4. Với tệp là **Google Docs** đang công khai — ví dụ
   `1B0aeuK86yKsH7gN9ScBQXLhukpTCDff4M3-2_s4TZz4` trong thư mục `1OthmQKbYmvzZYNQ1LgKtYC6F39eUdSP-` —
   nên xuất ra PDF rồi công khai bản PDF. Google Docs còn mang theo nhận xét và một số
   dấu vết chỉnh sửa; PDF phẳng thì không.

Cách che an toàn: xóa hẳn chữ rồi mới vẽ hộp, hoặc in ra PDF phẳng, hoặc chụp ảnh
trang đã che rồi ghép lại thành PDF.

---

## C. BA QUYẾT ĐỊNH TÔI KHÔNG TỰ THAY ANH LÀM

### C1. Dân tộc của vợ anh

Bài 1 nói rõ giáo viên dự giờ là vợ anh. Bài 3, mục 1 và mục 8, gọi giáo viên dự giờ
là "nhà giáo người Chăm" và "người dân tộc thiểu số".

Đặt hai bài cạnh nhau, người đọc biết: vợ anh, dạy ở trường nào, người dân tộc gì.
Nguồn gốc dân tộc là dữ liệu cá nhân được bảo vệ theo Nghị định 13/2023/NĐ-CP. Và đây
chính là người mà anh đã làm đơn đề nghị cơ quan bảo vệ, trong một hồ sơ mà đến nay
đề nghị bảo vệ ấy vẫn chưa có hồi âm — chị vẫn đang dạy ở ngôi trường bị phản ánh.

Nhưng tôi cũng thấy rõ: **đây là một căn cứ thực chất**, không phải chi tiết màu mè.
Nó là một trong sáu nhóm căn cứ đề nghị thu hồi Công văn 87 (nhóm "chính sách dân tộc
và biểu tượng giáo dục"), và nó đã nằm trong đơn gửi Ban Dân tộc tỉnh từ tháng 5. Bỏ
đi thì mất một tuyến lập luận.

**Ba cách:**

1. **Tách tuyến.** Giữ nguyên căn cứ chính sách dân tộc trong đơn và trong hồ sơ gửi
   cơ quan — nơi nó có tác dụng pháp lý thật. Trong bài Facebook thì chỉ gọi "giáo
   viên dự giờ", bỏ chữ chỉ dân tộc. Người đọc vẫn thẩm định được việc góp ý bị cắt;
   cơ quan vẫn phải trả lời căn cứ dân tộc. **Tôi nghiêng về cách này.**
2. Giữ nguyên, nhưng phải có sự đồng ý rõ ràng của chị — chị là người trưởng thành,
   có danh tính riêng, và là người gánh rủi ro nghề nghiệp trực tiếp, không phải anh.
3. Giữ chữ "người dân tộc thiểu số", bỏ tên dân tộc cụ thể. Nhẹ hơn cách 2, vẫn giữ
   được căn cứ.

Dù chọn cách nào, xin hỏi ý chị trước khi đăng. Đây là việc của chị nhiều hơn là
của anh.

### C2. Mã bưu gửi — tôi đề nghị GIỮ

Bài 3 có 11 mã bưu gửi. Tôi đã cân nhắc che chúng và quyết định **không che**, vì:

- Giá trị thẩm định cao: độc giả tự tra được "đơn có đến nơi ngày nào" — đúng tinh
  thần để người đọc tự kiểm.
- Người nhận đều là cơ quan nhà nước, không phải cá nhân.
- Người gửi là anh, mà anh đã tự nêu danh trong hồ sơ công khai. Che mã bưu gửi cũng
  không giấu được điều đó.
- Chính tên tệp chứng từ trên Drive đã có mã rồi
  (ví dụ `08 – TTCP – Ảnh tra cứu EI809849913VN ghi phát hoàn thành công.PNG`), nên
  che trong bài mà để nguyên trong tên tệp thì không được gì.

Rủi ro còn lại, anh tự lượng: trang tra cứu của một số đơn vị chuyển phát có hiển thị
tên người gửi, người nhận và đôi khi một phần số điện thoại. Nếu anh muốn an toàn
tuyệt đối thì che bốn ký tự giữa, ví dụ `EI8098****VN`, và để mã đầy đủ trong ảnh
chứng từ trên Drive. Tôi đã **không** sửa trong bản text — anh quyết.

### C3. Lớp 8A1 / 9A1 và nhóm 10 em

Bài 1 có: "Nhóm 3 gồm mười em, trong đó có con tôi" và "lần lượt hỏi ba em, trong đó
có con tôi", cùng tên trường và tên lớp.

Trong phạm vi lớp và trường, các em trong Nhóm 3 là nhận diện được với nhau và với
phụ huynh khác — nhất là "em trưởng nhóm". Con anh thì anh có quyền quyết định.
Chín em kia thì không.

Tôi **không** đề nghị bỏ tên lớp: nó có trong văn bản của trường rồi, và nó cần cho
việc thẩm định. Tôi chỉ đề nghị hai việc: đừng thêm chi tiết nào thu hẹp hơn nữa, và
tuyệt đối không công khai ảnh, video có mặt các em (xem B1). Tôi đã thêm vào cuối cả
ba Danh mục dẫn chiếu một dòng xin độc giả không suy đoán, không nêu tên học sinh.

---

## D. BA TRUY VẤN DRIVE ĐỂ ANH TỰ QUÉT

Dán vào khung tìm kiếm của Google Drive:

1. Tìm mọi tệp còn chứa số điện thoại của anh: gõ số di động của anh trong dấu
   ngoặc kép, ví dụ `"0xxx xxx xxx"`. Thử cả hai cách viết: có khoảng trắng và
   liền nhau, vì Drive coi đó là hai chuỗi khác nhau.
2. Tìm mọi tệp còn chứa địa chỉ nhà: `"Khu phố"` — rồi lọc tiếp bằng số tổ của anh.
3. Tìm mọi tệp còn chứa họ tên Hiệu trưởng (dùng đúng họ tên trong hồ sơ).

*(Tôi cố ý không viết số điện thoại và số tổ, số khu phố của anh ra tệp này — chính
tệp này cũng là một tệp có thể bị chia sẻ nhầm.)*

Với mỗi kết quả, hỏi hai câu: **tệp này có đang ở chế độ "bất kỳ ai có đường liên
kết" không?** và **tệp này có nằm trong một thư mục đang được công khai không?**
Nếu cả hai đều "có", xử lý trước khi đăng.

Lọc nhanh những tệp đang chia sẻ công khai: trong Drive, vào **Được chia sẻ** →
hoặc dùng bộ lọc chia sẻ "Bất kỳ ai có đường liên kết".

---

## E. THỨ TỰ LÀM, NẾU ANH ÍT THỜI GIAN

1. **B1** — ảnh, video học sinh. Không hoàn tác được nếu lỡ.
2. **A1** — sửa link trong Bài 2 nếu đã đăng.
3. **B3** — dời `4 - DU PHONG...` và các tệp bàn giao ra khỏi mọi thư mục công khai.
4. **A3 / C1** — hai quyết định về tên Hiệu trưởng và về dân tộc của vợ anh.
5. **B2, B4** — thay bản chưa che, kiểm hộp đen bóc được.
6. **A2** — lập thư mục `CÔNG KHAI` gọn gàng, trỏ danh mục vào đó.

---

## PHỤ LỤC CẬP NHẬT — 11/12/2026

### Mục mới: F1 — TÊN HỌC SINH TRONG ẢNH BẢN CAM KẾT ATGT — ĐÃ XỬ LÝ

- **Tệp:** `IMG_2183.JPG` (`12UDAPhI5T9IlDUVGXBjOLxs_4t45yeOW`), thư mục ATGT
  (`19k31H1FW9ZhgezPfzlzRH3A_UFWFmELG`), chế độ UNLISTED.
- **Nội dung hở:** dòng viết tay "Họ và tên học sinh: …" ghi đủ họ tên con anh,
  kèm "Lớp: 9.A1", trên Bản cam kết ATGT ngày 02/12/2026.
- **Vì sao nghiêm trọng:** ba bài viết và toàn bộ hồ sơ công khai không có tên
  cháu ở bất kỳ đâu. Bài 1 bản mới dẫn "Xin mọi người xem ảnh" ngay đoạn này.
- **Đã làm:** che dòng tên bằng thanh đen dán phẳng (không phải lớp phủ gỡ được).
  Giữ nguyên "Lớp: 9.A1", tiêu đề, ngày, tên cơ quan, toàn bộ nội dung cam kết,
  hai ô ký. Bản che: `1w_xkZ0sPZw1RHLTYrQ10sa-MDQqLqU0O`.
- **Còn lại cho anh:** xoá bản gốc `IMG_2183.JPG`.

### B4 (tiếp) — `gvbm - hd lam nha.jpg` đã vào thùng rác

Kiểm ngày 11/12: `trashed: true`. Chưa đóng hẳn: người có đường dẫn cũ vẫn mở
được trong 30 ngày. Xoá vĩnh viễn trong Thùng rác thì đóng ngay.

### Bốn ảnh biển báo — đạt

`IMG_2188`, `IMG_2189`, `IMG_2190`, `IMG_2191`: không mặt người nhận diện được,
không biển số xe đọc được, toạ độ in trên ảnh đều là nơi công cộng.

### Bốn video trong thư mục ATGT — CHƯA KIỂM

`20261210_112336.MOV`, `20261210_112249.MOV`, `20261210_112419.MOV`,
`1K9F72JA2_4SBCKO.MP4`. Quay sáng 10/12/2026, nhiều khả năng ở khu vực cổng
trường. Nếu đăng kèm thì phải kiểm mặt học sinh và biển số xe trước.

### Bài 2 và Bài 3 — che: ĐẠT

Đối chiếu mã mục giữa kho "bản che" riêng và các tệp đang công khai: 52 mã trùng
cả hai bên, 42 mã trùng từng byte; 10 mã còn lại đã truy hết và giải thích xong
(xem `00_BAO_CAO_RA_SOAT.md`, phụ lục 11/12/2026, mục D).
