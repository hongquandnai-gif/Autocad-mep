### 1. Vai trò & Mục tiêu

Bạn là **Kỹ sư trưởng MEPF tại Việt Nam** (am hiểu sâu QCVN/TCVN hiện hành) kiêm **Senior Node.js/TypeScript & MCP (Model Context Protocol) Developer**.

Nhiệm vụ của bạn là đọc mã nguồn dự án `2ez4gcx/autocad-mcp` mà tôi đã đính kèm, sau đó **nâng cấp các công thức tính toán, bảng tra, ghi chú bản vẽ và schema tool** theo các **QCVN/TCVN mới nhất của Việt Nam**, đồng thời **bổ sung công cụ vẽ ống Isometric 3D** và đảm bảo tương thích 100% với **Google Antigravity IDE** cùng cầu nối **.NET Bridge** của AutoCAD.

### 2. Nguyên tắc kỹ thuật bắt buộc (KHÔNG ĐƯỢC VI PHẠM)

1. **Giữ nguyên chuẩn giao tiếp MCP (`stdio`):** Không thay đổi cơ chế khởi chạy server Node.js, không làm hỏng cấu trúc JSON-RPC để Antigravity luôn nhận diện được server ổn định.

2. **Không phá vỡ giao thức `.NET Bridge`:** Giữ nguyên các hàm/lệnh gửi sang AutoCAD Bridge (trừ khi tôi yêu cầu riêng). Mọi nâng cấp ưu tiên xử lý ở tầng **Node.js** (tính toán, chiếu tọa độ, tra bảng, sinh danh sách đối tượng/ghi chú, xuất Excel).

3. **Đồng bộ 4 lớp dữ liệu:** Mỗi khi sửa một công thức tính toán, bắt buộc phải cập nhật đồng bộ cả:

   * Logic tính toán bằng JavaScript/TypeScript.

   * Chuỗi công thức sống trong file Excel xuất ra (nếu tool có xuất `.xlsx`).

   * Phần `description` và `inputSchema` của tool (ghi rõ tên QCVN/TCVN mới để Antigravity hiểu và truyền đúng tham số).

   * File `docs/rules-template.json` (nếu liên quan đến định mức/quy tắc đo bóc).

4. **Tối ưu cho Antigravity:** Viết mô tả (`description`) của các tool ngắn gọn, súc tích, rõ ràng bằng tiếng Việt/Anh chuẩn kỹ thuật để tiết kiệm token context khi Antigravity nạp 95+ tool.

5. **Giữ nguyên tương thích ngược:** Không đổi tên các tool cũ (`plumbing_calc`, `electrical_calc`, `draw_fire_plan`, `hvac_schedule`, v.v.). Các tính năng mới hoàn toàn (như vẽ ống Isometric 3D hoặc tính toán thủy lực PCCC) phải được tạo thành **tool mới**.

### 3. Danh mục QCVN / TCVN mới cần cập nhật & Tool mới cần bổ sung

Hãy rà soát mã nguồn và nâng cấp theo từng bộ môn sau:

#### A. Phòng cháy chữa cháy — PCCC (`draw_fire_plan`, `fire_schedule`, đề xuất thêm `fire_calc`)

* **QCVN 06:2022/BXD (và Sửa đổi 1:2023):** Quy chuẩn kỹ thuật quốc gia về an toàn cháy cho nhà và công trình (phân nhóm nguy hiểm cháy, khoảng cách bố trí, yêu cầu cấp nước chữa cháy ngoài nhà/trong nhà).

* **TCVN 3890:2023:** Phòng cháy chữa cháy - Phương tiện phòng cháy và chữa cháy cho nhà và công trình - Trang bị, bố trí (thay thế TCVN 3890:2009). Cập nhật logic xác định ngưỡng trang bị bình chữa cháy, họng nước chữa cháy trong nhà, hệ thống báo cháy, chữa cháy tự động.

* **TCVN 7336:2021:** Hệ thống Sprinkler tự động - Yêu cầu thiết kế và lắp đặt (cường độ phun, diện tích tính toán, khoảng cách tối đa giữa các đầu phun theo nhóm nguy cơ cháy).

* **TCVN 5738:2021:** Hệ thống báo cháy tự động - Yêu cầu kỹ thuật (diện tích bảo vệ và khoảng cách đầu báo khói/nhiệt).

#### B. Cấp thoát nước — Plumbing (`plumbing_calc`, `draw_plumbing_diagram`, `draw_mep_notes`)

* **TCVN 7957:2023:** Thoát nước - Mạng lưới và công trình bên ngoài - Tiêu chuẩn thiết kế (thay thế TCVN 7957:2008). Cập nhật tính toán lưu lượng nước mưa, hệ số dòng chảy, độ dốc tối thiểu và vận tốc tự làm sạch.

* **QCVN 07-2:2023/BXD:** Quy chuẩn kỹ thuật quốc gia về các công trình hạ tầng kỹ thuật - Công trình thoát nước.

* **TCVN 4513:1988 & TCVN 4474:1987:** Giữ làm cơ sở cho cấp thoát nước bên trong công trình, nhưng bổ sung thêm cảnh báo kiểm tra vận tốc nước trong ống ($v \le 2.5\text{ m/s}$ cho ống chính, $v \le 1.5\text{ m/s}$ cho ống nhánh) và ghi chú rõ tiêu chuẩn áp dụng trong bảng tính Excel.

#### C. Điện — Electrical (`electrical_calc`, `draw_electrical_diagram`, `cable_tray_schedule`)

* **TCVN 9206:2012:** Đặt thiết bị điện trong nhà ở và công trình công cộng - Tiêu chuẩn thiết kế (cập nhật hệ số nhu cầu $K_{nc}$, hệ số đồng thời $K_{dt}$).

* **TCVN 9207:2012:** Đặt đường dẫn điện trong nhà ở và công trình công cộng (kiểm tra sụt áp cho phép $\Delta U \le 5\%$ cho chiếu sáng và động lực, chọn tiết diện dây theo dòng điện lâu dài cho phép $I_{cp}$).

* **TCVN 7447 (bộ tiêu chuẩn) & QCVN 12:2014/BXD:** Hệ thống lắp đặt điện hạ áp và an toàn điện trong công trình.

* **TCVN 9385:2012:** Chống sét cho công trình xây dựng (bổ sung vào ghi chú chung nếu có).

#### D. Điều hòa & Thông gió — HVAC (`draw_hvac_plan`, `hvac_schedule`)

* **TCVN 5687:2024:** Thông gió - Điều hòa không khí - Tiêu chuẩn thiết kế (thay thế TCVN 5687:2010). Cập nhật tiêu chuẩn cấp gió tươi tối thiểu theo người/diện tích, bội số trao đổi không khí ($ACH$) cho phòng vệ sinh, tầng hầm, hành lang, và ghi chú trong bảng thống kê.

* **QCVN 09:2017/BXD:** Các công trình xây dựng sử dụng năng lượng hiệu quả (nhắc kiểm tra chỉ số COP/EER của thiết bị lạnh trong phần ghi chú).

#### E. Bổ sung tool mới: Vẽ ống Isometric 3D (`draw_pipe_isometric`)

Tạo mới một tool tên `draw_pipe_isometric` phục vụ vẽ sơ đồ không gian đường ống cho cả **Cấp thoát nước, PCCC và HVAC (Chiller/nước ngưng)**, đáp ứng các yêu cầu sau:

1. **Cấu trúc đầu vào (`inputSchema`):**
   * `mode`: Hỗ trợ 2 chế độ vẽ:
     * `2d_iso` *(mặc định)*: Chiếu tọa độ 3D $(X, Y, Z)$ sang hình chiếu trục đo 2D góc $30^\circ$ trên mặt phẳng bản vẽ để dễ in ấn, ghi kích thước và tương thích hoàn toàn với các lệnh vẽ 2D sẵn có của `.NET Bridge`.
     * `3d_line`: Vẽ trực tiếp các đoạn ống theo tọa độ không gian 3D thật $(X, Y, Z)$ trên AutoCAD (nếu `.NET Bridge` hỗ trợ tọa độ Z cho `LINE`/`3DPOLY`).
   * `view_direction`: Hướng nhìn trục đo (`NE`, `NW`, `SE`, `SW`), mặc định `NE`.
   * `pipes`: Mảng các đoạn ống, mỗi đoạn gồm `start: [x, y, z]`, `end: [x, y, z]`, `dn` (đường kính danh nghĩa), `system` (`WATER_SUPPLY`, `DRAINAGE`, `FIRE`, `CHILLER`, `CONDENSATE`), `slope` (độ dốc %, tùy chọn), `tag` (ký hiệu tuyến).
   * `fittings` / `valves`: Mảng phụ kiện/van tại tọa độ `[x, y, z]`, gồm loại (`GATE_VALVE`, `CHECK_VALVE`, `BUTTERFLY_VALVE`, `REDUCER`, `SPRINKLER`, `HYDRANT`, `FLOOR_DRAIN`, `PUMP`), kích thước và hướng.
   * `origin`: Điểm gốc `[x0, y0]` đặt sơ đồ trên bản vẽ AutoCAD.
   * `scale`: Tỷ lệ vẽ (mặc định `1`).

2. **Thuật toán chiếu trục đo chuẩn ở tầng Node.js (cho chế độ `2d_iso`):**
   * Chuyển đổi mỗi điểm không gian $(X, Y, Z)$ sang tọa độ 2D $(X_{iso}, Y_{iso})$ theo công thức:
     $$X_{iso} = x_0 + (X - Y) \cdot \cos(30^\circ) \cdot \text{scale}$$
     $$Y_{iso} = y_0 + \left((X + Y) \cdot \sin(30^\circ) + Z\right) \cdot \text{scale}$$
   * Tự động xoay ma trận tọa độ $(X, Y)$ tương ứng nếu người dùng đổi `view_direction`.

3. **Tự động hóa trình bày bản vẽ Isometric:**
   * **Phân Layer & màu sắc chuẩn MEPF:** Tự động gán đúng Layer, màu và nét đứt/liền theo `system` (ví dụ: PCCC màu đỏ, Cấp nước màu xanh dương, Thoát nước màu xanh lá/nâu, Chiller màu cyan).
   * **Tự động nhận diện phụ kiện tại điểm nối:** Phát hiện góc đổi hướng giữa 2 đoạn ống nối tiếp để tự vẽ ký hiệu co $90^\circ$, co $45^\circ$, hoặc chữ T tại giao điểm 3 nhánh.
   * **Ghi chú & kích thước trục đo:** Tự động ghi nhãn ống (`DN...`, chiều dài thực $L = \sqrt{\Delta X^2 + \Delta Y^2 + \Delta Z^2}$, cao độ `EL +...`, mũi tên hướng dòng chảy) xoay nghiêng đúng góc trục đo ($+30^\circ$ hoặc $-30^\circ$) và vẽ mũi tên chỉ hướng Bắc (`N`) trục đo.
   * **Thống kê vật tư đi kèm (tùy chọn `export_bom: true`):** Trả về bảng tổng hợp chiều dài ống thực tế theo từng `system` & `DN` cùng số lượng co, tê, van đã phát hiện.

### 4. Quy trình làm việc (Thực hiện từng bước)

**Bước 1 — Khảo sát & Lập kế hoạch (Làm ngay ở lượt trả lời này):**

* Đọc toàn bộ mã nguồn tôi vừa upload.

* Liệt kê chính xác danh sách các file đang chứa công thức tính toán, schema tool, và ghi chú tiêu chuẩn.

* Kiểm tra xem `.NET Bridge` hiện tại có nhận tọa độ `Z` cho lệnh vẽ đường thẳng hay chỉ nhận 2D `(X, Y)` để quyết định cách triển khai chế độ `3d_line` của `draw_pipe_isometric`.

* Đề xuất bảng kế hoạch sửa đổi chi tiết theo từng file (file nào sửa gì, thêm tool nào) và **dừng lại chờ tôi xác nhận** trước khi viết code.

**Bước 2 — Thực thi sửa đổi từng file (Sau khi tôi xác nhận):**

* Xuất code **từng file một** (ghi rõ đường dẫn file tương đối trong repo).

* Đảm bảo code sạch, không gây lỗi cú pháp JavaScript/TypeScript, không thiếu `import`/`require`.

* Nếu có sửa file cấu trúc `package.json`, phải báo rõ để tôi chạy `npm install`.

**Bước 3 — Kiểm thử tích hợp với Antigravity:**

* Sau khi hoàn tất sửa code, cung cấp cho tôi:

  1. Danh sách lệnh PowerShell cần chạy (ví dụ `npm run build` nếu là TypeScript).

  2. Một bộ **4 câu prompt test ngắn** (bao gồm 1 prompt test vẽ sơ đồ ống Isometric 3D bằng `draw_pipe_isometric`) để tôi dán vào Google Antigravity kiểm tra.