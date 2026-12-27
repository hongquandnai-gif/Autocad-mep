// Complete bilingual (Vietnamese / English) reference for all 97 AutoCAD MCP commands.
// Grouped by AEC / MEPF discipline with applicable Vietnamese QCVN/TCVN codes and usage notes.

export const CATEGORIES = [
  { id: 'all', vi: 'Tất cả 97 lệnh', en: 'All 97 Commands' },
  { id: 'fire', vi: 'PCCC', en: 'Fire Protection' },
  { id: 'plumbing', vi: 'Cấp thoát nước & Ống 3D/Iso', en: 'Plumbing & Pipe Iso' },
  { id: 'electrical', vi: 'Điện, Chống sét & Máng cáp', en: 'Electrical & Cable Tray' },
  { id: 'hvac', vi: 'Điều hòa & Thông gió', en: 'HVAC & Energy' },
  { id: 'arch', vi: 'Kiến trúc & Nội thất', en: 'Architecture & Interior' },
  { id: 'struct', vi: 'Kết cấu', en: 'Structure' },
  { id: 'qa', vi: 'Kiểm tra, Khối lượng & Hồ sơ', en: 'QA, Takeoff & Sheets' },
  { id: 'core', vi: 'CAD cơ bản, Ảnh/PDF & Hệ thống', en: 'Core CAD, Media & Bridge' },
];

/**
 * Bilingual metadata indexed by exact MCP tool name.
 * Fields: cat, vi, en, std? (applicable QCVN/TCVN), sampleVi?, sampleEn?, upgraded?
 */
export const COMMAND_DOCS = {
  // ---- 1. FIRE PROTECTION (PCCC) ----
  fire_calc: {
    cat: 'fire', upgraded: true,
    std: 'QCVN 06:2022/BXD (SĐ 1:2023) · TCVN 7336:2021 · TCVN 5738:2021 · TCVN 3890:2023',
    vi: 'Tính toán sơ bộ thủy lực chữa cháy, lưu lượng Sprinkler & họng nước trong/ngoài nhà, thể tích bể nước PCCC, cột áp & công suất cụm bơm (chính/dự phòng/bù áp), ước tính đầu báo cháy theo chiều cao trần và bình chữa cháy; xuất bảng tính Excel có công thức.',
    en: 'Preliminary fire hydraulic calculation covering Sprinkler & indoor/outdoor hydrant flows, fire water tank volume, duty/standby/jockey pump head and motor power, ceiling-height detector estimate, and portable extinguisher count with a live-formula Excel workbook.',
    sampleVi: 'Dùng fire_calc tính PCCC sơ bộ cho văn phòng 8 tầng, 4000 m², nhóm Sprinkler 2, xuất Excel.',
    sampleEn: 'Run fire_calc for an 8-storey 4000 m² office (Sprinkler group 2) and export live Excel.',
  },
  draw_fire_plan: {
    cat: 'fire', upgraded: true,
    std: 'QCVN 06:2022/BXD (SĐ 1:2023) · TCVN 7336:2021 · TCVN 5738:2021 / 7568-14:2025 · TCVN 3890:2023 · TCVN 13456:2022',
    vi: 'Vẽ mặt bằng PCCC theo tầng gồm 3 chế độ: báo cháy (đầu báo khói/nhiệt theo TCVN 5738:2021 hoặc TCVN 7568-14:2025, nút ấn, chuông, tủ trung tâm, đi dây), chữa cháy (mạng ống & đầu phun Sprinkler nhóm 1–7, tủ họng nước vách tường) và thoát nạn (bình chữa cháy theo 3 mức nguy hiểm, đèn EXIT, đèn sự cố).',
    en: 'Draw floor fire protection plans across 3 modes: fire alarm (smoke/heat detectors per TCVN 5738:2021 or TCVN 7568-14:2025, call points, sounders, FACP, wiring), fire fighting (Sprinkler groups 1–7, piping, hose cabinets), and escape (3-tier extinguishers, EXIT signs, emergency lights).',
    sampleVi: 'Vẽ mặt bằng báo cháy và sprinkler tầng 1 theo TCVN 5738:2021 (trần cao 3,5 m) bằng draw_fire_plan.',
    sampleEn: 'Draw floor 1 fire alarm and sprinkler plans per TCVN 5738:2021 (3.5 m ceiling) using draw_fire_plan.',
  },
  fire_schedule: {
    cat: 'fire', upgraded: true,
    std: 'TCVN 3890:2023 · TCVN 7336:2021 · TCVN 5738:2021 · QCVN 10:2025/BCA',
    vi: 'Thống kê thiết bị và vật tư PCCC theo từng phòng và toàn nhà (đầu báo, tủ trung tâm, đầu phun Sprinkler, ống thép chữa cháy, tủ vòi, bình chữa cháy, đèn EXIT/sự cố), kèm bảng tính Excel có công thức.',
    en: 'Generate room-by-room and building-wide fire protection device schedules and material BOQ (detectors, FACP, sprinklers, steel piping, hose cabinets, extinguishers, exit/emergency lights) with live Excel export.',
  },

  // ---- 2. PLUMBING & PIPE ISOMETRIC ----
  draw_pipe_isometric: {
    cat: 'plumbing', upgraded: true,
    std: 'ISO 6412-2 · AIA/ISO Layers (P-CW, P-HW, P-WASTE, P-SOIL, F-SPK-PIPE, M-CHWS, M-CHWR)',
    vi: 'Vẽ sơ đồ không gian tuyến ống MEP từ tọa độ 3D [x, y, z] ở hai chế độ: hình chiếu trục đo 2D Isometric 30° (4 góc nhìn NE/NW/SE/SW, mũi tên dòng chảy, nhãn cao độ, ký hiệu van/thiết bị, mũi tên hướng Bắc, bảng BOM trong AutoCAD) hoặc đường ống 3D thật (3d_line). Tự động phát hiện nút giao 3D (co 90°/45°, tê, tứ thông, côn thu) và xuất Excel BOM theo chiều dài thật 3D.',
    en: 'Draw 3D/Isometric MEP pipe networks from 3D coordinates [x, y, z] in 2D Isometric (30° projection across NE/NW/SE/SW views, flow arrows, elevation tags, isometric valve/equipment symbols, North arrow, AutoCAD BOM table) or true 3D Line mode. Auto-detects 3D junctions (90°/45° elbows, tees, crosses, reducers) and exports a true-length Excel BOM.',
    sampleVi: 'Dùng draw_pipe_isometric vẽ sơ đồ 2d_iso góc nhìn NE cho tuyến ống chữa cháy DN100/DN80/DN50 có van cổng và xuất Excel BOM.',
    sampleEn: 'Use draw_pipe_isometric in 2d_iso NE view for a DN100/DN80/DN50 fire pipe network with gate valves and Excel BOM.',
  },
  plumbing_calc: {
    cat: 'plumbing', upgraded: true,
    std: 'TCVN 4513:1988 · TCVN 4474:1987 · TCVN 7957:2023 · QCVN 07-2:2023/BXD',
    vi: 'Tính toán lưu lượng cấp nước, cỡ ống và kiểm tra vận tốc trục đứng (≤ 2,5 m/s) & ống nhánh (≤ 1,5 m/s), dung tích két nước, cột áp bơm, thoát nước mưa mái, bể tự hoại, bổ sung tính toán thoát nước mưa & nước thải ngoài nhà (Q = ψ·q·F/10000, i_min = 1/D, v = 0,7–4,0 m/s, khoảng cách hố ga), xuất bảng tính Excel có công thức.',
    en: 'Calculate water demand, pipe sizing with riser (≤ 2.5 m/s) & branch (≤ 1.5 m/s) velocity checks, roof tank & pump head, roof rainwater, septic tank volume, and external storm/sewer drainage (Q = ψ·q·F/10000, i_min = 1/D, v = 0.7–4.0 m/s, manhole spacing) with live Excel export.',
    sampleVi: 'Chạy plumbing_calc kiểm tra vận tốc cấp nước và tính thoát nước ngoài nhà khu đất 1200 m², cống mưa D300, xuất Excel.',
    sampleEn: 'Run plumbing_calc to verify supply velocities and size external drainage for a 1200 m² site (D300 storm), exporting Excel.',
  },
  draw_plumbing_plan: {
    cat: 'plumbing', upgraded: true,
    std: 'TCVN 4513:1988 · TCVN 4474:1987 · TCVN 7957:2023',
    vi: 'Vẽ mặt bằng cấp nước (nước lạnh, nước nóng PPR) hoặc thoát nước (thoát phân, thoát rửa, thoát mưa, thông hơi uPVC) theo từng tầng cùng hộp kỹ thuật, thiết bị vệ sinh, bể tự hoại, hố ga, máy bơm và két nước.',
    en: 'Draw floor water supply (cold/hot PPR) or drainage plans (soil, waste, rainwater, vent uPVC) with pipe shafts, fixtures, pump, roof tank, septic tank, and manholes.',
  },
  draw_plumbing_diagram: {
    cat: 'plumbing', upgraded: true,
    std: 'TCVN 4513:1988 · TCVN 4474:1987 · QCVN 07-2:2023/BXD',
    vi: 'Vẽ sơ đồ nguyên lý trục đứng cấp nước, sơ đồ trục đứng thoát nước, hoặc bản vẽ chi tiết cấu tạo bể tự hoại 3 ngăn và hố ga kiểm tra.',
    en: 'Draw supply and drainage riser schematic diagrams, or detailed septic tank and inspection manhole construction drawings.',
  },

  // ---- 3. ELECTRICAL, EARTHING & CABLE TRAY ----
  electrical_calc: {
    cat: 'electrical', upgraded: true,
    std: 'TCVN 9206:2012 · TCVN 9207:2012 · TCVN 9385:2012 · TCVN 7447 · QCVN 12:2014/BXD',
    vi: 'Tính phụ tải điện theo hệ số nhu cầu Knc & đồng thời Kđt, chọn aptomat (CB/RCBO) & tiết diện cáp (kiểm tra Iz), kiểm tra sụt áp tổng đường trục + nhánh ΔU ≤ 5%, thông số nối đất an toàn (R ≤ 4 Ω) & chống sét (R ≤ 10 Ω), thống kê khối lượng và xuất Excel có công thức.',
    en: 'Calculate electrical loads using demand/diversity factors (Knc/Kđt), size breakers and cables (Iz check), verify combined feeder+branch voltage drop ΔU ≤ 5%, specify safety earthing (R ≤ 4 Ω) & lightning protection (R ≤ 10 Ω), and export BOQ & live Excel.',
    sampleVi: 'Chạy electrical_calc tính phụ tải điện, sụt áp tổng ≤ 5% và tiếp địa chống sét theo TCVN 9206/9207/9385.',
    sampleEn: 'Run electrical_calc for load sizing, ΔU ≤ 5% voltage drop, and lightning/earthing compliance per TCVN 9206/9207/9385.',
  },
  draw_electrical_plan: {
    cat: 'electrical', upgraded: true,
    std: 'TCVN 9206:2012 · TCVN 9207:2012 · QCVN 12:2014/BXD',
    vi: 'Vẽ mặt bằng chiếu sáng hoặc mặt bằng ổ cắm – động lực cho từng tầng: bố trí đèn, công tắc, ổ cắm, điều hòa, bình nóng lạnh, tủ điện tầng và tuyến đi dây theo từng lộ.',
    en: 'Draw floor lighting or power plans including luminaires, switches, sockets, AC/heater outlets, distribution boards, and circuit wiring routes.',
  },
  draw_electrical_diagram: {
    cat: 'electrical', upgraded: true,
    std: 'TCVN 9206:2012 · TCVN 9207:2012 · TCVN 9385:2012',
    vi: 'Vẽ sơ đồ nguyên lý một sợi kèm bảng tủ điện, hoặc sơ đồ cấp điện trục đứng kèm chi tiết hệ thống tiếp địa an toàn & chống sét.',
    en: 'Draw single-line diagrams with distribution board schedules, or vertical power riser diagrams with earthing and lightning protection details.',
  },
  draw_cable_tray_plan: {
    cat: 'electrical', upgraded: true,
    std: 'TCVN 9207:2012 · TCVN 7447 · QCVN 12:2014/BXD · TCVN 9385:2012',
    vi: 'Vẽ mặt bằng thang máng cáp điện lực – điện nhẹ, ống luồn dây, ổ mạng LAN/dữ liệu, kèm ghi chú liên kết đẳng thế nối đất máng cáp.',
    en: 'Draw power and ELV cable tray layouts, conduit runs, data outlets, and equipotential earthing notes over the floor plan.',
  },
  cable_tray_schedule: {
    cat: 'electrical', upgraded: true,
    std: 'TCVN 9207:2012 · TCVN 7447',
    vi: 'Thống kê khối lượng thang máng cáp, giá đỡ, ty ren, ống luồn, dây điện và cáp mạng LAN.',
    en: 'Generate bill of quantities for cable trays, supports, threaded rods, conduits, power wires, and data cables.',
  },
  lighting_calc: {
    cat: 'electrical',
    std: 'TCVN 7114-1:2008 · QCVN 09:2017/BXD',
    vi: 'Kiểm tra độ rọi chiếu sáng cho từng phòng theo TCVN 7114-1: tính độ rọi trung bình Em, độ rọi tối thiểu Emin, độ đồng đều U0 và mật độ công suất chiếu sáng LPD.',
    en: 'Verify room-by-room lighting illuminance against TCVN 7114-1, reporting Em, Emin, uniformity U0, and lighting power density (LPD).',
  },
  draw_mep_notes: {
    cat: 'electrical', upgraded: true,
    std: 'TCVN 9206/9207/9385 · TCVN 4513/4474/7957 · QCVN 07-2/12',
    vi: 'Vẽ bảng ghi chú chung, ký hiệu quy ước và chữ viết tắt cho bộ bản vẽ Điện hoặc Cấp thoát nước theo các QCVN/TCVN hiện hành.',
    en: 'Draw general notes, symbol legends, and abbreviations tables for the electrical or plumbing drawing sets per current QCVN/TCVN standards.',
  },

  // ---- 4. HVAC & ENERGY ----
  draw_hvac_plan: {
    cat: 'hvac', upgraded: true,
    std: 'TCVN 5687:2024 · QCVN 09:2017/BXD · Layers M-CHWS / M-CHWR',
    vi: 'Vẽ mặt bằng điều hòa không khí và thông gió: tính tải lạnh, gió tươi theo max(theo người, theo diện tích), thông gió tầng hầm (6 ACH / sự cố 10 ACH), chọn dàn lạnh/dàn nóng, kiểm tra COP tối thiểu QCVN 09:2017/BXD, vẽ tuyến ống gas/nước ngưng/ống gió.',
    en: 'Draw air conditioning and ventilation plans: cooling loads, fresh air via max(per-person, per-area), basement ventilation (6 ACH / 10 ACH fire), unit sizing with QCVN 09:2017/BXD minimum COP checks, refrigerant/condensate pipes, and ductwork.',
  },
  hvac_schedule: {
    cat: 'hvac', upgraded: true,
    std: 'TCVN 5687:2024 · QCVN 09:2017/BXD',
    vi: 'Xuất bảng tính tải lạnh, kiểm tra hiệu suất năng lượng COP/EER theo QCVN 09:2017/BXD, thống kê thiết bị – ống gió – vật tư điều hòa thông gió kèm file Excel có công thức.',
    en: 'Generate cooling load calculations, QCVN 09:2017/BXD COP/EER efficiency compliance checks, and HVAC equipment/duct BOQ with live Excel workbook.',
  },

  // ---- 5. ARCHITECTURE & INTERIOR ----
  draw_plan: {
    cat: 'arch',
    vi: 'Vẽ mặt bằng kiến trúc hoàn chỉnh trong một bước: tường có hatch vật liệu & xử lý giao tường, cửa đi/cửa sổ đục tường, cột, lưới trục đánh số, cầu thang, nhãn phòng đo diện tích thực và chuỗi kích thước bao ngoài.',
    en: 'Draw a complete floor plan in one step: walls with clean junctions and material hatch, doors/windows cut into walls, columns, grids with bubbles, stairs, rooms with measured areas, and exterior dimension chains.',
  },
  draw_elevation: {
    cat: 'arch',
    vi: 'Vẽ mặt đứng kiến trúc suy xuất trực tiếp từ mô hình mặt bằng của draw_plan (khớp tuyệt đối tường, cửa, cột và lưới trục).',
    en: 'Draw architectural elevations derived directly from the draw_plan model so walls, openings, columns, and grid lines always stay in sync.',
  },
  draw_section: {
    cat: 'arch',
    vi: 'Vẽ mặt cắt kiến trúc dọc theo đường cắt chỉ định từ mặt bằng draw_plan (kèm hướng nhìn và ký hiệu mặt cắt).',
    en: 'Draw an architectural section cut along a specified line from the draw_plan model with matching section marks and viewing direction.',
  },
  draw_door_schedule: {
    cat: 'arch',
    vi: 'Lập bảng thống kê cửa đi, cửa sổ kèm hình chiếu kích thước từ mô hình mặt bằng hoặc mô hình SketchUp.',
    en: 'Create the architectural door and window schedule from draw_plan openings or an imported SketchUp model.',
  },
  draw_stair_detail: {
    cat: 'arch',
    vi: 'Vẽ bản vẽ chi tiết cầu thang chữ U (mặt bằng, mặt cắt bậc thang, kích thước bậc/chiếu nghỉ) từ mặt bằng draw_plan.',
    en: 'Draw U-shaped staircase architectural detail sheets (plan, section, riser/tread dimensions) derived from draw_plan.',
  },
  draw_roof_plan: {
    cat: 'arch',
    vi: 'Vẽ mặt bằng mái bằng (độ dốc thoát nước, phễu thu nước mái, tường chắn mái) từ mặt bằng draw_plan.',
    en: 'Draw flat roof plans with drainage slopes, roof drains, and parapet outlines derived from draw_plan.',
  },
  draw_cover_sheet: {
    cat: 'arch',
    vi: 'Vẽ tờ bìa hồ sơ thiết kế cho bộ bản vẽ kiến trúc, kết cấu, nội thất hoặc MEP.',
    en: 'Draw the cover sheet for an architectural, structural, interior, or MEP drawing set.',
  },
  draw_drawing_list: {
    cat: 'arch',
    vi: 'Tự động lập bảng danh mục bản vẽ dựa trên các layout/khung tên hiện có trong bản vẽ.',
    en: 'Automatically generate the drawing list table from the sheets and layouts in the current drawing.',
  },
  draw_furniture_plan: {
    cat: 'arch',
    vi: 'Vẽ mặt bằng bố trí nội thất theo từng phòng với block đồ rời và khoảng trống giao thông.',
    en: 'Draw room-by-room furniture layout plans using standard furniture blocks and clearances.',
  },
  draw_floor_finish_plan: {
    cat: 'arch',
    vi: 'Vẽ mặt bằng lát sàn kèm ký hiệu mã vật liệu gạch/gỗ/đá và diện tích từng khu vực.',
    en: 'Draw floor finish plans with material hatch patterns, finish tags, and room areas.',
  },
  draw_wall_finish_plan: {
    cat: 'arch',
    vi: 'Vẽ mặt bằng hoàn thiện tường (sơn, ốp gạch, lam gỗ, giấy dán tường) theo từng cạnh phòng.',
    en: 'Draw wall finish plans indicating paint, tiling, cladding, and paneling per room wall.',
  },
  draw_ceiling_plan: {
    cat: 'arch',
    vi: 'Vẽ mặt bằng trần đèn (Reflected Ceiling Plan) kèm cao độ trần thạch cao, giật cấp và vị trí đèn.',
    en: 'Draw reflected ceiling plans (RCP) with ceiling heights, soffits, and luminaire layouts.',
  },
  draw_key_plan: {
    cat: 'arch',
    vi: 'Vẽ mặt bằng định vị ký hiệu cửa (kèm bảng tra mã) hoặc mặt bằng đánh dấu hướng nhìn mặt đứng nội thất từng phòng.',
    en: 'Draw door/window key plans with tag schedules or room interior-elevation key plans.',
  },
  draw_detail_callout: {
    cat: 'arch',
    vi: 'Vẽ ký hiệu trích chi tiết (số thứ tự chi tiết trên số hiệu bản vẽ có liên kết Field tới layout) kèm đường dẫn.',
    en: 'Place a detail callout symbol (detail number over sheet number field linked to its layout) with leader.',
  },
  draw_interior_elevation: {
    cat: 'arch',
    vi: 'Triển khai 4 mặt đứng nội thất các bức tường bên trong một phòng đặt cạnh nhau.',
    en: 'Draw unfolded interior wall elevations of a room viewed from inside, arranged side by side.',
  },
  draw_joinery_detail: {
    cat: 'arch',
    vi: 'Vẽ bản vẽ triển khai chi tiết đồ gỗ (tủ bếp, tủ áo, kệ trưng bày) kèm mặt cắt cấu tạo.',
    en: 'Draw joinery shop drawings (kitchen cabinetry, wardrobes, display casework) with sections.',
  },
  draw_finish_quantities: {
    cat: 'arch',
    vi: 'Lập bảng khối lượng hoàn thiện kiến trúc theo từng tầng (xây tường, trát, sơn, lát sàn, ốp tường, trần).',
    en: 'Calculate floor-by-floor architectural finish quantities (masonry, plaster, paint, flooring, tiling, ceilings).',
  },
  material_schedule: {
    cat: 'arch',
    vi: 'Lập bảng thống kê vật liệu hoàn thiện theo mã vật liệu, quy cách và khu vực sử dụng.',
    en: 'Generate a finish and material schedule summarizing material codes, specifications, and locations.',
  },
  furniture_schedule: {
    cat: 'arch',
    vi: 'Đếm số lượng đồ nội thất từ các block trên bản vẽ và đối chiếu với bảng dự toán/khối lượng.',
    en: 'Count furniture items from placed blocks and reconcile the counts against a schedule or bill.',
  },
  insert_plan_symbols: {
    cat: 'arch',
    vi: 'Chuyển mô hình SketchUp sang bản vẽ 2D (nội thất dạng block, tường, cửa, trần đèn có cao độ, mặt đứng) và cập nhật khi mô hình thay đổi.',
    en: 'Convert a SketchUp model into 2D AutoCAD plans (furniture blocks, walls, doors, ceiling plans with heights, elevations) with in-place updates.',
  },

  // ---- 6. STRUCTURAL ENGINEERING ----
  structural_calc: {
    cat: 'struct',
    std: 'TCVN 5574:2018 · TCVN 2737:2023',
    vi: 'Tính toán sơ bộ kết cấu khung bê tông cốt thép (sàn, dầm, cột, móng) từ mặt bằng draw_plan theo tiêu chuẩn TCVN.',
    en: 'Run preliminary reinforced-concrete frame structural calculations (slabs, beams, columns, footings) from draw_plan per TCVN standards.',
  },
  draw_structure_plan: {
    cat: 'struct',
    vi: 'Vẽ mặt bằng kết cấu dầm sàn cho từng tầng trên bộ layer kết cấu chuyên dụng từ mặt bằng draw_plan.',
    en: 'Draw structural slab and beam framing plans for a floor derived from draw_plan on structural layers.',
  },
  draw_structure_detail: {
    cat: 'struct',
    vi: 'Vẽ chi tiết cấu kiện bê tông cốt thép ở tỷ lệ chi tiết (1:20 cho mặt cắt, 1:25 cho dầm/móng) trên layer S-CONC, S-REBR.',
    en: 'Draw reinforced-concrete structural details at detail scale (1:20 sections, 1:25 beams/footings) on structural layers.',
  },
  draw_beam_schedule: {
    cat: 'struct',
    vi: 'Lập bảng mặt cắt dầm và bố trí thép dọc/thép đai cho bộ hồ sơ kết cấu.',
    en: 'Draw the beam section schedule showing longitudinal bars and stirrups for the structural set.',
  },
  draw_slab_rebar_plan: {
    cat: 'struct',
    vi: 'Vẽ mặt bằng bố trí cốt thép sàn lớp dưới/lớp trên (thép mũ) kèm bảng thống kê thép sàn.',
    en: 'Draw slab reinforcement plans (bottom mesh and top negative bars) with accompanying bar schedule.',
  },
  draw_column_schedule: {
    cat: 'struct',
    vi: 'Vẽ bảng thống kê cột: mặt cắt cột, bảng cốt thép và triển khai đứng vị trí nối chồng/thép đai.',
    en: 'Draw column schedules with cross-sections, reinforcement tables, and vertical lap/tie elevations.',
  },
  rebar_schedule: {
    cat: 'struct',
    vi: 'Lập bảng thống kê cốt thép (hình dạng thanh, đường kính, chiều dài, số lượng, tổng khối lượng kg).',
    en: 'Create a rebar bending and weight schedule (bar shape, diameter, cut length, count, total mass in kg).',
  },
  draw_quantity_schedule: {
    cat: 'struct',
    vi: 'Tổng hợp bảng thống kê cốt thép và bê tông cho toàn bộ hồ sơ kết cấu.',
    en: 'Compile the comprehensive bar and concrete quantity schedule across the entire structural set.',
  },
  verify_quantities: {
    cat: 'struct',
    vi: 'Kiểm tra độc lập khối lượng kết cấu và hoàn thiện bằng bộ đo khối 3D (solid modeler) của AutoCAD.',
    en: 'Independently verify structural and finish bills of quantities by re-measuring geometry with AutoCAD’s solid modeler.',
  },
  draw_structure_notes: {
    cat: 'struct',
    vi: 'Vẽ bảng ghi chú chung kết cấu (mác bê tông, mác thép, chiều dày lớp bảo vệ, chiều dài neo/nối chồng).',
    en: 'Draw tabular structural general notes (concrete grades, steel grades, cover, anchorage and lap lengths).',
  },

  // ---- 7. QA, TAKEOFF & SHEETS ----
  quantity_takeoff: {
    cat: 'qa',
    std: 'Phụ lục VI Thông tư 13/2021/TT-BXD (PL6) · NET · Custom JSON',
    vi: 'Bóc tách khối lượng theo layer/block (chiều dài, diện tích, số lượng) và xuất file CSV mở trực tiếp trong Excel.',
    en: 'Extract quantities by layer and block (lengths, areas, counts) and export Excel-ready CSV files.',
  },
  check_drawing: {
    cat: 'qa',
    vi: 'Kiểm tra chất lượng bản vẽ (QA): đối tượng trùng lặp, đường bao hở, lỗi font SHX tiếng Việt, đối tượng nằm trên layer Defpoints…',
    en: 'Run drawing quality checks for duplicates, open boundaries, broken Vietnamese SHX text, entities on Defpoints, and more.',
  },
  check_annotations: {
    cat: 'qa',
    vi: 'Phát hiện kích thước bị sửa chữ thủ công sai giá trị thực và nhãn diện tích không khớp diện tích phòng, đồng thời hỗ trợ sửa tự động.',
    en: 'Detect overridden dimensions with wrong values and room area labels that disagree with measured geometry, with automated fixes.',
  },
  standardize_layers: {
    cat: 'qa',
    vi: 'Chuẩn hóa layer bản vẽ nhận từ đơn vị khác về một bộ chuẩn duy nhất (chạy thử dry-run kiểm tra bảng ánh xạ trước khi áp dụng).',
    en: 'Map inconsistent layers from external drawings onto a single layer standard with a preview dry run first.',
  },
  clean_drawing: {
    cat: 'qa',
    vi: 'Dọn dẹp bản vẽ: xóa đối tượng trùng lặp, đoạn thẳng dài bằng 0, chữ rỗng và gộp các đoạn thẳng chồng lấn.',
    en: 'Clean up drawings by removing duplicates, zero-length entities, empty texts, and merging overlapping lines.',
  },
  revision_cloud: {
    cat: 'qa',
    vi: 'Khoanh đám mây sửa đổi (revision cloud) quanh khu vực điều chỉnh kèm tam giác đánh số hiệu chỉnh.',
    en: 'Draw revision clouds around modified areas with numbered revision delta triangles.',
  },
  compare_drawings: {
    cat: 'qa',
    vi: 'So sánh bản vẽ hiện tại với phiên bản cũ lưu trên đĩa và tự động khoanh mây những vị trí thay đổi.',
    en: 'Compare the open drawing against an earlier DWG version on disk and cloud all changed regions.',
  },
  describe_drawing: {
    cat: 'qa',
    vi: 'Đọc cấu trúc toàn bộ bản vẽ: các tờ layout, khung bản vẽ, khung tên, danh sách hình chiếu theo loại, tầng, tỷ lệ và vùng nhìn.',
    en: 'Inspect the full map of a drawing: sheets, frames, title blocks, and views with kind, floor, scale, and bounding window.',
  },
  describe_folder: {
    cat: 'qa',
    vi: 'Quét toàn bộ thư mục bản vẽ DWG mà không cần mở từng file để lập sổ đăng ký bản vẽ và hình chiếu.',
    en: 'Scan an entire folder of drawings without opening them to produce a register of sheets and views.',
  },
  read_plan: {
    cat: 'qa',
    vi: 'Đọc mặt bằng từ bản vẽ do người khác vẽ thành dữ liệu mô hình mặt bằng có cấu trúc để xem trước hoặc kế thừa triển khai tiếp.',
    en: 'Parse a third-party floor plan drawing into a structured plan model for previewing or adopting in place.',
  },
  list_views: {
    cat: 'qa',
    vi: 'Liệt kê các vùng hình chiếu đã lưu trạng thái trong bản vẽ (tool nào đã vẽ, tham số gốc) để cập nhật lại tại chỗ.',
    en: 'List tracked views stored in the drawing (originating tool, saved arguments, plan link) for in-place updates.',
  },
  measure_model: {
    cat: 'qa',
    vi: 'Đo thể tích các khối lăng trụ, thể tích hợp nhất (union) và diện tích mặt có lỗ rỗng bằng nhân dựng khối AutoCAD.',
    en: 'Measure volumes of prisms, boolean unions, and perforated face areas using AutoCAD’s solid modeler.',
  },
  retitle_view: {
    cat: 'qa',
    vi: 'Đổi tiêu đề hình chiếu và tự động co giãn đường gạch chân vừa khít với tiêu đề mới.',
    en: 'Rename view titles and automatically refit the title underline to match the new text width.',
  },
  update_title_blocks: {
    cat: 'qa',
    vi: 'Cập nhật đồng loạt số hiệu chỉnh (revision), ngày phát hành và thông tin dự án vào khung tên tất cả các bản vẽ.',
    en: 'Batch-update revision numbers, dates, and project fields across title blocks on every sheet.',
  },
  list_texts: {
    cat: 'qa',
    vi: 'Liệt kê toàn bộ chuỗi văn bản duy nhất trong bản vẽ kèm ngôn ngữ và handle để rà soát hoặc dịch thuật.',
    en: 'List distinct text strings in a drawing along with detected language and entity handles for review or translation.',
  },
  update_texts: {
    cat: 'qa',
    vi: 'Cập nhật nội dung văn bản cho nhiều đối tượng cùng lúc theo handle trong một thao tác (phục vụ dịch song ngữ hoặc hiệu đính).',
    en: 'Batch-update text strings across many entities by handle in a single step (ideal for translation or corrections).',
  },
  replace_text: {
    cat: 'qa',
    vi: 'Tìm và thay thế văn bản trên toàn bộ Text, MText, Attribute, Dimension, Table và bên trong Block.',
    en: 'Find and replace text across texts, attributes, dimensions, tables, and block definitions.',
  },
  convert_vietnamese_text: {
    cat: 'qa',
    vi: 'Chuyển đổi văn bản tiếng Việt gõ bằng bảng mã cũ TCVN3 (.VnTime) sang Unicode chuẩn và đổi kiểu chữ sang Arial.',
    en: 'Convert legacy TCVN3 (.VnTime) encoded Vietnamese text to Unicode and migrate text styles to Arial.',
  },
  create_layout: {
    cat: 'qa',
    vi: 'Tạo tờ bản vẽ (Layout Paper Space) kèm khung tên chuẩn và khung nhìn Viewport đúng tỷ lệ.',
    en: 'Create a paper-space sheet layout with a title block and scaled model viewport.',
  },
  export_pdf: {
    cat: 'qa',
    vi: 'Xuất các tờ Layout ra tập tin PDF nhiều trang sẵn sàng in ấn.',
    en: 'Plot drawing layouts into a multi-page printable PDF file.',
  },

  // ---- 8. CORE CAD, MEDIA & BRIDGE ----
  ping: {
    cat: 'core',
    vi: 'Kiểm tra kết nối TCP giữa MCP server và add-in ACAD MCP Bridge đang chạy trong AutoCAD.',
    en: 'Check TCP connectivity between the MCP server and the ACAD MCP Bridge add-in inside AutoCAD.',
  },
  install_autocad_bridge: {
    cat: 'core',
    vi: 'Cài đặt add-in .NET ACAD MCP Bridge vào AutoCAD (chỉ cần chạy một lần đầu, sau đó khởi động lại AutoCAD).',
    en: 'Install the .NET ACAD MCP Bridge add-in into AutoCAD (one-time setup, then restart AutoCAD).',
  },
  drawing_info: {
    cat: 'core',
    vi: 'Xem tổng quan bản vẽ đang mở: đường dẫn file, đơn vị, giới hạn tọa độ, số lượng layer/block/layout.',
    en: 'Return an overview of the active drawing: file path, units, extents, and counts of layers, blocks, and layouts.',
  },
  list_layers: {
    cat: 'core',
    vi: 'Liệt kê danh sách layer cùng màu sắc, nét vẽ, trạng thái bật/tắt và số lượng đối tượng trên từng layer.',
    en: 'List all layers with their color, linetype, visibility state, and entity counts.',
  },
  list_blocks: {
    cat: 'core',
    vi: 'Liệt kê các định nghĩa block và số lần chèn (block reference) trên bản vẽ.',
    en: 'List block definitions and their reference counts in the drawing.',
  },
  query_entities: {
    cat: 'core',
    vi: 'Tìm kiếm đối tượng theo bộ lọc (layer, loại đối tượng, vùng tọa độ) và đọc chi tiết hình học của chúng.',
    en: 'Query entities by layer, type, or spatial window and inspect their exact geometry and properties.',
  },
  selection_info: {
    cat: 'core',
    vi: 'Đọc thông tin các đối tượng người dùng đang chọn trực tiếp trên màn hình AutoCAD.',
    en: 'Inspect properties and geometry of the objects currently selected in AutoCAD.',
  },
  setup_layers: {
    cat: 'core', upgraded: true,
    std: 'AIA / ISO 13567 (bao gồm M-CHWS, M-CHWR)',
    vi: 'Khởi tạo bộ layer chuẩn kiến trúc – kết cấu – MEP (đã bổ sung M-CHWS, M-CHWR) hoặc tạo danh sách layer tùy chỉnh.',
    en: 'Create the standard AEC/MEP layer set (including M-CHWS and M-CHWR) or custom layers with colors and lineweights.',
  },
  setup_styles: {
    cat: 'core',
    vi: 'Cài đặt đơn vị bản vẽ (mm), kiểu chữ hiển thị tốt tiếng Việt Unicode và kiểu kích thước theo tỷ lệ in.',
    en: 'Configure drawing units, Vietnamese-safe Unicode text styles, and plot-scaled dimension styles.',
  },
  draw_entities: {
    cat: 'core',
    vi: 'Vẽ trực tiếp các đối tượng hình học AutoCAD: đường thẳng 2D/3D (line), polyline, cung tròn, chữ, hatch, kích thước, block và bảng.',
    en: 'Draw AutoCAD primitives directly: 2D/3D lines, polylines, arcs, circles, text, hatches, dimensions, blocks, and tables.',
  },
  define_block: {
    cat: 'core',
    vi: 'Tạo mới định nghĩa Block từ danh sách đối tượng hình học đặc tả.',
    en: 'Define a reusable AutoCAD block from a list of entity specifications.',
  },
  transform_entities: {
    cat: 'core',
    vi: 'Biến đổi đối tượng: di chuyển (move), sao chép (copy), xoay (rotate), phóng to/thu nhỏ (scale), đối xứng (mirror), mảng (array), offset và phá vỡ (explode).',
    en: 'Transform entities via move, copy, rotate, scale, mirror, array, offset, or explode operations.',
  },
  stretch_entities: {
    cat: 'core',
    vi: 'Kéo giãn một phần bản vẽ tại chỗ tương tự lệnh STRETCH (dịch chuyển tường trong khi đường kích thước tự động chạy theo).',
    en: 'Stretch part of a drawing in place like AutoCAD STRETCH so associative dimensions update automatically.',
  },
  set_properties: {
    cat: 'core',
    vi: 'Thay đổi thuộc tính đối tượng: layer, màu sắc, kiểu nét, nội dung chữ hoặc giá trị thuộc tính block (attribute).',
    en: 'Modify entity properties including layer, color, linetype, text content, and block attributes.',
  },
  delete_entities: {
    cat: 'core',
    vi: 'Xóa các đối tượng theo danh sách handle.',
    en: 'Delete drawing entities by their handle IDs.',
  },
  select_entities: {
    cat: 'core',
    vi: 'Chọn sẵn (highlight) một nhóm đối tượng trong AutoCAD để người dùng thao tác tiếp.',
    en: 'Highlight and select specified entities inside the AutoCAD viewport.',
  },
  undo: {
    cat: 'core',
    vi: 'Hoàn tác bước thao tác gần nhất (mỗi lệnh chỉnh sửa của MCP được gom thành đúng 1 bước Undo).',
    en: 'Undo the last command step (every MCP edit is grouped into a single atomic AutoCAD Undo step).',
  },
  purge_drawing: {
    cat: 'core',
    vi: 'Dọn bỏ các block, kiểu chữ, layer rỗng không dùng trong bản vẽ (vẫn giữ lại bộ layer tiêu chuẩn).',
    en: 'Purge unused blocks, styles, and empty layers while preserving standard template layers.',
  },
  run_lisp: {
    cat: 'core',
    vi: 'Thực thi trực tiếp đoạn mã AutoLISP trong phiên AutoCAD đang mở.',
    en: 'Execute an AutoLISP expression directly inside the active AutoCAD session.',
  },
  set_view: {
    cat: 'core',
    vi: 'Phóng to/thu nhỏ (Zoom Extents, Zoom Window) hoặc thiết lập vùng nhìn trong AutoCAD.',
    en: 'Zoom to extents, focus on a coordinate window, or adjust the current AutoCAD view.',
  },
  screenshot: {
    cat: 'core',
    vi: 'Chụp ảnh màn hình vùng bản vẽ hiện tại để AI quan sát và kiểm tra trực quan.',
    en: 'Render the current drawing view to an image so the assistant can visually inspect the drafting result.',
  },
  view_image: {
    cat: 'core',
    vi: 'Mở xem ảnh tham chiếu kèm tính năng cắt vùng (crop) và phủ lưới tọa độ pixel.',
    en: 'Inspect an image file with optional cropping and pixel coordinate grid overlay.',
  },
  attach_image: {
    cat: 'core',
    vi: 'Chèn ảnh tham chiếu làm lớp nền (underlay) đã hiệu chỉnh đúng tỷ lệ thực trong bản vẽ.',
    en: 'Attach a reference image as a scale-calibrated underlay in AutoCAD.',
  },
  manage_images: {
    cat: 'core',
    vi: 'Quản lý ảnh đính kèm: liệt kê, tạm ẩn (unload), tải lại (reload), thay thế ảnh mới, gỡ bỏ và dọn dẹp.',
    en: 'List, unload, reload, replace, detach, and purge attached raster reference images.',
  },
  import_pdf: {
    cat: 'core',
    vi: 'Đọc và vẽ lại trang bản vẽ PDF thành đối tượng CAD thật (đường nét, chữ và kích thước đúng tỷ lệ).',
    en: 'Redraw a PDF drawing page into native AutoCAD vector geometry, real text, and scaled dimensions.',
  },
  retype_pdf_text: {
    cat: 'core',
    vi: 'Chuyển các chữ bị vỡ nét (strokes) từ file PDF thành đối tượng Text thật có thể chỉnh sửa.',
    en: 'Replace stroked vector text imported from PDFs with editable native AutoCAD text entities.',
  },
  import_drawing: {
    cat: 'core',
    vi: 'Chèn một file DWG/DXF khác (ví dụ bản xuất 2D từ SketchUp) vào bản vẽ hiện tại.',
    en: 'Insert an external DWG/DXF file (such as a SketchUp 2D export) into the active drawing.',
  },
  new_drawing: {
    cat: 'core',
    vi: 'Tạo một bản vẽ mới từ file mẫu (template .dwt).',
    en: 'Create a new AutoCAD drawing from a template.',
  },
  open_drawing: {
    cat: 'core',
    vi: 'Mở một file bản vẽ DWG/DXF có sẵn trên máy.',
    en: 'Open an existing DWG/DXF drawing from disk.',
  },
  save_drawing: {
    cat: 'core',
    vi: 'Lưu bản vẽ hiện tại dưới định dạng DWG hoặc DXF.',
    en: 'Save the active drawing as DWG or DXF.',
  },
  close_drawing: {
    cat: 'core',
    vi: 'Đóng bản vẽ hiện tại (chỉ bỏ qua thay đổi chưa lưu khi bật cờ discard).',
    en: 'Close the active drawing (unsaved changes are discarded only when explicitly requested).',
  },
};
