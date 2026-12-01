// Dữ liệu Lý thuyết Địa lí 10, 11, 12 chuẩn chương trình GDPT mới
window.THEORY_DATA = [
  // ==================== ĐỊA LÍ 12 (TRỌNG TÂM) ====================
  {
    id: 'd12-vitri',
    grade: '12',
    topic: 'Vị trí địa lí & Phạm vi lãnh thổ',
    title: 'Vị trí địa lí và phạm vi lãnh thổ Việt Nam',
    duration: '4 phút',
    summary: 'Nắm chắc tọa độ cực, hệ quả tự nhiên – kinh tế – xã hội của vị trí cầu nối và phạm vi đất liền, vùng biển, vùng trời.',
    sections: [
      {
        heading: '1. Vị trí địa lí chiến lược',
        bullets: [
          'Nằm ở rìa phía đông bán đảo Đông Dương, gần trung tâm khu vực Đông Nam Á.',
          'Hệ tọa độ trên đất liền: Cực Bắc 23°23\'B (Lũng Cú, Tuyên Quang — sau sáp nhập 2025), Cực Nam 8°34\'B (Cà Mau), Cực Tây 102°09\'Đ (Điện Biên), Cực Đông 109°24\'Đ (Khánh Hoà).',
          'Từ năm 2025, nước ta gồm 34 tỉnh, thành phố trực thuộc Trung ương (6 thành phố: Hà Nội, Hải Phòng, Huế, Đà Nẵng, TP. Hồ Chí Minh, Cần Thơ và 28 tỉnh) chia thành 6 vùng kinh tế – xã hội.'
        ]
      },
      {
        heading: '2. Phạm vi lãnh thổ toàn vẹn',
        bullets: [
          'Vùng đất: Diện tích hơn 331 nghìn km², đường biên giới dài >4.600 km (giáp Trung Quốc, Lào, Campuchia) và đường bờ biển dài 3.260 km.',
          'Vùng biển (diện tích khoảng 1 triệu km²): Gồm 5 bộ phận — Nội thủy, Lãnh hải (12 hải lí), Vùng tiếp giáp lãnh hải, Vùng đặc quyền kinh tế (200 hải lí) và Thềm lục địa.',
          'Vùng trời: Khoảng không gian bao trùm lên lãnh thổ nước ta.'
        ]
      },
      {
        heading: '3. Ý nghĩa tự nhiên & kinh tế – xã hội',
        bullets: [
          'Tự nhiên: Quy định tính chất nhiệt đới ẩm gió mùa, tài nguyên sinh vật và khoáng sản vô cùng phong phú, thiên nhiên phân hóa đa dạng.',
          'Kinh tế – xã hội: Nằm trên ngã tư đường hàng hải – hàng không quốc tế, thuận lợi mở cửa hội nhập, đồng thời có vị trí đặc biệt quan trọng về an ninh quốc phòng.'
        ]
      }
    ],
    keywords: ['Nội chí tuyến', 'Múi giờ số 7', 'Bờ biển 3.260 km', '5 bộ phận vùng biển', '200 hải lí', 'Cầu nối Đông Nam Á'],
    memoryTip: 'Mẹo nhớ 4 điểm cực (sau sáp nhập 2025): "Bắc Tuyên (Lũng Cú, Tuyên Quang) – Nam Cà (Cà Mau) – Tây Điện (Điện Biên) – Đông Khánh (Khánh Hoà)". Nhớ 5 vùng biển từ trong ra ngoài: "Nội → Lãnh → Tiếp → Đặc → Thềm".',
    mindmap: {
      root: 'Vị trí & Lãnh thổ VN',
      branches: [
        { title: 'Vị trí địa lí', leaves: ['Đông bán đảo Đông Dương', 'Nội chí tuyến BCB', 'Múi giờ số 7', 'Giáp Biển Đông'] },
        { title: 'Phạm vi lãnh thổ', leaves: ['Vùng đất (>331 nghìn km²)', 'Vùng biển (~1 triệu km²)', 'Vùng trời', 'Hoàng Sa & Trường Sa'] },
        { title: 'Ý nghĩa', leaves: ['Nhiệt đới ẩm gió mùa', 'Giao lưu quốc tế', 'Phát triển kinh tế biển', 'An ninh quốc phòng'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:00', title: 'Định vị trên bản đồ', script: 'Xác định 4 điểm cực trên Atlat trang 4–5 và đường chí tuyến Bắc chạy ngay phía bắc lãnh thổ.' },
      { time: '01:00 – 02:30', title: 'Phân biệt 5 vùng biển', script: 'Đường cơ sở làm mốc: bên trong là Nội thủy, ra 12 hải lí là Lãnh hải, 200 hải lí là Đặc quyền kinh tế.' },
      { time: '02:30 – 04:00', title: 'Từ khóa làm trắc nghiệm', script: 'Vị trí nội chí tuyến → nhiệt độ cao, 2 lần Mặt Trời lên thiên đỉnh. Giáp Biển Đông → mưa nhiều, độ ẩm cao.' }
    ]
  },
  {
    id: 'd12-thiennhien',
    grade: '12',
    topic: 'Thiên nhiên nhiệt đới ẩm gió mùa',
    title: 'Thiên nhiên nhiệt đới ẩm gió mùa & Phân hóa đa dạng',
    duration: '5 phút',
    summary: 'Cơ chế hoạt động của gió mùa mùa đông, gió mùa mùa hạ và quy luật phân hóa Bắc – Nam, Đông – Tây, theo độ cao.',
    sections: [
      {
        heading: '1. Khí hậu nhiệt đới ẩm gió mùa',
        bullets: [
          'Tính nhiệt đới: Tổng bức xạ lớn, nhiệt độ trung bình năm >20°C (trừ vùng núi cao), số giờ nắng 1.400–3.000 giờ/năm.',
          'Tính ẩm: Lượng mưa trung bình 1.500–2.000 mm/năm, độ ẩm không khí trên 80%, cân bằng ẩm luôn dương.',
          'Gió mùa mùa đông (T11–T4): Gió mùa Đông Bắc thổi từng đợt, đầu mùa lạnh khô, cuối mùa lạnh ẩm có mưa phùn ở Bắc Bộ; suy yếu ở dãy Bạch Mã.',
          'Gió mùa mùa hạ (T5–T10): Đầu mùa gió Tây Nam từ Bắc Ấn Độ Dương gây mưa Nam Bộ – Tây Nguyên và hiệu ứng Phơn khô nóng ở Trung Bộ; giữa – cuối mùa gió Tây Nam bán cầu Nam kết hợp dải hội tụ nhiệt đới gây mưa lớn cả nước.'
        ]
      },
      {
        heading: '2. Thiên nhiên phân hóa theo 3 chiều',
        bullets: [
          'Bắc – Nam (ranh giới dãy Bạch Mã 16°B): Phía Bắc khí hậu nhiệt đới ẩm gió mùa có mùa đông lạnh; Phía Nam cận xích đạo gió mùa nóng quanh năm (2 mùa mưa – khô rõ rệt).',
          'Đông – Tây: Biển & thềm lục địa → Đồng bằng ven biển → Đồi núi (Đông Bắc vs Tây Bắc; Đông Trường Sơn vs Tây Nguyên có sự đối lập mùa mưa – khô).',
          'Theo độ cao (3 đai): Đai nhiệt đới gió mùa (chân núi), Đai cận nhiệt đới gió mùa trên núi, Đai ôn đới gió mùa trên núi (>2.600m chỉ có ở Hoàng Liên Sơn).'
        ]
      }
    ],
    keywords: ['Dãy Bạch Mã', 'Gió mùa Đông Bắc', 'Hiệu ứng Phơn', 'Cân bằng ẩm dương', 'Đai ôn đới >2.600m', 'Hoàng Liên Sơn'],
    memoryTip: 'Nhớ nhanh 3 cặp đối lập: "Bắc lạnh – Nam nóng (qua Bạch Mã)"; "Tây Nguyên mưa hạ – Đông Trường Sơn mưa thu đông"; "Ôn đới trên núi chỉ có duy nhất ở Hoàng Liên Sơn (>2.600m)".',
    mindmap: {
      root: 'Thiên nhiên VN',
      branches: [
        { title: 'Nhiệt đới ẩm gió mùa', leaves: ['Nhiệt >20°C', 'Mưa 1.500–2.000mm', 'Gió mùa Đông Bắc', 'Gió mùa Tây Nam'] },
        { title: 'Phân hóa Bắc – Nam', leaves: ['Ranh giới Bạch Mã', 'Bắc có mùa đông lạnh', 'Nam cận xích đạo 2 mùa'] },
        { title: 'Đông – Tây & Độ cao', leaves: ['Biển – Đồng bằng – Núi', '3 đai cao', 'Đất feralit & đất mùn'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:30', title: 'Cơ chế 2 mùa gió', script: 'Phân biệt gió Tây Nam đầu mùa (gây gió Lào khô nóng) và gió Tây Nam giữa – cuối mùa (mưa trên toàn quốc).' },
      { time: '01:30 – 03:20', title: 'Phân hóa Bắc – Nam & Đông – Tây', script: 'Giải thích vì sao Huế – Đà Nẵng mưa nhiều vào thu đông do gió Đông Bắc kết hợp bức chắn dãy Trường Sơn.' },
      { time: '03:20 – 05:00', title: '3 đai cao đặc trưng', script: 'Miền Bắc hạ thấp độ cao đai nhiệt đới (600–700m), miền Nam cao hơn (900–1.000m) do nền nhiệt cao hơn.' }
    ]
  },
  {
    id: 'd12-dancu',
    grade: '12',
    topic: 'Dân cư, Lao động & Đô thị hóa',
    title: 'Dân số, Lao động và Quá trình Đô thị hóa',
    duration: '4 phút',
    summary: 'Đặc điểm dân số đông, cơ cấu dân số vàng đang già hóa, chất lượng lao động và xu hướng đô thị hóa ở Việt Nam.',
    sections: [
      {
        heading: '1. Dân số và phân bố dân cư',
        bullets: [
          'Dân số đông (đạt 101,3 triệu người năm 2024 theo Atlat trang 17, gồm 39,0 triệu thành thị và 62,3 triệu nông thôn), có 54 dân tộc.',,
          'Đang ở thời kì cơ cấu dân số vàng nhưng tốc độ già hóa dân số nhanh; tỉ lệ gia tăng tự nhiên giảm.',
          'Phân bố chưa hợp lí: Tập trung dày đặc ở đồng bằng (nhất là Đồng bằng sông Hồng), thưa thớt ở trung du và miền núi.'
        ]
      },
      {
        heading: '2. Lao động và Đô thị hóa',
        bullets: [
          'Nguồn lao động dồi dào, cần cù, tiếp thu nhanh khoa học kĩ thuật; tuy nhiên tỉ lệ lao động qua đào tạo còn cần nâng cao.',
          'Cơ cấu lao động chuyển dịch tích cực: Giảm tỉ trọng nông – lâm – thủy sản, tăng công nghiệp – xây dựng và dịch vụ.',
          'Đô thị hóa diễn ra nhanh nhưng tỉ lệ dân thành thị còn thấp hơn trung bình khu vực; phân bố đô thị không đều giữa các vùng.'
        ]
      }
    ],
    keywords: ['Hơn 100 triệu dân', 'Cơ cấu dân số vàng', 'ĐB sông Hồng đông nhất', 'Chuyển dịch lao động', 'Đô thị hóa'],
    memoryTip: 'So sánh 2 vùng cực điểm mật độ: "Đông nhất: Đồng bằng sông Hồng (>1.000 người/km²) · Thưa nhất: Tây Bắc và Tây Nguyên". Nhớ công thức: Mật độ = Dân số / Diện tích.',
    mindmap: {
      root: 'Dân cư & Đô thị hóa',
      branches: [
        { title: 'Dân số', leaves: ['>100 triệu người', '54 dân tộc', 'Cơ cấu vàng → Già hóa'] },
        { title: 'Lao động', leaves: ['Dồi dào, tăng nhanh', 'Giảm nông nghiệp', 'Tăng CN & Dịch vụ'] },
        { title: 'Đô thị hóa', leaves: ['Tỉ lệ thành thị tăng', 'Số lượng đô thị tăng', 'Đông Nam Bộ cao nhất'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:20', title: 'Quy mô & Cơ cấu dân số', script: 'Phân tích tác động 2 mặt của dân số đông: thị trường tiêu thụ lớn nhưng gây sức ép việc làm, môi trường.' },
      { time: '01:20 – 02:40', title: 'Chuyển dịch cơ cấu lao động', script: 'Tốc độ chuyển dịch lao động theo ngành luôn chậm hơn chuyển dịch cơ cấu GDP.' },
      { time: '02:40 – 04:00', title: 'Đô thị hóa & Bài tập mật độ', script: 'Lưu ý đổi đơn vị khi tính mật độ dân số: triệu người → nghìn người hoặc người, chia cho km².' }
    ]
  },
  {
    id: 'd12-kinhte',
    grade: '12',
    topic: 'Các ngành & Vùng kinh tế VN',
    title: 'Chuyển dịch cơ cấu kinh tế, Ngành & Vùng kinh tế',
    duration: '5 phút',
    summary: 'Xu hướng chuyển dịch cơ cấu ngành, thế mạnh của Nông nghiệp, Công nghiệp, Dịch vụ và 6 vùng kinh tế – xã hội.',
    sections: [
      {
        heading: '1. Chuyển dịch cơ cấu kinh tế',
        bullets: [
          'Theo ngành: Giảm tỉ trọng nông – lâm – thủy sản; tăng mạnh tỉ trọng công nghiệp – xây dựng và dịch vụ theo hướng công nghiệp hóa, hiện đại hóa.',
          'Theo thành phần kinh tế: Kinh tế Nhà nước giữ vai trò chủ đạo; kinh tế ngoài Nhà nước và khu vực có vốn đầu tư nước ngoài (FDI) tăng nhanh.'
        ]
      },
      {
        heading: '2. Ngành trọng điểm & Các vùng kinh tế',
        bullets: [
          'Nông nghiệp: Lúa gạo tập trung ở ĐB sông Cửu Long (>50% sản lượng cả nước); cây công nghiệp lâu năm tập trung ở Tây Nguyên (cà phê, hồ tiêu) và Đông Nam Bộ (cao su, điều).',
          'Công nghiệp: Chế biến – chế tạo (điện tử, dệt may, chế biến thực phẩm) và năng lượng (thủy điện, nhiệt điện, điện mặt trời – gió) phát triển mạnh.',
          'Các vùng nổi bật (6 vùng KT–XH mới): Đông Nam Bộ (3 tỉnh/TP, dẫn đầu GRDP 3.637,5 nghìn tỉ đồng), ĐB sông Hồng (6 tỉnh/TP, GRDP 3.474,1 nghìn tỉ đồng), Duyên hải Nam Trung Bộ & Tây Nguyên (6 tỉnh/TP hợp nhất), ĐB sông Cửu Long (5 tỉnh/TP, vựa lúa – thủy sản số 1).'
        ]
      }
    ],
    keywords: ['Công nghiệp hóa', 'Khu vực FDI', 'ĐB sông Cửu Long — Vựa lúa', 'Tây Nguyên — Cà phê', 'Đông Nam Bộ — Dẫn đầu GDP'],
    memoryTip: 'Bí kíp gán "Vua" cho từng vùng: "ĐB sông Cửu Long = Lúa + Thủy sản · Tây Nguyên = Cà phê + Bôxit · Đông Nam Bộ = Cao su + Dầu khí + GDP số 1 · Trung du miền núi Bắc Bộ = Thủy điện + Khoáng sản".',
    mindmap: {
      root: 'Kinh tế & Vùng VN',
      branches: [
        { title: 'Cơ cấu ngành', leaves: ['Giảm Nông – Lâm – Ngư', 'Tăng CN – XD & Dịch vụ'] },
        { title: 'Nông & Công nghiệp', leaves: ['Lúa (ĐBSCL)', 'Cà phê (Tây Nguyên)', 'Điện tử & Năng lượng tái tạo'] },
        { title: 'Vùng kinh tế', leaves: ['ĐB sông Hồng', 'Đông Nam Bộ', 'ĐB sông Cửu Long', 'Trung du MNBB · Bắc Trung Bộ · Duyên hải NTB · Tây Nguyên'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:40', title: 'Nhận diện biểu đồ chuyển dịch', script: 'Thấy "chuyển dịch cơ cấu" từ 4 năm trở lên → ưu tiên chọn Biểu đồ Miền.' },
      { time: '01:40 – 03:20', title: 'Thế mạnh từng vùng kinh tế', script: 'Liên kết tự nhiên với kinh tế: đất badan → cây CN lâu năm; đất phù sa ngọt → lúa nước.' },
      { time: '03:20 – 05:00', title: 'Bẫy trắc nghiệm thường gặp', script: 'Đông Nam Bộ dẫn đầu về giá trị sản xuất công nghiệp và kim ngạch xuất nhập khẩu cả nước.' }
    ]
  },

  // ==================== ĐỊA LÍ 11 ====================
  {
    id: 'd11-toancauhoa',
    grade: '11',
    topic: 'Kinh tế – Xã hội thế giới & Liên kết khu vực',
    title: 'Toàn cầu hóa, Khu vực hóa & Các tổ chức kinh tế',
    duration: '4 phút',
    summary: 'Phân biệt nhóm nước phát triển – đang phát triển và vai trò của EU, ASEAN, APEC, WTO trong kinh tế thế giới.',
    sections: [
      {
        heading: '1. Nhóm nước phát triển và đang phát triển',
        bullets: [
          'Nước phát triển: GNI/người cao, HDI rất cao, cơ cấu ngành chủ yếu là dịch vụ (>70%), dân số già hóa.',
          'Nước đang phát triển: GNI/người trung bình/thấp, tốc độ tăng trưởng GDP cao, đang đẩy mạnh công nghiệp hóa và đô thị hóa.'
        ]
      },
      {
        heading: '2. Toàn cầu hóa & Liên kết kinh tế khu vực',
        bullets: [
          'Biểu hiện toàn cầu hóa: Thương mại thế giới tăng nhanh, đầu tư nước ngoài (FDI) mở rộng, mạng lưới tài chính toàn cầu và vai trò lớn của các công ty đa quốc gia (TNCs).',
          'Liên minh châu Âu (EU): Liên kết khu vực sâu rộng nhất thế giới (thị trường chung, đồng tiền chung Euro, tự do lưu thông 4 mặt).',
          'ASEAN: Hướng tới Cộng đồng ASEAN (chính trị – an ninh, kinh tế AEC, văn hóa – xã hội); Việt Nam gia nhập năm 1995.'
        ]
      }
    ],
    keywords: ['GNI/người', 'Chỉ số HDI', 'Toàn cầu hóa', 'TNCs', 'EU — Đồng Euro', 'ASEAN (1995)'],
    memoryTip: 'Nhớ 4 biểu hiện Toàn cầu hóa bằng 4 chữ: "Thương (mại) – Đầu (tư) – Tài (chính) – Đa (công ty đa quốc gia)". Nhớ EU có 4 tự do lưu thông: Hàng hóa, Dịch vụ, Tiền vốn, Con người.',
    mindmap: {
      root: 'Kinh tế Thế giới',
      branches: [
        { title: 'Phân loại nước', leaves: ['Phát triển (HDI rất cao)', 'Đang phát triển (tăng trưởng nhanh)'] },
        { title: 'Toàn cầu hóa', leaves: ['Thương mại quốc tế', 'Đầu tư FDI', 'Công ty đa quốc gia'] },
        { title: 'Tổ chức khu vực', leaves: ['EU (liên kết sâu nhất)', 'ASEAN (Đông Nam Á)', 'APEC · WTO'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:30', title: 'HDI gồm 3 tiêu chí nào?', script: 'HDI tổng hợp từ: Tuổi thọ trung bình, Trình độ giáo dục (số năm đi học) và GNI/người (PPP).' },
      { time: '01:30 – 02:50', title: 'Tác động 2 mặt của Toàn cầu hóa', script: 'Tích cực: thúc đẩy tăng trưởng, chuyển giao công nghệ. Thách thức: gia tăng khoảng cách giàu nghèo.' },
      { time: '02:50 – 04:00', title: 'So sánh EU và ASEAN', script: 'EU có đồng tiền chung Euro và Nghị viện chung; ASEAN hợp tác trên nguyên tắc đồng thuận và không can thiệp.' }
    ]
  },
  {
    id: 'd11-khuvuc',
    grade: '11',
    topic: 'Các khu vực & Quốc gia tiêu biểu',
    title: 'Đông Nam Á, Nhật Bản, Trung Quốc & Hoa Kỳ',
    duration: '5 phút',
    summary: 'Nắm nhanh đặc điểm tự nhiên, dân cư và cơ cấu kinh tế nổi bật của các khu vực, cường quốc kinh tế lớn.',
    sections: [
      {
        heading: '1. Khu vực Đông Nam Á & Nhật Bản',
        bullets: [
          'Đông Nam Á gồm ĐNA lục địa (nhiệt đới gió mùa, đồng bằng phù sa trồng lúa) và ĐNA hải đảo (xích đạo ẩm, nằm trên vành đai lửa Thái Bình Dương).',
          'Nhật Bản: Quần đảo nghèo khoáng sản, nhiều động đất – núi lửa nhưng có nền kinh tế công nghệ cao hàng đầu nhờ nguồn nhân lực kỷ luật và đầu tư R&D.'
        ]
      },
      {
        heading: '2. Hoa Kỳ & Trung Quốc',
        bullets: [
          'Hoa Kỳ: Tài nguyên đa dạng, nền kinh tế số 1 thế giới; công nghiệp chuyển dịch từ Đông Bắc xuống phía Nam và ven Thái Bình Dương ("Vành đai Mặt Trời").',
          'Trung Quốc: Dân số >1,4 tỉ người, miền Đông đông dân – đồng bằng châu thổ màu mỡ, miền Tây núi cao – hoang mạc; công xưởng chế tạo hàng đầu thế giới.'
        ]
      }
    ],
    keywords: ['ĐNA Lục địa & Hải đảo', 'Nhật Bản — Công nghệ cao', 'Hoa Kỳ — Vành đai Mặt Trời', 'Trung Quốc — Đông/Tây'],
    memoryTip: 'So nhanh 3 cường quốc: "Hoa Kỳ: Dịch vụ chiếm ~80% · Nhật Bản: Nghèo tài nguyên, giàu công nghệ · Trung Quốc: Miền Đông kinh tế sôi động, miền Tây giàu khoáng sản".',
    mindmap: {
      root: 'Khu vực & Quốc gia',
      branches: [
        { title: 'Đông Nam Á', leaves: ['Lục địa & Hải đảo', 'Lúa gạo & Cây CN nhiệt đới'] },
        { title: 'Nhật Bản', leaves: ['4 đảo lớn', 'Dân số già', 'Ô tô, điện tử, robot'] },
        { title: 'Hoa Kỳ & Trung Quốc', leaves: ['Hoa Kỳ: Kinh tế số 1', 'Trung Quốc: Phân hóa Đông – Tây'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:40', title: 'Đông Nam Á lục địa vs Hải đảo', script: 'Lục địa nổi bật địa hình chia cắt, sông Mê Kông; Hải đảo nổi bật khoáng sản biển và cây công nghiệp.' },
      { time: '01:40 – 03:20', title: 'Vì sao Nhật Bản giàu dù ít tài nguyên?', script: 'Chú trọng giáo dục, tiết kiệm nguyên liệu, sản xuất hàng giá trị gia tăng cao và tận dụng giao thông biển.' },
      { time: '03:20 – 05:00', title: 'Xu hướng dịch chuyển công nghiệp Hoa Kỳ', script: 'Từ công nghiệp truyền thống (luyện kim, ô tô ở Đông Bắc) sang công nghệ cao (hàng không vũ trụ, bán dẫn ở phía Nam & Tây).' }
    ]
  },

  // ==================== ĐỊA LÍ 10 ====================
  {
    id: 'd10-traidat',
    grade: '10',
    topic: 'Trái Đất & Hệ quả chuyển động',
    title: 'Hệ quả chuyển động tự quay & quanh Mặt Trời của Trái Đất',
    duration: '4 phút',
    summary: 'Hiểu bản chất lực Cô-ri-ô-lit, cách tính giờ múi, hiện tượng mùa và ngày đêm dài ngắn theo vĩ độ.',
    sections: [
      {
        heading: '1. Hệ quả tự quay quanh trục (24 giờ)',
        bullets: [
          'Sự luân phiên ngày và đêm diễn ra khắp mọi nơi trên Trái Đất.',
          'Giờ trên Trái Đất: Chia làm 24 múi giờ (mỗi múi rộng 15° kinh tuyến); đi về phía Đông cộng giờ, phía Tây trừ giờ.',
          'Sự lệch hướng chuyển động của các vật thể (lực Cô-ri-ô-lit): Bán cầu Bắc lệch về bên PHẢI, Bán cầu Nam lệch về bên TRÁI theo hướng chuyển động.'
        ]
      },
      {
        heading: '2. Hệ quả chuyển động quanh Mặt Trời (365 ngày 6 giờ)',
        bullets: [
          'Chuyển động biểu kiến hằng năm của Mặt Trời giữa chí tuyến Bắc (23°27\'B) và chí tuyến Nam (23°27\'N).',
          'Các mùa trong năm (Xuân – Hạ – Thu – Đông) trái ngược nhau giữa 2 bán cầu.',
          'Ngày đêm dài ngắn theo mùa và theo vĩ độ: Xích đạo quanh năm ngày = đêm (12h); càng về cực chênh lệch ngày đêm càng lớn.'
        ]
      }
    ],
    keywords: ['24 múi giờ (15°)', 'Lực Cô-ri-ô-lit', 'Chí tuyến 23°27\'', 'Xuân phân 21/3', 'Hạ chí 22/6'],
    memoryTip: 'Mẹo nhớ lực Cô-ri-ô-lit: "Bắc Phải – Nam Trái". Mẹo tính giờ: "Đông Cộng – Tây Trừ" (Việt Nam ở múi +7, Luân Đôn múi 0 → VN luôn sớm hơn Luân Đôn 7 tiếng).',
    mindmap: {
      root: 'Chuyển động Trái Đất',
      branches: [
        { title: 'Tự quay quanh trục', leaves: ['Luân phiên ngày đêm', '24 múi giờ', 'Lực Cô-ri-ô-lit'] },
        { title: 'Quanh Mặt Trời', leaves: ['4 mùa trái ngược 2 BC', 'Mặt Trời lên thiên đỉnh', 'Ngày đêm dài ngắn'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:20', title: 'Tính nhanh giờ giữa các thành phố', script: 'Lấy hiệu số múi giờ: Hà Nội (+7) lúc 14h → Tokyo (+9) là 16h, London (0) là 7h cùng ngày.' },
      { time: '01:20 – 02:40', title: '4 ngày mốc đặc biệt trong năm', script: '21/3 (Xuân phân) và 23/9 (Thu phân) ngày = đêm toàn cầu; 22/6 (Hạ chí) BC Bắc ngày dài nhất.' },
      { time: '02:40 – 04:00', title: 'Nhận diện lực Cô-ri-ô-lit', script: 'Tác động rõ rệt tới hướng gió Tín phong, hướng dòng biển và xói lở bờ sông.' }
    ]
  },
  {
    id: 'd10-khiquyen-thuyquyen',
    grade: '10',
    topic: 'Khí quyển, Thủy quyển & Thổ nhưỡng',
    title: 'Khí quyển, Thủy quyển, Thổ nhưỡng & Quy luật địa lí',
    duration: '5 phút',
    summary: 'Nhiệt độ không khí theo độ cao, các đới khí áp – gió chính, vòng tuần hoàn nước, nhân tố hình thành đất và quy luật thống nhất.',
    sections: [
      {
        heading: '1. Khí quyển & Các loại gió chính',
        bullets: [
          'Nhiệt độ không khí thay đổi theo vĩ độ, lục địa – đại dương và địa hình: Lên cao 100m ở sườn đón gió ẩm giảm 0,6°C; xuống sườn khuất gió (hiệu ứng Phơn) tăng 1,0°C/100m.',
          'Các đai khí áp xen kẽ: Áp thấp Xích đạo → Áp cao Cận chí tuyến → Áp thấp Ôn đới → Áp cao Cực.',
          'Gió chính: Gió Mậu dịch (Tín phong), Gió Tây ôn đới, Gió Đông cực và Gió mùa.'
        ]
      },
      {
        heading: '2. Thủy quyển, Thổ nhưỡng & Sinh quyển',
        bullets: [
          'Thủy quyển gồm nước biển – đại dương (97,5%) và nước ngọt (2,5% — phần lớn là băng tuyết). Chế độ nước sông phụ thuộc nguồn cấp nước và địa hình.',
          '5 nhân tố hình thành đất: Đá mẹ, Khí hậu, Sinh vật, Địa hình, Thời gian (cùng tác động của con người).',
          'Quy luật địa đới (theo vĩ độ) và Quy luật phi địa đới (đai cao & địa ô) chi phối toàn bộ lớp vỏ địa lí.'
        ]
      }
    ],
    keywords: ['Giảm 0,6°C / 100m', 'Tăng 1,0°C / 100m (Phơn)', 'Gió Mậu dịch', '5 nhân tố hình thành đất', 'Địa đới & Phi địa đới'],
    memoryTip: 'Công thức vàng tính nhiệt độ theo độ cao: "Lên ẩm trừ 0,6 · Xuống khô cộng 1,0 (mỗi 100m)". 5 nhân tố đất: "Đá – Khí – Sinh – Địa – Thời".',
    mindmap: {
      root: 'Vỏ Địa Lí (Địa 10)',
      branches: [
        { title: 'Khí quyển', leaves: ['Bức xạ & Nhiệt độ', 'Khí áp & 3 loại gió', 'Mưa & Độ ẩm'] },
        { title: 'Thủy quyển', leaves: ['Nước trên lục địa', 'Sóng, thủy triều, dòng biển'] },
        { title: 'Đất & Quy luật', leaves: ['5 nhân tố đất', 'Quy luật thống nhất', 'Địa đới & Đai cao'] }
      ]
    },
    videoSteps: [
      { time: '00:00 – 01:45', title: 'Giải bài tập nhiệt độ theo độ cao', script: 'Chân núi sườn đón gió 25°C, đỉnh cao 2.000m → Nhiệt độ đỉnh = 25 - (2000/100 × 0,6) = 13°C.' },
      { time: '01:45 – 03:20', title: 'Phân biệt thủy triều cường & kém', script: 'Triều cường khi Mặt Trăng – Trái Đất – Mặt Trời thẳng hàng (không trăng, trăng tròn); triều kém khi vuông góc.' },
      { time: '03:20 – 05:00', title: 'Quy luật địa đới vs Phi địa đới', script: 'Địa đới: thay đổi từ Xích đạo về 2 cực. Phi địa đới: thay đổi theo độ cao (đai cao) và khoảng cách tới biển (địa ô).' }
    ]
  }
];
