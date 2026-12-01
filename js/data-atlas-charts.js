// Kho Hình ảnh: Atlat số hóa (bản đồ vector sắc nét có zoom/pan/hotspot) & Dữ liệu 4 loại Biểu đồ tương tác

// Đường viền bản đồ chữ S Việt Nam chuẩn tỉ lệ thẩm mỹ trên viewBox 0 0 560 660
window.VN_MAP_SHAPES = {
  mainland: 'M186,44 L224,38 L266,48 L296,74 L314,104 L288,128 L272,148 L256,164 L244,192 L248,224 L270,256 L296,282 L322,306 L342,334 L358,368 L362,404 L350,444 L328,476 L300,504 L268,524 L244,548 L224,578 L206,592 L192,576 L198,548 L218,520 L214,492 L242,474 L264,454 L284,424 L288,386 L274,344 L246,304 L218,266 L196,226 L174,186 L154,148 L138,118 L148,82 L166,58 Z',
  // Phân vùng gần đúng phục vụ bản đồ chuyên đề
  regions: {
    tdmnbb: 'M148,82 L166,58 L186,44 L224,38 L266,48 L296,74 L314,104 L288,128 L252,130 L218,120 L182,134 L154,148 L138,118 Z',
    dbsh: 'M218,120 L252,130 L288,128 L272,148 L256,164 L222,162 L206,142 Z',
    btb: 'M182,134 L206,142 L222,162 L256,164 L244,192 L248,224 L270,256 L296,282 L262,292 L236,266 L210,224 L174,186 L154,148 Z',
    dhntb: 'M296,282 L322,306 L342,334 L358,368 L362,404 L350,444 L328,476 L310,466 L318,424 L316,374 L302,334 L282,300 Z',
    taynguyen: 'M262,292 L282,300 L302,334 L316,374 L318,424 L284,424 L274,344 L246,304 Z',
    dnb: 'M284,424 L318,424 L310,466 L328,476 L300,504 L266,496 L254,468 Z',
    dbscl: 'M214,492 L254,468 L266,496 L300,504 L268,524 L244,548 L224,578 L206,592 L192,576 L198,548 L218,520 Z'
  },
  hoangsa: { cx: 432, cy: 294, label: 'Quần đảo Hoàng Sa (Đà Nẵng)' },
  truongsa: { cx: 452, cy: 492, label: 'Quần đảo Trường Sa (Khánh Hòa)' }
};

window.ATLAS_PAGES = [
  {
    id: 'atlat-hanhchinh',
    pageNo: 'Trang 4–5',
    title: 'Hành chính Việt Nam',
    category: 'Tự nhiên',
    subtitle: '63 tỉnh/thành phố, 4 điểm cực lãnh thổ, Biển Đông & 2 quần đảo',
    palette: {
      tdmnbb: '#fde68a',
      dbsh: '#fca5a5',
      btb: '#bfdbfe',
      dhntb: '#c4b5fd',
      taynguyen: '#fdba74',
      dnb: '#f9a8d4',
      dbscl: '#86efac'
    },
    legend: [
      { color: '#fca5a5', label: 'ĐB sông Hồng (Thủ đô Hà Nội)' },
      { color: '#fde68a', label: 'Trung du & Miền núi Bắc Bộ' },
      { color: '#bfdbfe', label: 'Bắc Trung Bộ' },
      { color: '#86efac', label: 'ĐB sông Cửu Long' }
    ],
    hotspots: [
      {
        id: 'hs-hc-1', x: 215, y: 48, label: 'Cực Bắc (Hà Giang)', color: '#dc2626',
        info: 'Xã Lũng Cú, huyện Đồng Văn, tỉnh Hà Giang (23°23\'B) — điểm cực Bắc trên đất liền của Việt Nam.',
        quiz: {
          q: 'Điểm cực Bắc trên đất liền của Việt Nam thuộc tỉnh nào?',
          options: ['Hà Giang', 'Lào Cai', 'Cao Bằng', 'Lai Châu'],
          answer: 0
        }
      },
      {
        id: 'hs-hc-2', x: 248, y: 138, label: 'Thủ đô Hà Nội', color: '#b91c1c',
        info: 'Thủ đô Hà Nội — trung tâm chính trị, văn hóa, giáo dục lớn nhất cả nước, nằm ở trung tâm Đồng bằng sông Hồng.',
        quiz: {
          q: 'Hà Nội thuộc vùng kinh tế nào sau đây?',
          options: ['Trung du MN Bắc Bộ', 'Đồng bằng sông Hồng', 'Bắc Trung Bộ', 'Đông Nam Bộ'],
          answer: 1
        }
      },
      {
        id: 'hs-hc-3', x: 318, y: 298, label: 'TP. Đà Nẵng', color: '#0f766e',
        info: 'Đà Nẵng — thành phố trực thuộc Trung ương, trung tâm kinh tế miền Trung, huyện đảo Hoàng Sa thuộc TP. Đà Nẵng.',
        quiz: {
          q: 'Quần đảo Hoàng Sa trực thuộc tỉnh/thành phố nào của nước ta?',
          options: ['Quảng Ngãi', 'Khánh Hòa', 'TP. Đà Nẵng', 'Thừa Thiên Huế'],
          answer: 2
        }
      },
      {
        id: 'hs-hc-4', x: 288, y: 472, label: 'TP. Hồ Chí Minh', color: '#b91c1c',
        info: 'TP. Hồ Chí Minh — đầu tàu kinh tế, tài chính, thương mại lớn nhất Việt Nam, hạt nhân của vùng Đông Nam Bộ.',
        quiz: {
          q: 'TP. Hồ Chí Minh là trung tâm hạt nhân của vùng nào?',
          options: ['ĐB sông Cửu Long', 'Tây Nguyên', 'Đông Nam Bộ', 'Duyên hải Nam Trung Bộ'],
          answer: 2
        }
      },
      {
        id: 'hs-hc-5', x: 205, y: 584, label: 'Cực Nam (Cà Mau)', color: '#dc2626',
        info: 'Xã Đất Mũi, huyện Ngọc Hiển, tỉnh Cà Mau (8°34\'B) — điểm cực Nam trên đất liền của Tổ quốc.',
        quiz: {
          q: 'Điểm cực Nam trên đất liền Việt Nam nằm ở tỉnh nào?',
          options: ['Kiên Giang', 'Bạc Liêu', 'Cà Mau', 'Sóc Trăng'],
          answer: 2
        }
      }
    ]
  },
  {
    id: 'atlat-diahinh',
    pageNo: 'Trang 6–7',
    title: 'Hình thể & Địa hình Việt Nam',
    category: 'Tự nhiên',
    subtitle: '3/4 diện tích là đồi núi chủ yếu thấp, hướng Tây Bắc – Đông Nam & vòng cung',
    palette: {
      tdmnbb: '#b45309',
      dbsh: '#4ade80',
      btb: '#d97706',
      dhntb: '#eab308',
      taynguyen: '#9a3412',
      dnb: '#a3e635',
      dbscl: '#22c55e'
    },
    legend: [
      { color: '#9a3412', label: 'Núi cao & Cao nguyên badan (>1.000 m)' },
      { color: '#d97706', label: 'Đồi núi trung bình & thấp' },
      { color: '#22c55e', label: 'Đồng bằng châu thổ & ven biển' }
    ],
    hotspots: [
      {
        id: 'hs-dh-1', x: 176, y: 86, label: 'Dãy Hoàng Liên Sơn', color: '#7c2d12',
        info: 'Cao và đồ sộ nhất nước ta, hướng Tây Bắc – Đông Nam, có đỉnh Phan-xi-păng cao 3.143 m ("Nóc nhà Đông Dương").',
        quiz: {
          q: 'Đỉnh núi cao nhất Việt Nam nằm trên dãy núi nào?',
          options: ['Hoàng Liên Sơn', 'Trường Sơn Bắc', 'Bạch Mã', 'Đông Triều'],
          answer: 0
        }
      },
      {
        id: 'hs-dh-2', x: 256, y: 244, label: 'Dãy Trường Sơn Bắc', color: '#9a3412',
        info: 'Chạy theo hướng Tây Bắc – Đông Nam từ nam sông Cả tới dãy Bạch Mã, tạo bức chắn địa hình gây hiệu ứng gió Phơn.',
        quiz: {
          q: 'Hướng chính của dãy Trường Sơn Bắc là:',
          options: ['Đông – Tây', 'Vòng cung', 'Tây Bắc – Đông Nam', 'Bắc – Nam'],
          answer: 2
        }
      },
      {
        id: 'hs-dh-3', x: 294, y: 368, label: 'Cao nguyên Tây Nguyên', color: '#b45309',
        info: 'Các cao nguyên badan xếp tầng rộng lớn (Kon Tum, Pleiku, Đắk Lắk, Mơ Nông, Lâm Viên) thích hợp cây công nghiệp lâu năm.',
        quiz: {
          q: 'Loại đất chủ đạo trên các cao nguyên xếp tầng Tây Nguyên là:',
          options: ['Đất phù sa ngọt', 'Đất đỏ badan', 'Đất mặn', 'Đất cát biển'],
          answer: 1
        }
      },
      {
        id: 'hs-dh-4', x: 232, y: 532, label: 'ĐB sông Cửu Long', color: '#15803d',
        info: 'Đồng bằng châu thổ rộng lớn nhất cả nước (~40 nghìn km²), địa hình thấp, bằng phẳng, mạng lưới sông rạch chằng chịt.',
        quiz: {
          q: 'Đồng bằng châu thổ có diện tích lớn nhất nước ta là:',
          options: ['ĐB sông Hồng', 'ĐB sông Cửu Long', 'ĐB Thanh Hóa', 'ĐB Tuy Hòa'],
          answer: 1
        }
      }
    ]
  },
  {
    id: 'atlat-khihau',
    pageNo: 'Trang 9',
    title: 'Khí hậu Việt Nam',
    category: 'Tự nhiên',
    subtitle: '2 miền khí hậu Bắc – Nam, hướng gió mùa Đông Bắc & Tây Nam, vùng bão',
    palette: {
      tdmnbb: '#60a5fa',
      dbsh: '#3b82f6',
      btb: '#38bdf8',
      dhntb: '#fb923c',
      taynguyen: '#f59e0b',
      dnb: '#f97316',
      dbscl: '#ea580c'
    },
    legend: [
      { color: '#3b82f6', label: 'Miền khí hậu phía Bắc (mùa đông lạnh)' },
      { color: '#f97316', label: 'Miền khí hậu phía Nam (cận xích đạo)' },
      { color: '#0284c7', label: 'Mũi tên gió mùa Đông Bắc / Tây Nam' }
    ],
    extraSvg: `
      <g stroke="#0369a1" stroke-width="3" fill="none" stroke-linecap="round">
        <path d="M320,66 L266,118" />
        <path d="M266,118 L278,116 M266,118 L269,106" />
        <text x="326" y="72" font-size="11" fill="#0c4a6e" font-weight="700" stroke="none">Gió mùa ĐB</text>
      </g>
      <g stroke="#b91c1c" stroke-width="3" fill="none" stroke-linecap="round">
        <path d="M160,552 L222,494" />
        <path d="M222,494 L210,496 M222,494 L219,506" />
        <text x="92" y="566" font-size="11" fill="#991b1b" font-weight="700" stroke="none">Gió mùa TN</text>
      </g>
      <line x1="252" y1="286" x2="345" y2="286" stroke="#dc2626" stroke-width="2.5" stroke-dasharray="6,4" />
      <text x="350" y="290" font-size="11" fill="#dc2626" font-weight="700">Dãy Bạch Mã (16°B)</text>
    `,
    hotspots: [
      {
        id: 'hs-kh-1', x: 256, y: 120, label: 'Vùng khí hậu Bắc Bộ', color: '#1d4ed8',
        info: 'Chịu ảnh hưởng mạnh nhất của gió mùa Đông Bắc, có mùa đông lạnh 2–3 tháng, cuối mùa đông có mưa phùn ẩm ướt.',
        quiz: {
          q: 'Kiểu thời tiết đặc trưng vào nửa sau mùa đông ở vùng ven biển và ĐB Bắc Bộ là:',
          options: ['Lạnh khô', 'Lạnh ẩm, có mưa phùn', 'Khô nóng do gió Phơn', 'Nắng nóng quanh năm'],
          answer: 1
        }
      },
      {
        id: 'hs-kh-2', x: 288, y: 278, label: 'Huế – Đà Nẵng (Mưa Thu Đông)', color: '#0284c7',
        info: 'Đỉnh mưa lệch hẳn về thu đông (tháng 9–12) do gió Đông Bắc gặp bức chắn dãy Trường Sơn kết hợp bão và dải hội tụ.',
        quiz: {
          q: 'Duyên hải miền Trung có mùa mưa cực đại vào thời gian nào?',
          options: ['Mùa xuân', 'Đầu mùa hạ', 'Thu – Đông', 'Cuối mùa đông'],
          answer: 2
        }
      },
      {
        id: 'hs-kh-3', x: 274, y: 492, label: 'Nam Bộ (Cận xích đạo)', color: '#c2410c',
        info: 'Nóng quanh năm, nhiệt độ trung bình >25°C, biên độ nhiệt năm nhỏ, phân chia rõ 2 mùa: mùa mưa (T5–T10) và mùa khô (T11–T4).',
        quiz: {
          q: 'Đặc điểm nổi bật của khí hậu miền Nam nước ta là:',
          options: ['Có mùa đông lạnh kéo dài', 'Nóng quanh năm, 2 mùa mưa – khô rõ rệt', 'Biên độ nhiệt năm rất lớn', 'Mưa nhiều nhất vào tháng 1–2'],
          answer: 1
        }
      }
    ]
  },
  {
    id: 'atlat-vungkt',
    pageNo: 'Trang 17',
    title: 'Các vùng kinh tế Việt Nam',
    category: 'Vùng kinh tế',
    subtitle: '6 vùng kinh tế – xã hội và các trung tâm kinh tế động lực',
    palette: {
      tdmnbb: '#a7f3d0',
      dbsh: '#fde047',
      btb: '#93c5fd',
      dhntb: '#d8b4fe',
      taynguyen: '#fdba74',
      dnb: '#fb7185',
      dbscl: '#4ade80'
    },
    legend: [
      { color: '#fb7185', label: 'Đông Nam Bộ (Đầu tàu GDP cả nước)' },
      { color: '#fde047', label: 'ĐB sông Hồng (CN công nghệ cao & Dịch vụ)' },
      { color: '#4ade80', label: 'ĐB sông Cửu Long (Vựa lúa & Thủy sản)' }
    ],
    hotspots: [
      {
        id: 'hs-vk-1', x: 258, y: 144, label: 'Tam giác HN – HP – QN', color: '#ca8a04',
        info: 'Vùng kinh tế trọng điểm Bắc Bộ với 3 cực tăng trưởng Hà Nội – Hải Phòng – Quảng Ninh, phát triển công nghiệp điện tử, cảng biển và du lịch.',
        quiz: {
          q: 'Cảng biển lớn nhất vùng Đồng bằng sông Hồng nằm ở thành phố nào?',
          options: ['Nam Định', 'Hải Phòng', 'Thái Bình', 'Ninh Bình'],
          answer: 1
        }
      },
      {
        id: 'hs-vk-2', x: 294, y: 468, label: 'Vùng Đông Nam Bộ', color: '#e11d48',
        info: 'Tứ giác phát triển TP.HCM – Bình Dương – Đồng Nai – Bà Rịa–Vũng Tàu đóng góp tỉ trọng lớn nhất vào GDP và xuất khẩu cả nước.',
        quiz: {
          q: 'Vùng kinh tế đóng góp tỉ trọng GDP lớn nhất cả nước là:',
          options: ['Đồng bằng sông Hồng', 'Đông Nam Bộ', 'Đồng bằng sông Cửu Long', 'Tây Nguyên'],
          answer: 1
        }
      },
      {
        id: 'hs-vk-3', x: 238, y: 528, label: 'TP. Cần Thơ (ĐBSCL)', color: '#15803d',
        info: 'Cần Thơ là đô thị trung tâm của vùng Đồng bằng sông Cửu Long — vùng sản xuất lúa gạo, trái cây và thủy sản số 1 Việt Nam.',
        quiz: {
          q: 'Trung tâm kinh tế lớn nhất vùng Đồng bằng sông Cửu Long là:',
          options: ['Cà Mau', 'Cần Thơ', 'Bến Tre', 'Sóc Trăng'],
          answer: 1
        }
      }
    ]
  },
  {
    id: 'atlat-congnghiep',
    pageNo: 'Trang 21–22',
    title: 'Công nghiệp & Năng lượng',
    category: 'Công nghiệp',
    subtitle: 'Các trung tâm công nghiệp lớn, thủy điện Tây Bắc, dầu khí thềm lục địa Nam',
    palette: {
      tdmnbb: '#cbd5e1',
      dbsh: '#94a3b8',
      btb: '#e2e8f0',
      dhntb: '#cbd5e1',
      taynguyen: '#e2e8f0',
      dnb: '#64748b',
      dbscl: '#e2e8f0'
    },
    legend: [
      { color: '#0284c7', label: 'Thủy điện công suất lớn (Sơn La, Hòa Bình)' },
      { color: '#dc2626', label: 'Trung tâm công nghiệp quy mô rất lớn' },
      { color: '#d97706', label: 'Khai thác dầu khí & Năng lượng tái tạo' }
    ],
    hotspots: [
      {
        id: 'hs-cn-1', x: 184, y: 118, label: 'Thủy điện Sơn La – Hòa Bình', color: '#0284c7',
        info: 'Hệ thống sông Đà sở hữu trữ năng thủy điện lớn nhất cả nước với nhà máy Sơn La (2.400 MW) và Hòa Bình (1.920 MW).',
        quiz: {
          q: 'Nhà máy thủy điện Sơn La và Hòa Bình được xây dựng trên dòng sông nào?',
          options: ['Sông Hồng', 'Sông Đà', 'Sông Lô', 'Sông Đồng Nai'],
          answer: 1
        }
      },
      {
        id: 'hs-cn-2', x: 288, y: 120, label: 'Bể than Quảng Ninh', color: '#1e293b',
        info: 'Quảng Ninh tập trung trên 90% trữ lượng than antraxit cả nước, cung cấp nhiên liệu cho nhiều nhà máy nhiệt điện lớn.',
        quiz: {
          q: 'Tỉnh tập trung trữ lượng than antraxit lớn nhất nước ta là:',
          options: ['Thái Nguyên', 'Quảng Ninh', 'Thanh Hóa', 'Hà Tĩnh'],
          answer: 1
        }
      },
      {
        id: 'hs-cn-3', x: 318, y: 498, label: 'Dầu khí Bà Rịa – Vũng Tàu', color: '#d97706',
        info: 'Thềm lục địa phía Nam (bể Cửu Long, Nam Côn Sơn) có các mỏ dầu khí lớn nhất nước ta (Bạch Hổ, Rạng Đông, Lan Tây...).',
        quiz: {
          q: 'Khu vực khai thác dầu khí lớn nhất nước ta nằm ở thềm lục địa vùng nào?',
          options: ['Bắc Bộ', 'Bắc Trung Bộ', 'Đông Nam Bộ', 'Tây Bắc'],
          answer: 2
        }
      }
    ]
  },
  {
    id: 'atlat-nongnghiep',
    pageNo: 'Trang 18–19',
    title: 'Nông – Lâm – Thủy sản',
    category: 'Nông nghiệp',
    subtitle: 'Phân bố vùng chuyên canh lúa gạo, cà phê, cao su, chè và thủy sản',
    palette: {
      tdmnbb: '#bbf7d0',
      dbsh: '#86efac',
      btb: '#dcfce7',
      dhntb: '#fef08a',
      taynguyen: '#fed7aa',
      dnb: '#fde68a',
      dbscl: '#22c55e'
    },
    legend: [
      { color: '#22c55e', label: 'Vùng trọng điểm lúa & thủy sản (ĐBSCL)' },
      { color: '#fed7aa', label: 'Vùng chuyên canh cà phê, hồ tiêu (Tây Nguyên)' },
      { color: '#bbf7d0', label: 'Vùng chè lớn nhất (Trung du MN Bắc Bộ)' }
    ],
    hotspots: [
      {
        id: 'hs-nn-1', x: 226, y: 88, label: 'Vùng chè Thái Nguyên – Phú Thọ', color: '#15803d',
        info: 'Trung du và miền núi Bắc Bộ có khí hậu có mùa đông lạnh và đất feralit trên đồi núi thấp, là vùng trồng chè lớn nhất cả nước.',
        quiz: {
          q: 'Vùng có diện tích và sản lượng chè lớn nhất nước ta là:',
          options: ['Trung du và miền núi Bắc Bộ', 'Đông Nam Bộ', 'ĐB sông Hồng', 'ĐB sông Cửu Long'],
          answer: 0
        }
      },
      {
        id: 'hs-nn-2', x: 292, y: 374, label: 'Thủ phủ Cà phê Tây Nguyên', color: '#9a3412',
        info: 'Tây Nguyên (nhất là Đắk Lắk, Lâm Đồng, Gia Lai) chiếm trên 80% diện tích cà phê cả nước.',
        quiz: {
          q: 'Cây công nghiệp lâu năm chiếm vị trí số 1 ở Tây Nguyên là:',
          options: ['Chè', 'Cà phê', 'Dừa', 'Đay'],
          answer: 1
        }
      },
      {
        id: 'hs-nn-3', x: 292, y: 454, label: 'Cao su & Điều Đông Nam Bộ', color: '#b45309',
        info: 'Đông Nam Bộ (Bình Phước, Bình Dương, Đồng Nai, Tây Ninh) dẫn đầu cả nước về diện tích cao su và hạt điều.',
        quiz: {
          q: 'Vùng chuyên canh cây cao su lớn nhất Việt Nam là:',
          options: ['ĐB sông Hồng', 'Bắc Trung Bộ', 'Đông Nam Bộ', 'Duyên hải Nam Trung Bộ'],
          answer: 2
        }
      }
    ]
  }
];

// ==================== 4 DẠNG BIỂU ĐỒ TƯƠNG TÁC (CỘT · ĐƯỜNG · TRÒN · MIỀN) ====================
window.GEO_CHARTS = [
  {
    id: 'chart-bar',
    type: 'bar',
    typeLabel: 'Biểu đồ Cột',
    title: 'Sản lượng lúa phân theo một số vùng nước ta (năm 2023)',
    subtitle: 'Đơn vị: triệu tấn · Di chuột vào từng cột để xem số liệu chính xác',
    unit: 'triệu tấn',
    labels: ['ĐB sông Cửu Long', 'ĐB sông Hồng', 'Bắc Trung Bộ', 'DH Nam Trung Bộ', 'TD & MN Bắc Bộ', 'Tây Nguyên'],
    values: [24.2, 5.9, 3.8, 3.1, 3.4, 1.5],
    colors: ['#0f766e', '#0d9488', '#14b8a6', '#2dd4bf', '#5eead4', '#99f6e4'],
    analysis: 'Đồng bằng sông Cửu Long đứng đầu tuyệt đối với 24,2 triệu tấn (chiếm hơn 55% sản lượng lúa cả nước), gấp hơn 4 lần Đồng bằng sông Hồng (5,9 triệu tấn).'
  },
  {
    id: 'chart-line',
    type: 'line',
    typeLabel: 'Biểu đồ Đường',
    title: 'Tốc độ tăng trưởng GDP và Kim ngạch xuất khẩu Việt Nam (2018 = 100%)',
    subtitle: 'Đơn vị: % · Biểu đồ đường thích hợp thể hiện tốc độ tăng trưởng qua nhiều năm',
    unit: '%',
    labels: ['2018', '2019', '2020', '2021', '2022', '2023'],
    series: [
      { name: 'Kim ngạch xuất khẩu (%)', color: '#0f766e', data: [100, 108.4, 115.9, 137.8, 152.4, 145.6] },
      { name: 'GDP theo giá so sánh (%)', color: '#d97706', data: [100, 107.4, 110.5, 113.3, 122.5, 128.7] }
    ],
    analysis: 'Cả hai chỉ số đều tăng trưởng ấn tượng giai đoạn 2018–2023; trong đó kim ngạch xuất khẩu tăng nhanh hơn hẳn GDP (đạt 145,6% so với 128,7% năm 2023).'
  },
  {
    id: 'chart-pie',
    type: 'pie',
    typeLabel: 'Biểu đồ Tròn',
    title: 'Cơ cấu GDP Việt Nam theo khu vực kinh tế năm 2023',
    subtitle: 'Đơn vị: % · Biểu đồ tròn chuẩn thể hiện cơ cấu tại 1 mốc thời gian',
    unit: '%',
    slices: [
      { label: 'Dịch vụ', value: 42.5, color: '#0f766e' },
      { label: 'Công nghiệp – Xây dựng', value: 37.1, color: '#f59e0b' },
      { label: 'Nông – Lâm – Thủy sản', value: 11.9, color: '#16a34a' },
      { label: 'Thuế SP trừ trợ cấp', value: 8.5, color: '#64748b' }
    ],
    analysis: 'Khu vực Dịch vụ chiếm tỉ trọng cao nhất (42,5%), tiếp đến là Công nghiệp – Xây dựng (37,1%). Khu vực Nông – Lâm – Thủy sản chỉ còn 11,9%, phản ánh quá trình công nghiệp hóa rõ rệt.'
  },
  {
    id: 'chart-area',
    type: 'area',
    typeLabel: 'Biểu đồ Miền',
    title: 'Chuyển dịch cơ cấu lao động theo khu vực kinh tế (2010 – 2023)',
    subtitle: 'Đơn vị: % (tổng = 100%) · Biểu đồ miền tối ưu khi thể hiện chuyển dịch cơ cấu ≥4 năm',
    unit: '%',
    labels: ['2010', '2014', '2018', '2021', '2023'],
    series: [
      { name: 'Nông – Lâm – Thủy sản', color: '#22c55e', data: [49.5, 46.3, 37.7, 29.1, 26.9] },
      { name: 'Công nghiệp – Xây dựng', color: '#f59e0b', data: [21.0, 21.4, 26.7, 33.1, 33.9] },
      { name: 'Dịch vụ', color: '#0f766e', data: [29.5, 32.3, 35.6, 37.8, 39.2] }
    ],
    analysis: 'Từ 2010 đến 2023, tỉ trọng lao động Nông – Lâm – Thủy sản giảm mạnh 22,6% (từ 49,5% xuống 26,9%), trong khi Công nghiệp – Xây dựng (+12,9%) và Dịch vụ (+9,7%) tăng nhanh.'
  }
];
