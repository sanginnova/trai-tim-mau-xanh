/**
 * ============================================================================
 * HỆ THỐNG TRIỂN LÃM & BÌNH CHỌN ONLINE: "TRÁI TIM MÀU XANH" (2026 - 2027)
 * Chào mừng 82 năm Ngày thành lập QĐND Việt Nam (22/12/1944 - 22/12/2026)
 * Đơn vị: Liên chi đoàn Trung tâm GD&ĐT Văn hóa - Trường CĐN số 1 - BQP
 * ============================================================================
 */

const DRIVE_FOLDER_ID = '1ztP5BRzATbtEpbhIgdPNdNfeeHRHB-b6';

const SHEET_NAMES = {
  ARTWORKS: 'Tac_Pham',
  VOTES: 'Binh_Chon',
  SCORES: 'Diem_BGK',
  JUDGES: 'DS_BGK',
  CONFIG: 'Cau_Hinh'
};

// Dữ liệu gốc trích xuất từ file: TRIỂN LÃM TRANH _TRÁI TIM MÀU XANH_ 2026 -2027.xlsx
const INITIAL_ARTWORKS = [
  { stt: 1, lop: '10D1', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Hào Khí Việt Nam - Vững Bước quân kì' },
  { stt: 2, lop: '10D2', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Màu áo lính – Mái trường em yêu' },
  { stt: 3, lop: '10D3', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Trái tim màu xanh' },
  { stt: 4, lop: '10D4', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Tiếp bước truyền thống, vững bước tương lai' },
  { stt: 5, lop: '10D5', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: '22/12 - Vang mãi bản hùng ca người lính Việt Nam' },
  { stt: 6, lop: '10D6', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Tổ quốc trong trái tim người lính' },
  { stt: 7, lop: '10D7', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Tri ân thầy cô - Thắp sáng ước mơ' },
  { stt: 8, lop: '10D8', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Ngày này năm xưa (22/12/1944 – 22/12/2026)' },
  { stt: 9, lop: '10D9', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Áo lính và bụi phấn' },
  { stt: 10, lop: '10D10', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Tri ân quá khứ - kiến tạo tương lai' },
  { stt: 11, lop: '10D11', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Người thầy lớp nghề' },
  { stt: 12, lop: '10D12', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Vững tay súng - Sáng trang đời' },
  { stt: 13, lop: '10D13', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Giữ vững chủ quyền biển đảo Việt Nam' },
  { stt: 14, lop: '10D14', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Người lái đò thầm lặng (Báo tường chào mừng 22-12)' },
  { stt: 15, lop: '10D15', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Tự hào Quân đội nhân dân Việt Nam' },
  { stt: 16, lop: '10D16', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Sáng mãi phẩm chất bộ đội Cụ Hồ' },
  { stt: 17, lop: '10D17', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Từ lời Người đến bước chân người lính' },
  { stt: 18, lop: '11B1', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Tự hào Bộ đội Cụ Hồ – Vững bước dưới cờ Tổ quốc' },
  { stt: 19, lop: '11B2', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Tổ quốc trong tim – Tự hào biên cương, hải đảo' },
  { stt: 20, lop: '11B3', khoi: '11', hinhthuc: 'Báo tường A0', tentacpham: '' },
  { stt: 21, lop: '11B4', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Sắc màu áo lính - Sáng mãi niềm tin' },
  { stt: 22, lop: '11B5', khoi: '11', hinhthuc: 'Báo tường A0', tentacpham: '' },
  { stt: 23, lop: '11B6', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Sắc xanh người lính - Niềm tự hào dân tộc' },
  { stt: 24, lop: '11B7', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'DẤU CHÂN QUÂN HÀNH' },
  { stt: 25, lop: '11B8', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'NƠI ĐẦU SÓNG - GIỮ TRỌN VẸN TỔ QUỐC' },
  { stt: 26, lop: '11B9', khoi: '11', hinhthuc: 'Báo tường A0', tentacpham: 'Trái tim màu xanh của ngày 22/12' },
  { stt: 27, lop: '11B10', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Ngọn cờ Cụ Hồ, ngàn năm rực sáng' },
  { stt: 28, lop: '11B11', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'TỪ KHÓI LỬA ĐẾN HÒA BÌNH' },
  { stt: 29, lop: '11B12', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Trái tim màu xanh – Kết nối quá khứ, vững bước tương lai' },
  { stt: 30, lop: '12B1', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Người lính Việt Nam – Từ khói lửa chiến tranh đến bầu trời hòa bình' },
  { stt: 31, lop: '12B2', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Ánh xanh truyền lửa, vững bước tương lai' },
  { stt: 32, lop: '12B3', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'VỮNG BƯỚC DƯỚI LÁ CỜ QUÂN ĐỘI NHÂN DÂN VIỆT NAM' },
  { stt: 33, lop: '12B4', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Người gieo mầm xanh' },
  { stt: 34, lop: '12B5', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Mảnh ghép tự hào' },
  { stt: 35, lop: '12B6', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Viết tiếp màu xanh hòa bình' }
];


// Nội dung & Link bài thuyết minh của các lớp trích xuất từ Google Drive BTC
const OFFICIAL_PRESENTATIONS_2026 = {
  "10D1": {
    "text": "Tên tác phẩm: HÀO KHÍ VIỆT NAM – VỮNG BƯỚC DƯỚI QUÂN KỲHọc sinh tham gia:\nNgô Sỹ Long\nTrần Hùng Anh\nTống Quang Huy\nCùng với sự hỗ trợ của toàn bộ các thành viên khác trong lớp\nGVCN: Nguyễn Thị Thu Chang\nBÀI THUYẾT MINH\nCó những hình ảnh chỉ cần nhìn thấy đã khiến trái tim ta rung lên niềm tự hào. Có những âm thanh dù đã đi qua hàng nghìn năm lịch sử vẫn còn vang vọng mãi trong tâm thức mỗi người Việt Nam. Và có những con người đã dành cả tuổi thanh xuân, thậm chí hy sinh cả cuộc đời mình để đổi lấy độc lập, tự do và bình yên cho Tổ quốc.\nĐó chính là hình ảnh người chiến sĩ Quân đội nhân dân Việt Nam – những con người bình dị mà cao đẹp, những người luôn mang trong tim tình yêu Tổ quốc, trong trái tim là niềm tin, trong hành trang là lý tưởng và trên vai là trách nhiệm thiêng liêng với non sông đất nước.\nHướng tới kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, chúng em xin gửi tới quý thầy cô và các bạn bức tranh mang chủ đề:\n“HÀO KHÍ VIỆT NAM – VỮNG BƯỚC DƯỚI QUÂN KỲ”.\nĐây không chỉ là một bức tranh được tạo nên từ màu sắc và đường nét, mà còn là lời tri ân sâu sắc, là tình cảm yêu thương, lòng biết ơn và niềm tự hào của thế hệ trẻ đối với những người lính đã và đang ngày đêm bảo vệ Tổ quốc.\nTrước hết, hình ảnh chú bộ đội chính là điểm nhấn trung tâm của bức tranh. Khoác trên mình màu xanh áo lính, các anh mang vẻ đẹp của lòng dũng cảm, tinh thần kỷ luật, ý chí kiên cường và đức hy sinh cao cả. Màu áo ấy đã trở nên thân thuộc trong tâm trí mỗi người Việt Nam. Đó là màu áo của những người lính từng đi qua khói lửa chiến tranh, không tiếc máu xương để giành lại độc lập, tự do cho dân tộc. Đó cũng là màu áo của những người lính hôm nay đang ngày đêm canh giữ biên cương, hải đảo, giúp đỡ nhân dân khi thiên tai, bão lũ, góp phần giữ gìn cuộc sống bình yên cho quê hương.\nCác anh có thể là những người con xa gia đình, xa quê hương, gác lại những ước mơ riêng để thực hiện nhiệm vụ chung. Có những bước chân không ngại gian khó, có những đêm dài thức trắng nơi biên giới, hải đảo, có những hy sinh thầm lặng mà không phải ai cũng nhìn thấy. Nhưng dù ở bất cứ nơi đâu, người lính vẫn luôn giữ vững lời thề danh dự, một lòng trung thành với Đảng, với Tổ quốc và nhân dân.\nHình ảnh con rồng xuất hiện trong bức tranh là biểu tượng của cội nguồn dân tộc, gợi nhắc truyền thuyết Con Rồng cháu Tiên, nhắc nhớ mỗi chúng ta về dòng máu Lạc Hồng và truyền thống hàng nghìn năm dựng nước, giữ nước. Rồng còn tượng trưng cho sức mạnh, ý chí quật cường và khát vọng vươn lên của dân tộc Việt Nam. Trải qua bao thăng trầm lịch sử, đất nước ta vẫn hiên ngang đứng vững, con người Việt Nam vẫn kiên cường, đoàn kết và không khuất phục trước bất kỳ khó khăn, thử thách nào. Hình ảnh ấy như tiếp thêm sức mạnh cho người lính trên hành trình bảo vệ chủ quyền và toàn vẹn lãnh thổ thiêng liêng của Tổ quốc.\nHình ảnh hoa sen mang đến cho bức tranh một vẻ đẹp dịu dàng, thanh khiết mà sâu lắng. Hoa sen tượng trưng cho phẩm chất cao đẹp của con người Việt Nam: giản dị, chân thành, kiên cường và giàu lòng nhân ái. Sen mọc lên từ bùn đất nhưng vẫn tỏa hương thơm ngát, cũng như người lính dù trải qua bao gian khổ, thử thách vẫn giữ trọn phẩm chất cao quý, tình yêu thương đồng đội và tình cảm gắn bó với nhân dân. Hoa sen còn gửi gắm ước vọng về một đất nước hòa bình, nơi trẻ em được cắp sách đến trường, mọi người được sống trong hạnh phúc và không còn tiếng bom đạn chiến tranh.\nĐặc biệt, hình ảnh trống đồng Đông Sơn là biểu tượng thiêng liêng của nền văn minh Việt cổ, của lịch sử và bản sắc văn hóa dân tộc. Những hoa văn trên mặt trống không chỉ thể hiện đời sống lao động, sinh hoạt và tín ngưỡng của cha ông mà còn gợi nhắc tinh thần đoàn kết, sức mạnh cộng đồng và ý chí dựng xây đất nước. Âm vang trống đồng như tiếng gọi từ ngàn xưa vọng về hiện tại, nhắc nhở mỗi người Việt Nam rằng: chúng ta được sinh ra từ một dân tộc có truyền thống lịch sử hào hùng, được lớn lên trên mảnh đất thấm đẫm mồ hôi, công sức và cả máu xương của biết bao thế hệ cha anh.\nBốn hình ảnh – một ý nghĩa. Chú bộ đội đại diện cho tinh thần bảo vệ Tổ quốc; con rồng tượng trưng cho sức mạnh và khát vọng dân tộc; hoa sen thể hiện phẩm chất cao đẹp của con người Việt Nam; trống đồng nhắc nhớ về cội nguồn và truyền thống lịch sử. Tất cả hòa quyện, tạo nên một bức tranh vừa mang vẻ đẹp truyền thống, vừa thể hiện khí thế hào hùng của dân tộc trong thời đại mới.\nChúng ta đang được sống trong hòa bình, được học tập dưới mái trường, được vui chơi bên gia đình và bạn bè. Nhưng có lẽ đôi khi chúng ta chưa thực sự hiểu hết giá trị của hai tiếng “hòa bình”. Bởi để có được cuộc sống bình yên hôm nay, biết bao thế hệ cha anh đã phải đánh đổi bằng tuổi trẻ, mồ hôi, nước mắt và cả sự hy sinh của mình.\nNgày 22/12 không chỉ là dịp để chúng ta ôn lại truyền thống vẻ vang của Quân đội nhân dân Việt Nam, mà còn là dịp để mỗi người tự nhắc nhở mình về trách nhiệm đối với quê hương, đất nước.\nLà thế hệ trẻ hôm nay, chúng em hiểu rằng lòng yêu nước không nhất thiết phải bắt đầu từ những điều lớn lao. Lòng yêu nước có thể bắt đầu từ việc chăm chỉ học tập, rèn luyện đạo đức, sống có kỷ luật, biết yêu thương, đoàn kết, giúp đỡ mọi người và có trách nhiệm với cộng đồng. Đối với học sinh trong môi trường giáo dục nghề nghiệp mang truyền thống quân đội, chúng em càng ý thức sâu sắc hơn về giá trị của kỷ luật, tinh thần tự giác, ý chí vượt khó và tác phong của người quân nhân.\nChúng em xin hứa sẽ không ngừng nỗ lực học tập, rèn luyện bản thân, nuôi dưỡng ước mơ và khát vọng cống hiến; quyết tâm trở thành những công dân có ích, góp phần xây dựng quê hương, đất nước ngày càng giàu mạnh.\nBức tranh khép lại, nhưng thông điệp vẫn còn vang vọng. Đó là lời nhắc nhở về cội nguồn, là niềm tự hào về truyền thống dân tộc, là tình yêu dành cho những người lính và cũng là lời hứa của thế hệ trẻ hôm nay đối với tương lai đất nước.",
    "link": "https://drive.google.com/file/d/1xwCkKv809zCxJcVQji-PzZHn4WIFhsLr/view"
  },
  "10D2": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM\nMÀU ÁO LÍNH – MÁI TRƯỜNG EM YÊU\nChào mừng kỷniệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944\n– 22/12/2026)\n1. Tên tác phẩm: Màu áo lính – Mái trường em yêu.\n2. Chủđề: Hình tượng người lính Bộđội CụHồvà tình yêu đối với mái trường Cao\nđẳng nghềsố1\n3. Ý tưởng sáng tác\nCó những màu áo đi cùng năm tháng, có những mái trường trởthành một phần ký ức\nkhông thểnào quên. Với chúng em, màu xanh áo lính không chỉgợi nhớđến những\nngười chiến sĩ đang ngày đêm bảo vệTổquốc mà còn là màu sắc thân thuộc của mái\ntrường nơi chúng em đang học tập và trưởng thành.\nHướng tới kỷniệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam, tập thểlớp\nchúng em thực hiện tác phẩm “Màu áo lính – Mái trường em yêu” bằng tất cảsựtrân\ntrọng, lòng biết ơn và niềm tựhào đối với những người lính Bộđội CụHồ, đồng thời\ngửi gắm tình cảm chân thành dành cho Trường Cao đẳng nghềsố1 – BộQuốc phòng.\nÝ tưởng của tác phẩm được xây dựng từsựkết hợp giữa hai hình ảnh gần gũi và giàu\ný nghĩa: người chiến sĩ trong màu áo xanh quân đội và mái trường thân yêu. Nếu hình\ntượng người lính tượng trưng cho tinh thần yêu nước, lòng dũng cảm, ý chí kiên cường\nvà sựcống hiến thì hình ảnh mái trường lại đại diện cho tri thức, tuổi trẻ, niềm tin và\nnhững ước mơ vềtương lai.\nĐối với chúng em, được học tập trong một ngôi trường thuộc BộQuốc phòng là niềm\ntựhào, đồng thời cũng là động lực đểmỗi học sinh không ngừng cốgắng. Nơi đây,\nchúng em không chỉđược tiếp thu kiến thức văn hóa mà còn được rèn luyện ý thức tổ\nchức kỷluật, tinh thần đoàn kết, trách nhiệm và nghịlực vượt qua khó khăn.\n4. Ý nghĩa của tác phẩm\nTrải qua 82 năm xây dựng, chiến đấu và trưởng thành, Quân đội nhân dân Việt Nam\nluôn gắn bó với nhân dân, sẵn sàng vượt qua gian khổ, hy sinh đểbảo vệđộc lập, chủ\nquyền và sựbình yên của Tổquốc. Hình ảnh người lính Bộđội CụHồđã trởthành\nbiểu tượng đẹp đẽcủa lòng yêu nước, tinh thần trách nhiệm và sựtận tụy.\nChúng em hiểu rằng, đểcó được những ngày tháng bình yên, được cắp sách đến\ntrường, được học tập và theo đuổi những ước mơ của mình, biết bao thếhệcha anh đã\nphải đánh đổi bằng mồhôi, công sức và cảsựhy sinh. Trong thời bình, những người\nchiến sĩ vẫn âm thầm thực hiện nhiệm vụ, bảo vệbiên giới, biển đảo, giúp đỡnhân dân\nkhi gặp thiên tai và khó khăn.\n\n2\nBên cạnh hình ảnh người lính, tác phẩm còn là lời tri ân dành cho những người thầy,\nngười cô đang công tác tại Trường Cao đẳng nghềsố1. Đặc biệt, hình ảnh những\nngười thầy mặc áo lính đã đểlại trong chúng em nhiều tình cảm sâu sắc. Các thầy\nkhông chỉtruyền đạt kiến thức mà còn giúp chúng em hiểu được giá trịcủa kỷluật, sự\ntựgiác, tinh thần trách nhiệm và cách sống có ích cho cộng đồng.\nCó thểchúng em chưa làm được những việc lớn lao, chưa thểđứng nơi biên cương để\nbảo vệtừng tấc đất quê hương, nhưng chúng em có thểbắt đầu bằng những hành động\nnhỏmỗi ngày: đi học đúng giờ, nghiêm túc trong học tập, đoàn kết với bạn bè, kính\ntrọng thầy cô và có trách nhiệm với bản thân.\nĐó chính là cách đểthếhệtrẻchúng em thểhiện lòng biết ơn đối với những người đi\ntrước và tiếp nối những phẩm chất tốt đẹp của Bộđội CụHồ.\nTác phẩm còn thểhiện sựgắn kết của tập thểlớp. Qua hoạt động sáng tạo nghệthuật,\nmỗi thành viên có cơ hội đóng góp ý tưởng, phát huy năng khiếu, học cách phối hợp\nvà cùng nhau tạo nên một sản phẩm mang dấu ấn chung của tuổi học trò.\n5. Thông điệp của tác phẩm\nThông qua bức tranh, chúng em muốn gửi gắm thông điệp:\n“Tựhào màu áo lính – Yêu mái trường – Vững bước tương lai.”\nYêu nước không nhất thiết phải bắt đầu từnhững việc làm lớn lao. Lòng yêu nước có\nthểđược nuôi dưỡng từtình yêu đối với gia đình, thầy cô, bạn bè, mái trường và từsự\ncốgắng hoàn thiện bản thân mỗi ngày.\nMàu xanh áo lính là màu của sựbình yên, niềm tin và hy vọng. Mái trường là nơi chắp\ncánh cho những ước mơ, nơi giúp chúng em có thêm hành trang đểvững bước trên\ncon đường phía trước.\nChúng em mong muốn mỗi người khi ngắm nhìn tác phẩm sẽcảm nhận được vẻđẹp\ncủa người lính, tình cảm trong sáng của tuổi học trò và niềm tựhào khi được học tập\ndưới mái trường Cao đẳng nghềsố1 – BộQuốc phòng.\n6. Chất liệu và hình thức thểhiện\n\nThểloại: Tranh vẽtay.\n\nKích thước: KhổA1 (594 × 841 mm).\n\nChất liệu:vẽtranh giấy A1,màu nước, bút dạ, chì\n\nHình thức thểhiện: Kết hợp hình tượng người lính với hình ảnh mái trường,\nhướng đến sựhài hòa vềmàu sắc, bốcục và cảm xúc nghệthuật.\nTác phẩm hướng đến vẻđẹp gần gũi, chân thực, trang trọng, thểhiện tinh thần sáng\ntạo và tình cảm của tập thểhọc sinh đối với chủđềtriển lãm “Trái tim màu xanh”.\n7. Thông tin thực hiện\n\n3\n\nĐơn vị: Tập thểlớp 10D2\n\nTrường: Cao đẳng nghềsố1\n\nDanh sách học sinh thực hiện: Tập thểlớp 10D2\n\nGiáo viên chủnhiệm: Nguyễn Quỳnh Mai\nNhân dịp kỷniệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam, tập thểlớp\nchúng em xin gửi lời tri ân sâu sắc đến các thếhệcán bộ, chiến sĩ, những người thầy,\nngười cô đã và đang cống hiến cho sựnghiệp xây dựng, bảo vệTổquốc và giáo dục\nthếhệtrẻ.\nChúng em tựhào vềmàu xanh áo lính, tựhào vềmái trường đang học tập và nguyện\nkhông ngừng cốgắng, rèn luyện đểtrởthành những người trẻcó tri thức, có trách\nnhiệm và sống có ích.\nMàu áo lính thắp sáng niềm tin, mái trường yêu thương chắp cánh những ước\nmơ.",
    "link": "https://drive.google.com/file/d/1HIF1IK0T6TXlDuA9IyxzYZ4bZTSDgZP4/view"
  },
  "10D3": {
    "text": "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\nLIÊN CHI ĐOÀN TTGĐ&ĐT VĂN HOÁ\nCHI ĐOÀN LỚP 10D3\n\nĐOÀN TNCS HỒ CHÍ MINH\n\nThái Nguyên, ngày 09 tháng 12 năm 2026\nBẢN THUYẾT MINH BÁO TƯỜNG DỰ THI\nCuộc thi vẽ tranh, làm báo tường và Triển lãm “Trái tim màu xanh”\nChào mừng kỷ niệm 82 năm ngày thành lập Quân đội nhân dân Việt Nam\n(22/12/1944–22/12/2026)\n\nI. THÔNG TIN CHUNG VỀ TỜ BÁO TƯỜNG\nTên tác phẩm báo\ntường\n“TRÁI TIM MÀU XANH – HÀNH TRÌNH NGƯỜI\nLÁI ĐÒ ÁO LÍNH”\nChủ đề thực hiện\n“Người thầy của Trường Cao đẳng nghề số 1” – Tri ân các\nthầy cô giảng dạy và những người thầy mặc áo lính.\nHình thức & Quy\ncách\nBáo tường khổ A0 (841 × 1189 mm) vẽ tay kết hợp bài viết\ntrên nền formex cứng, đóng viền hoa gọn đẹp, đặt trên giá\nđỡ cao 150 cm; chữ rõ đọc được ở khoảng cách 1,5 m.\nCác chuyên mục (06\nmục)\nLời ngỏ; Xã luận “Người thầy mặc áo lính”; Vè 22/12; Thơ\n5 chữ; Những giờ lên lớp đặc biệt & Xưởng thực hành (Bài\ngiảng không quên); Bài hát “Hát mãi khúc quân hành”.\nĐơn vị thực hiện\nTập thể Chi đoàn lớp 10D3 – Trung tâm GD&ĐT Văn hoá\n(GVCN: Đinh Thị Thu Trang).\nII. Ý TƯỞNG BỐ CỤC VÀ NỘI DUNG TÁC PHẨM\nTờ báo tường khổ A0 lấy hình tượng ngọn hải đăng soi đường và con tàu tri thức\nvượt sóng làm trục bố cục trung tâm, tôn vinh truyền thống hơn 60 năm của Trường\nCao đẳng nghề số 1 (tiền thân Trường Lái xe Quân khu Việt Bắc thành lập năm 1965,\ntrụ sở tại Ngõ 233 Quang Trung, phường Phan Đình Phùng, tỉnh Thái Nguyên):\n• Phía trên & bầu trời đèn trời: Huy hiệu Đoàn TNCS Hồ Chí Minh cùng biểu tượng\ncánh chim số 1 dẫn lối tới các đèn trời mang tên chuyên mục Lời ngỏ, Xã luận, Vè\n22/12, Thơ 5 chữ.\n• Khu trung tâm – Con thuyền trên sóng biển: Cánh buồm lớn trang trọng đặt bài\nthơ 5 chữ sáng tác về nghề và người thầy áo lính; hai bên điểm xuyết 2 khung ảnh thực\ntế “Những giờ lên lớp đặc biệt” và “Xưởng thực hành” (ghi rõ nguồn ảnh); góc dưới\ntrái là khuông nhạc “Hát mãi khúc quân hành” (Diệp Minh Tuyền) và góc phải là ngọn\nđuốc tri thức bừng sáng trên chồng sách học nghề, thể hiện phương châm “Thực học –\nThực hành – Kỷ luật – Hiệu quả – Phụng sự Tổ quốc”.\n\n2\nIII. Ý NGHĨA, THÔNG ĐIỆP VÀ PHIẾU GIỚI THIỆU NGẮN (5–7 DÒNG)\nTác phẩm báo tường: “Trái tim màu xanh – Hành trình người lái đò áo lính” —\nLớp: 10D3\nÝ tưởng & Thông điệp: Kết nối hình tượng ngọn hải đăng màu xanh soi đường, con\nthuyền căng buồm hướng dương và ngọn đuốc tri ân trên trang vở – xưởng máy, tờ\nbáo khắc họa hành trình hơn 60 năm (1965–2026) dìu dắt học trò của những người\nthầy mặc áo lính. Tri ân thầy cô giữ lửa theo phương châm “Thực học – Thực hành –\nKỷ luật – Hiệu quả – Phụng sự Tổ quốc”, tập thể 40 học sinh 10D3 quyết tâm “Vững\ntay nghề – Sáng tương lai”, chào mừng 82 năm QĐNDVN (22/12/1944–22/12/2026).\nIV. BÀI THUYẾT TRÌNH TRỰC TIẾP TẠI TRIỂN LÃM\nKính thưa Quý vị đại biểu, Quý thầy cô giáo cùng toàn thể các bạn học sinh!\nChào mừng kỷ niệm 82 năm ngày thành lập Quân đội nhân dân Việt Nam, tập thể lớp\n10D3 xin giới thiệu tờ báo tường khổ A0 mang tên “Trái tim màu xanh – Hành trình\nngười lái đò áo lính”. Hình ảnh ngọn hải đăng rực sáng và con thuyền căng buồm ra\nkhơi tượng trưng cho sự dìu dắt tận tụy của các thầy cô Trường Cao đẳng nghề số 1 –\nngôi trường có bề dày truyền thống từ năm 1965. Qua từng trang Lời ngỏ, Xã luận, Vè\n22/12, Thơ 5 chữ, những bức ảnh lớp học – xưởng thực hành và giai điệu Hát mãi\nkhúc quân hành, lớp 10D3 kính chúc quý thầy cô luôn giữ mãi ngọn lửa nhiệt huyết để\nđưa các thế hệ học sinh “Vững tay nghề – Sáng tương lai”. Em xin trân trọng cảm ơn!\nV. DANH SÁCH BAN BIÊN TẬP VÀ HỌC SINH THỰC HIỆN\nSTT\nHọ và tên\nNhiệm vụ\nPhân công thực hiện\n1\nĐặng Văn Hiệp\nLớp trưởng\nTổng biên tập, thuyết trình triển lãm\n2\nĐặng Bảo Quốc\nLớp phó học tập Biên tập Lời ngỏ, Xã luận, chính tả\n3\nNguyễn Thế Phong\nLớp phó LĐ\nLàm nền formex A0, viền hoa, giá đỡ\n4\nNguyễn Trọng Hùng Tổ trưởng Tổ 1\nVẽ hải đăng, con thuyền & đèn trời\n5\nHoàng Trung Hiếu\nTổ trưởng Tổ 2\nSưu tầm ảnh Giờ học & Xưởng nghề\n6\nNinh Quảng Vũ\nTổ trưởng Tổ 3\nSáng tác Vè 22/12, Thơ 5 chữ,\nTruyện\n7\nTrần Quang Huy\nTổ phó Tổ 3\nChép khuông nhạc & bình chọn QR\n8\nTập thể lớp 10D3\n40 đoàn viên, HS Góp ý tưởng, chép bài, tô màu & cổ\nvũ\n\nGIÁO VIÊN CHỦ NHIỆM\n(Ký và ghi rõ họ tên)\n\nĐinh Thị Thu Trang\nTM. TẬP THỂ LỚP 10D3\nLỚP TRƯỞNG\n(Ký và ghi rõ họ tên)\n\nĐặng Văn Hiệp",
    "link": "https://drive.google.com/file/d/1hGqLlNnZ-y9qq2AA7Hz87jjq_zI5dvQ-/view"
  },
  "10D4": {
    "text": "TÊN TÁC PHẨM: TIẾP BƯỚC TRUYỀN THỐNG – VỮNG BƯỚC TƯƠNG\nLAI\nHọc sinh tham gia:\n1- Nguyễn Quang Huy\n2- Nguyễn Lưu Bảo Thanh\nCùng với sự hỗ trợ của toàn bộ các thành viên trong lớp.\nGVCN: Nguyễn Thu Huyền\nBài thuyết minh:\nBức tranh mang tên “Tiếp bước truyền thống – Vững bước tương lai” là thông\nđiệp mà chúng em muốn gửi gắm về niềm tự hào truyền thống quân đội, tinh\nthần hiếu học và khát vọng vươn lên của thế hệ trẻ hôm nay.\nỞ phần trên bức tranh là hình ảnh những người chiến sĩ trong màu áo quân phục,\nđại diện cho tinh thần yêu nước, lòng dũng cảm, ý chí kiên cường và sự hy sinh\ncao cả của các thế hệ cha anh. Hình ảnh người chiến sĩ trao gửi trái tim cũng thể\nhiện tình cảm gắn bó quân dân, sự sẻ chia và trách nhiệm đối với thế hệ trẻ. Đó\nchính là truyền thống tốt đẹp cần được gìn giữ và phát huy.\nỞ phần dưới là hình ảnh người thầy tận tình hướng dẫn học viên thực hành trên\nmáy móc, thiết bị kỹ thuật. Những người học viên chăm chú học tập, rèn luyện\ntừng thao tác thể hiện tinh thần chủ động, sáng tạo, quyết tâm làm chủ khoa học\ncông nghệ và nâng cao tay nghề. Đặc biệt, khẩu hiệu “Thầy dạy tốt – Trò học\ntốt” chính là phương châm, là động lực để thầy và trò không ngừng phấn đấu\ntrong sự nghiệp giáo dục và đào tạo.\nHai phần của bức tranh tuy khác nhau về hình ảnh nhưng cùng hòa quyện trong\nmột ý nghĩa: Lấy truyền thống làm nền tảng, lấy tri thức và tay nghề làm hành\ntrang để xây dựng tương lai.\nThông qua bức tranh, chúng em muốn gửi gắm thông điệp: Mỗi học viên hôm\nnay cần biết trân trọng truyền thống, nuôi dưỡng lý tưởng sống đẹp, tích cực học\ntập, rèn luyện kỷ luật, nâng cao trình độ chuyên môn để trở thành những người\nlao động có tay nghề, có trách nhiệm, góp phần xây dựng và bảo vệ Tổ quốc.\nTự hào truyền thống – Vững vàng bản lĩnh – Giỏi chuyên môn – Sáng tương lai!\nĐó cũng chính là lời hứa và quyết tâm của thế hệ trẻ hôm nay.\nXin trân trọng cảm ơn!",
    "link": "https://drive.google.com/file/d/1UjjVJq9_lgs7eNwb3Q5WF_fyDGK0StiS/view"
  },
  "10D5": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM\n22/12- Vang mãi bản hùng ca người lính Việt Nam\nChào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam\n(22/12/1944– 22/12/2026)\n1. Tên tác phẩm: 22/12- Vang mãi bản hùng ca người lính Việt Nam\n2. Chủ đề: Hình tượng người lính Bộ đội Cụ Hồ qua các thời kỳ\n3. Ý tưởng sáng tác\nKhi bắt tay vào thực hiện tác phẩm, chúng em đã suy nghĩ làm thế nào để có thể truyền tải\nđược không khí trang nghiêm, hào hùng của ngày 22/12 thông qua một bức tranh. Từ đó,\nchúng em đã lựa chọn cách bố trí hình ảnh chân dung ở vị trí trung tâm, kết hợp với\nnhững dòng chữ lớn như “Kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam”\nđể làm nổi bật nội dung chính của tác phẩm.\nHình ảnh chân dung Bác Hồ ở trung tâm là điểm nhấn quan trọng, gợi lên sự kính trọng\nđối với những thế hệ đi trước, những con người đã dành cả cuộc đời mình cho sự nghiệp\ncách mạng và độc lập dân tộc. Những dòng chữ được trình bày nổi bật xung quanh nhằm\nnhấn mạnh dấu mốc lịch sử đáng nhớ của Quân đội nhân dân Việt Nam.\nBên cạnh đó, chúng em còn sử dụng các hình ảnh và họa tiết trang trí mang ý nghĩa lịch\nsử, quân đội và đất nước để tạo nên sự hài hòa cho tổng thể bức tranh. Em lựa chọn cách\nthể hiện bằng những nét vẽ phác thảo trước, sau đó sẽ hoàn thiện bằng màu sắc để làm nổi\nbật từng chi tiết.\nMỗi đường nét, mỗi hình ảnh trong tranh đều được em thực hiện bằng sự tập trung và tình\ncảm chân thành. Dù tác phẩm chưa phải là một bức tranh hoàn hảo về mặt kỹ thuật,\nnhưng em mong muốn gửi gắm vào đó tất cả lòng biết ơn, niềm kính trọng và niềm tự hào\ncủa mình đối với những người chiến sĩ Việt Nam.\n4. Ý nghĩa của tác phẩm\nĐối với em, tác phẩm không đơn thuần chỉ là một bức tranh chào mừng ngày lễ lớn của\ndân tộc mà còn mang nhiều ý nghĩa sâu sắc.\nTrước hết, tác phẩm nhắc nhở chúng ta về ngày 22/12/1944 – ngày thành lập Đội Việt\nNam Tuyên truyền Giải phóng quân, tiền thân của Quân đội nhân dân Việt Nam ngày\nnay. Trải qua 82 năm xây dựng, chiến đấu và trưởng thành, quân đội ta đã viết nên những\ntrang sử hào hùng, góp phần quan trọng vào sự nghiệp giải phóng dân tộc, thống nhất đất\nnước và bảo vệ Tổ quốc.\nBức tranh còn là lời tri ân sâu sắc gửi đến các anh hùng liệt sĩ, các thương binh, bệnh binh\nvà những người lính đã cống hiến tuổi trẻ, sức lực, thậm chí cả tính mạng để đất nước có\nđược hòa bình như ngày hôm nay.\nKhông chỉ vậy, tác phẩm còn nhắc nhở thế hệ trẻ chúng em phải biết trân trọng giá trị của\nhòa bình, độc lập và tự do. Chúng em được sống trong một đất nước yên bình, được học\ntập, vui chơi và theo đuổi ước mơ là nhờ sự hy sinh và bảo vệ của biết bao thế hệ đi trước.\n\n5. Thông điệp của tác phẩm\nThông qua tác phẩm, em muốn gửi gắm thông điệp: “Hãy luôn ghi nhớ công ơn thế hệ\ncha anh, trân trọng hòa bình hôm nay và sống có trách nhiệm để xây dựng, bảo vệ Tổ\nquốc ngày mai.”\nLà một học sinh, em hiểu rằng lòng yêu nước không nhất thiết phải thể hiện bằng những\nviệc làm lớn lao. Lòng yêu nước có thể bắt đầu từ những hành động giản dị trong cuộc\nsống hằng ngày như chăm chỉ học tập, lễ phép với thầy cô, kính trọng ông bà, cha mẹ,\nđoàn kết với bạn bè, chấp hành tốt nội quy và tích cực tham gia các hoạt động có ích cho\ncộng đồng.\n6. Chất liệu và hình thức thể hiện\n- Thể loại: Tranh vẽ tay.\n- Kích thước: Khổ A1 (594 × 841 mm).\n- Chất liệu: Vẽ tranh giấy A1,màu nước, bút dạ, chì\n- Hình thức thể hiện: Kết hợp hình tượng người lính Bộ đội cụ hồ (hình ảnh Bác Hồ) gắn\nvới hình ảnh chữ S, với quốc hoa (hoa sen) của Việt Nam thể hiện sức mạnh, đoàn kết và\nphát triển cùng với một “Trái tim màu xanh”\n7. Thông tin thực hiện\n- Đơn vị: Tập thể lớp 10D5\n- Trường: Cao đẳng nghề số 1\n- Danh sách học sinh thực hiện: Tập thể lớp 10D5\n- Giáo viên chủ nhiệm: Hoàng Thị Tú Anh\nKính thư quý thầy cô và các bạn!\n82 năm là một chặng đường lịch sử đáng tự hào của Quân đội nhân dân Việt Nam. Dù\nthời giam có trôi qua những chiến công, hi sinh và tinh thần bất khuất vẫn luôn được các\nthế hệ hôm nay ghi nhớ và trân trọng. Với tác phẩm “ 22/12- Vang mãi bản hùng ca người\nlính Việt Nam”. Tập thể lớp 10D5 chúng em mong muốn góp một phần nhỏ bé để lan tỏa\ntình yêu quê hương, đất nước, lòng biết ơn đối với những người chiến sĩ và niềm tự hào\nvề truyền thống vẻ vang của dân tộc Việt Nam\nCuối cùng, chúng em xin kính chúc quý thầy cô thật nhiều sức khỏe, chúc các bạn học\nsinh trường Cao đẳng nghề số 1- luôn chăm ngoan, học giỏi, nuôi dưỡng trong mình tình\nyêu quê hương, đất nước.\nChúng em xin chân thành cảm ơn !",
    "link": "https://drive.google.com/file/d/10FgKs9_TW4H1xLw-Omf-6K9qNhzNMPvG/view"
  },
  "10D6": {
    "text": "BÀI THUYẾT TRÌNH VỀ TÁC PHẨM TRANH VẼ\nChủ đề: QUÊ HƯƠNG – TỔ QUỐC – NGƯỜI CHIẾN SĨ\nLớp: 10D6\nGVCN: Vương Thị Thái Hà\nHS thực hiện: Tập thể HS 10D6\n1. Tên tác phẩm: “TỔ QUỐC TRONG TRÁI TIM NGƯỜI LÍNH\n2. Chủ đề của tác phẩm:\nTác phẩm thể hiện tình yêu quê hương, đất nước, niềm tự hào dân tộc và\nhình ảnh cao đẹp của người chiến sĩ Quân đội nhân dân Việt Nam trong sự nghiệp\nxây dựng, bảo vệ Tổ quốc. Qua những hình ảnh gần gũi, giàu ý nghĩa, bức tranh\ngửi gắm tình cảm trân trọng, biết ơn của thế hệ trẻ đối với những người đang ngày\nđêm cống hiến, bảo vệ sự bình yên cho đất nước.\n3. Ý tưởng sáng tác:\nXuất phát từ tình yêu quê hương, đất nước và lòng biết ơn đối với những\nngười chiến sĩ đang ngày đêm thực hiện nhiệm vụ bảo vệ Tổ quốc, tập thể học sinh\nchúng em đã cùng nhau lên ý tưởng và thể hiện bức tranh với hình ảnh người lính\nlàm nhân vật trung tâm.\nỞ vị trí nổi bật nhất của bức tranh là hình ảnh người chiến sĩ trẻ trong bộ\nquân phục, đội mũ có ngôi sao vàng, tay nâng niu cây súng. Người chiến sĩ chính\nlà biểu tượng cho thế hệ thanh niên Việt Nam sẵn sàng tiếp bước cha anh, góp sức\nmình vào sự nghiệp bảo vệ và xây dựng đất nước.\nPhía trên người chiến sĩ là hình ảnh ngôi sao vàng năm cánh – biểu tượng\nthiêng liêng của lá cờ Tổ quốc, tượng trưng cho niềm tự hào dân tộc, tinh thần\nđoàn kết và khát vọng độc lập, tự do.\nBên trái bức tranh là hình ảnh ngọn hải đăng vững chãi, gợi lên hình ảnh\nnhững vùng biển, đảo quê hương. Ngọn hải đăng không chỉ có ý nghĩa dẫn đường\ncho những con tàu mà còn tượng trưng cho niềm tin, ý chí kiên cường và tinh thần\nbền bỉ trong công cuộc bảo vệ chủ quyền biển đảo Việt Nam.\n\nPhía bên phải là những cánh chim bồ câu đang tung bay trên bầu trời. Đó là\nbiểu tượng của hòa bình, tự do và khát vọng về một cuộc sống tươi đẹp, không có\nchiến tranh.\nĐặc biệt, hình ảnh những bông hoa sen và lá sen ở phía dưới bức tranh\ntượng trưng cho vẻ đẹp thanh cao, thuần khiết, sức sống bền bỉ và phẩm chất tốt\nđẹp của con người Việt Nam. Hoa sen còn gợi nhắc đến truyền thống văn hóa lâu\nđời và tâm hồn trong sáng của dân tộc.\nTất cả những hình ảnh ấy được kết nối hài hòa, tạo nên một bức tranh vừa\nmang vẻ đẹp truyền thống, vừa thể hiện tinh thần yêu nước và khát vọng hòa bình\ncủa thế hệ trẻ hôm nay.\n4. Ý nghĩa của tác phẩm:\nBức tranh không chỉ đơn thuần là một sản phẩm mỹ thuật mà còn chứa đựng\nnhững tình cảm và suy nghĩ sâu sắc của chúng em về quê hương, đất nước. Thông\nqua tác phẩm, chúng em muốn thể hiện lòng biết ơn đối với các thế hệ cha anh đã\nhy sinh, cống hiến vì độc lập, tự do của dân tộc; đồng thời bày tỏ niềm tự hào về\nhình ảnh người chiến sĩ Việt Nam trong thời đại mới.\n5. Thông điệp gửi gắm qua tác phẩm: Qua bức tranh, chúng em muốn gửi đến\nmọi người thông điệp:\n“YÊU NƯỚC BẮT ĐẦU TỪ NHỮNG ĐIỀU GIẢN DỊ NHẤT – HÃY SỐNG\nCÓ TRÁCH NHIỆM, BIẾT ƠN QUÁ KHỨ, TRÂN TRỌNG HIỆN TẠI VÀ\nCHUNG TAY XÂY DỰNG TƯƠNG LAI ĐẤT NƯỚC.”\n6. Chất liệu thực hiện:\nTác phẩm được thực hiện bằng chất liệu giấy vẽ và bút chì. Dù được thể\nhiện bằng những nét vẽ giản dị, mộc mạc, bức tranh vẫn chứa đựng tình cảm chân\nthành, sự sáng tạo và tinh thần đoàn kết của các thành viên trong nhóm.\nBức tranh mang tên “Tổ quốc trong trái tim người lính” là tình cảm chân\nthành mà tập thể chúng em muốn gửi gắm đến quê hương, đất nước và những\nngười chiến sĩ đang ngày đêm bảo vệ cuộc sống bình yên cho nhân dân. “Tổ quốc\nkhông chỉ ở ngoài kia, mà còn luôn hiện hữu trong trái tim mỗi người Việt\nNam.”",
    "link": "https://drive.google.com/file/d/1DW_SM3nqY1c_InShGY44_GpaG_eyhAgL/view"
  },
  "10D7": {
    "text": "BẢN THUYẾT MINH BÁO TƯỜNG\nCHỦ ĐỀ: NGƯỜI THẦY CỦA TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\nTÊN TÁC PHẨM: TRI ÂN THẦY CÔ – THẮP SÁNG ƯỚC MƠ\nTập thể thực hiện: Lớp 10A7\nGiáo viên chủ nhiệm: Trần Thu Hằng\n1. CHỦ ĐỀ VÀ BỐ CỤC TÁC PHẨM\nHướng tới kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, tập\nthể lớp 10A7 thực hiện tác phẩm báo tường với chủ đề “Người thầy của Trường\nCao đẳng Nghề số 1”. Tác phẩm được kết tinh từ tình cảm yêu quý, lòng biết ơn\nsâu sắc và sự kính trọng chân thành của học sinh dành cho những người thầy,\nngười cô đang ngày ngày tận tụy giảng dạy, rèn giũa và dìu dắt chúng em trưởng\nthành dưới mái trường thân yêu.\nBố cục và hình ảnh trung tâm: Tờ báo được trình bày cân đối trên khổ giấy\nA0, nổi bật ở vị trí trung tâm là hình ảnh cô giáo với tà áo hồng dịu dàng, mái\ntóc dài, tay nâng bó hoa tươi thắm bên vòng tay quây quần của các em học sinh\n— biểu tượng ấm áp cho sự gắn bó, sẻ chia và lòng tri ân.\nTrang trí và nhận diện: Tiêu đề “Người thầy của Trường Cao đẳng Nghề số\n1” được đặt trang trọng trên dải băng nổi bật, gắn liền với logo nhà trường đầy\ntự hào; điểm xuyết xung quanh là sắc vàng hoa hướng dương và những trái tim\nnhỏ, mang lại tổng thể tươi sáng, gần gũi.\nCác khung chuyên mục và hình thức thể hiện: Bao quanh hình ảnh trung\ntâm là 05 chuyên mục: “Người thầy trong trái tim em”, “Bài giảng không quên”,\n“Thư gửi thầy cô”, “Ngày này năm xưa” và “Đố vui” — vừa giàu cảm xúc, vừa\nmang tính giáo dục và tương tác. Tác phẩm được thể hiện hoàn toàn thủ công,\nkết hợp hài hòa giữa nét chữ viết tay, tranh vẽ minh họa và mảng màu sinh\nđộng, phân chia bố cục mạch lạc để người xem dễ dàng theo dõi.\n2. NỘI DUNG CÁC CHUYÊN MỤC\n2.1. Người thầy trong trái tim em\nChuyên mục khắc họa hình ảnh người thầy giản dị mà cao quý trong tâm trí\nvà tình cảm của học sinh. Qua từng bài viết và dòng chia sẻ mộc mạc, chúng em\nmuốn tôn vinh sự tận tụy, tinh thần trách nhiệm cùng sự hy sinh thầm lặng của\nthầy cô trên bục giảng. Đây cũng là nơi gói trọn lòng kính trọng và biết ơn gửi\ntới những người luôn kiên nhẫn nâng bước chúng em.\n\n2.2. Bài giảng không quên\nChuyên mục lưu giữ những kỷ niệm đẹp đẽ trong suốt hành trình học tập và\nrèn luyện dưới mái trường. Đó có thể là những tiết học lý thuyết sôi nổi trên lớp,\nđó là những giờ cô dạy chúng em cách giao tiếp, lễ phép chào hỏi với người lớn,\nthầy cô và cán bộ trong trường. Cô dạy chúng em nhiều bài học hay trong cuộc\nsống. Qua đó, chúng em thêm thấm thía rằng tri thức thầy cô trao truyền không\nchỉ là kiến thức chuyên môn, mà còn là những bài học quý giá về đạo đức, ý chí\nvà cách làm người.\n2.3. Thư gửi thầy cô\nĐây là góc nhỏ lắng đọng để học sinh gửi gắm tâm tư, tình cảm chân thành\nqua những lá thư tay, vần thơ và lời nhắn nhủ. Mỗi nét chữ đều chất chứa lòng\ntri ân sâu sắc và lời chúc tốt đẹp nhất dành tặng thầy cô, góp phần lan tỏa truyền\nthống “Tôn sư trọng đạo” cao đẹp giữa thầy và trò.\n2.4. Ngày này năm xưa\nChuyên mục ôn lại những dấu mốc lịch sử hào hùng của dân tộc, đặc biệt là\nngày 22/12/1944 — Ngày thành lập Quân đội nhân dân Việt Nam. Thông qua\nnhững tư liệu cô đọng và hình ảnh minh họa trang trọng, chuyên mục giúp người\nđọc hiểu sâu sắc hơn về truyền thống vẻ vang của quân đội ta, từ đó bồi đắp lòng\nyêu nước, niềm tự hào dân tộc và tri ân các thế hệ cha anh đã cống hiến cho\nTổ quốc.\n2.5. Đố vui\nChuyên mục mang đến sắc màu tươi trẻ, sinh động cho tờ báo tường. Hệ\nthống câu hỏi và câu đố xoay quanh chủ đề thầy cô, mái trường và truyền thống\nQuân đội nhân dân Việt Nam giúp người đọc vừa thư giãn, vừa mở mang kiến\nthức, đồng thời tạo sự giao lưu, gắn kết giữa các thành viên trong tập thể lớp.\n3. Ý NGHĨA VÀ THÔNG ĐIỆP\nTrong môi trường đào tạo nghề và văn hóa, điều đọng lại sâu sắc nhất trong\nký ức học sinh không chỉ là những trang giáo án lý thuyết, mà còn là sự kiên\nnhẫn, bao dung của thầy cô mỗi khi chúng em mắc lỗi hay giải bài tập sai trong\ngiờ học. Tờ báo tường chính là lời cảm ơn mộc mạc, chân thành nhất mà tập thể\nlớp 10A7 muốn gửi tới các thầy, các cô.\nQua từng trang viết, từng góc vẽ nhỏ trên báo, tập thể lớp cũng tự nhắc nhở\nbản thân không ngừng nỗ lực học tập, rèn luyện tay nghề và giữ vững nề nếp, kỷ\nluật để xứng đáng với tâm huyết và sự tận tụy của thầy cô.\n\n4. CHẤT LIỆU VÀ VẬT LIỆU SỬ DỤNG\nTác phẩm được thực hiện trên khổ giấy A0 bằng hình thức vẽ và trang trí\nthủ công hoàn toàn. Các vật liệu chính bao gồm giấy vẽ khổ lớn, bút chì để phác\nthảo bố cục, bút mực viết nội dung và bút màu để tô điểm hình ảnh minh họa.\nNhững gam màu tươi sáng, hài hòa được phối hợp khéo léo nhằm làm nổi bật\nhình ảnh trung tâm và tiêu đề, kết hợp cùng kiểu chữ viết tay và họa tiết biểu\ntượng giàu tính thẩm mỹ.\nViệc lựa chọn thể hiện thủ công không chỉ tạo nên dấu ấn riêng biệt, gần gũi\ncho tác phẩm mà còn kết tinh tinh thần đoàn kết, sự sáng tạo và tâm huyết của\ntừng thành viên lớp 10A7 trong suốt quá trình thực hiện.",
    "link": "https://drive.google.com/file/d/1crnj1DJbUOx78n9F_OJJFym3ONLXesn-/view"
  },
  "10D8": {
    "text": "NGÀY NÀY NĂM XƯA • 22/12/1944 – 22/12/2026 | 1\nTÁC PHẨM BÁO TƯỜNG KỶ NIỆM 82 NĂM\nNGÀY NÀY NĂM XƯA\nQUÂN ĐỘI NHÂN DÂN VIỆT NAM • 22/12/1944 – 22/12/2026\nDẤU MỐC LỊCH SỬ\nNgày 22/12/1944, tại khu rừng Trần Hưng Đạo, huyện\nNguyên Bình, tỉnh Cao Bằng, Đội Việt Nam Tuyên truyền\nGiải phóng quân được thành lập theo chỉ thị của Chủ tịch\nHồ Chí Minh. Đây là tổ chức tiền thân của Quân đội nhân\ndân Việt Nam ngày nay.\nSự ra đời của đội quân đầu tiên đánh dấu bước trưởng\nthành quan trọng của lực lượng vũ trang cách mạng, mở\nđầu truyền thống vẻ vang của Quân đội nhân dân Việt\nNam.\nKHOẢNH KHẮC KHỞI ĐẦU\nHình ảnh tái hiện lễ thành lập Đội Việt Nam Tuyên truyền Giải phóng quân tại khu rừng Trần Hưng Đạo.\nTỪ ĐỘI QUÂN ĐẦU TIÊN ĐẾN TRUYỀN THỐNG VẺ VANG\nTừ những ngày đầu với lực lượng còn non trẻ, quân đội ta không ngừng trưởng thành, lớn mạnh, cùng\ntoàn dân đấu tranh giành độc lập, bảo vệ Tổ quốc và xây dựng đất nước. Ngày 22/12 hằng năm là dịp để\nôn lại truyền thống, tri ân các thế hệ cán bộ, chiến sĩ đã cống hiến cho sự nghiệp cách mạng.\n\nNGÀY NÀY NĂM XƯA • 22/12/1944 – 22/12/2026 | 2\nÝ NGHĨA – THÔNG ĐIỆP\nGIỮ VỮNG TRUYỀN THỐNG • TIẾP BƯỚC CHA ANH\nÝ NGHĨA NGÀY 22/12\nNgày 22/12 là Ngày thành lập Quân đội nhân dân Việt Nam. Từ năm 1989, ngày này đồng thời được tổ\nchức là Ngày hội Quốc phòng toàn dân, thể hiện sức mạnh đoàn kết và trách nhiệm của toàn dân trong\nsự nghiệp xây dựng, bảo vệ Tổ quốc.\nTHÔNG ĐIỆP CỐT LÕI\n“Xây dựng lực lượng vũ trang cách mạng từ nhân dân, do nhân dân, vì nhân\ndân; lấy chính trị trọng hơn quân sự; gắn đấu tranh vũ trang với tuyên truyền,\nvận động quần chúng.”\nHình ảnh bộ đội trong lịch sử đấu tranh.\nHình ảnh Quân đội nhân dân Việt Nam trong thời bình.\nLỜI TRI ÂN VÀ TIẾP NỐI\nKỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam là dịp để thế hệ trẻ bày tỏ lòng biết ơn đối\nvới các thế hệ cha anh, những người đã hy sinh và cống hiến vì độc lập, tự do của dân tộc. Mỗi học sinh\nhôm nay hãy chăm ngoan, học tập tốt, rèn luyện bản lĩnh, sống có trách nhiệm để góp phần xây dựng\nquê hương, đất nước.\nTẬP THỂ THỰC HIỆN\nTẬP THỂ HỌC SINH LỚP 10D8\nGiáo viên chủ nhiệm: Vũ Thành Công",
    "link": "https://drive.google.com/file/d/1SzGvgU8leLyPiIbjRT8w4EXGF1WUo1Mj/view"
  },
  "10D9": {
    "text": "BÀI THUYẾT TRÌNH VỀ TÁC PHẨM BÁO TƯỜNG\nChủ đề: QUÊ HƯƠNG – TỔ QUỐC – NGƯỜI CHIẾN SĨ\nLớp: 10D9\nGVCN: Nguyễn Sơn Tùng\nHS thực hiện: Tập thể học sinh lớp 10D9\n1. Tên tác phẩm: “ÁO LÍNH VÀ BỤI PHẤN”\n2. Chủ đề của tác phẩm:\nTác phẩm là lời tri ân sâu sắc của tập thể học sinh lớp 10D9 gửi đến những\nngười thầy, người cô đang công tác và giảng dạy dưới mái trường quân đội – những\nngười vừa mang trên mình trách nhiệm của người chiến sĩ, vừa thực hiện sứ mệnh\ncao quý của người nhà giáo.\nThông qua tác phẩm, chúng em mong muốn khắc họa vẻ đẹp của màu áo lính, sự\ntận tụy của nghề giáo, đồng thời thể hiện lòng biết ơn, niềm tự hào và tình yêu đối\nvới quê hương, đất nước.\n3. Ý tưởng sáng tác:\nXuất phát từ lòng kính trọng và biết ơn đối với những người thầy mang màu áo\nlính, tập thể lớp 10D9 đã lựa chọn hai hình ảnh áo lính và bụi phấn làm biểu tượng\nxuyên suốt tác phẩm.\nMàu áo lính tượng trưng cho bản lĩnh, tinh thần kỷ luật và trách nhiệm với Tổ\nquốc; bụi phấn tượng trưng cho sự tận tụy, tình yêu thương và những cống hiến thầm\nlặng của nghề giáo. Sự kết hợp ấy khắc họa vẻ đẹp của người thầy – người chiến sĩ,\ntuy mang hai sứ mệnh nhưng cùng chung một lý tưởng: phụng sự Tổ quốc và xây\ndựng tương lai.\n4. Chất liệu và hình thức thể hiện:\nTác phẩm được thực hiện bằng nghệ thuật vẽ tranh kết hợp với kỹ thuật gấp hoa\nthủ công từ giấy báo, tạo nên sự hài hòa giữa hội họa và nghệ thuật trang trí. Sự kết\nhợp này giúp tác phẩm trở nên sinh động, giàu tính thẩm mỹ và mang dấu ấn riêng\ncủa tập thể lớp 10D9.\nĐiểm nhấn đặc biệt của tác phẩm là những bông hoa được tạo nên từ các trang\nbáo. Qua từng nếp gấp tỉ mỉ, chất liệu giấy báo bình dị được biến hóa thành những\nđóa hoa mang vẻ đẹp mộc mạc, gợi nhắc về dấu ấn thời gian và những giá trị tốt đẹp\nđược gìn giữ qua các thế hệ.\nViệc tận dụng giấy báo còn thể hiện sự sáng tạo, tinh thần tiết kiệm và ý thức\nbảo vệ môi trường. Mỗi nét vẽ, mỗi cánh hoa đều chứa đựng tâm huyết, sự khéo léo\nvà tình cảm chân thành của các thành viên trong lớp.\n\n5. Ý nghĩa của tác phẩm:\n“Áo lính và Bụi phấn” không chỉ đơn thuần là một tác phẩm báo tường mà còn\nlà món quà tinh thần chứa đựng tình cảm chân thành của tập thể lớp 10D9.\nTác phẩm thể hiện lòng biết ơn đối với những người chiến sĩ đã và đang cống\nhiến cho sự nghiệp xây dựng, bảo vệ Tổ quốc; đồng thời tôn vinh những người thầy,\nngười cô đang ngày ngày gieo mầm tri thức dưới mái trường quân đội.\nCó những sự hy sinh không được gọi tên, có những cống hiến chẳng cần lời ca\nngợi. Đó là những giờ lên lớp tận tụy, những lời nhắc nhở nghiêm khắc nhưng đầy\nyêu thương, những bài học không chỉ nằm trong sách vở mà còn theo chúng em suốt\nhành trình trưởng thành.\nTác phẩm cũng là lời nhắc nhở mỗi học sinh phải biết trân trọng quá khứ, nỗ lực\ntrong hiện tại và sống có trách nhiệm với tương lai của đất nước.\n6. Thông điệp gửi gắm qua tác phẩm:\nNhân dịp kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, tập thể\nlớp 10D9 xin kính gửi tới các thầy giáo, cô giáo và những người chiến sĩ lời tri ân\nsâu sắc nhất.\nThời gian có thể làm ngả màu những trang báo, bụi phấn có thể tan theo năm\ntháng, nhưng những bài học, tình yêu thương và hình ảnh người thầy trong màu áo\nlính sẽ mãi khắc sâu trong trái tim chúng em.\nThông qua tác phẩm, tập thể lớp 10D9 xin gửi đến mọi người thông điệp:\n“MÀU ÁO LÍNH GÌN GIỮ BÌNH YÊN TỔ QUỐC – BỤI PHẤN GIEO MẦM\nTƯƠNG LAI. HAI SỨ MỆNH, MỘT LÝ TƯỞNG, MỘT TRÁI TIM DÀNH\nTRỌN CHO ĐẤT NƯỚC.”\nTập thể lớp 10D9\nTrường Cao đẳng nghề số 1 – Bộ Quốc phòng",
    "link": "https://drive.google.com/file/d/1hLjt0GSt26a2F_iMjPV1TqCDm6QccdKn/view"
  },
  "10D10": {
    "text": "BẢN THUYẾT MINH BÁO TƯỜNG\nTRÁI TIM MÀU XANH\nTên tác phẩm: TRI ÂN QUÁ KHỨ - KIẾN TẠO TƯƠNG LAI\nTập thể lớp: 10A10 – Trường Cao đẳng Nghề số 1\nGVCN: Nguyễn Anh Hiếu\nKính thưa Ban Giám khảo, quý thầy cô giáo cùng toàn thể các bạn!\nCó những thế hệ đã gửi lại tuổi thanh xuân nơi chiến trường để đất nước có được\nhòa bình hôm nay. Có những hy sinh không thể đong đếm bằng lời, nhưng sẽ mãi\nđược ghi nhớ trong trái tim mỗi người Việt Nam.\nVới lòng biết ơn và niềm tự hào ấy, tập thể lớp 10A10 xin giới thiệu tác phẩm\nbáo tường mang tên “Trái tim Màu Xanh – Tuổi trẻ hôm nay, tiếp bước cha\nanh”, chào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam\n(22/12/1944 – 22/12/2026).\nTrước hết, ở phần đầu tác phẩm, hình ảnh Chủ tịch Hồ Chí Minh bên lá cờ đỏ sao\nvàng thể hiện lòng kính yêu đối với vị lãnh tụ vĩ đại của dân tộc. Đối diện là dòng\nchữ kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam, nhắc nhở\nchúng ta về truyền thống vẻ vang của quân đội và những chặng đường lịch sử hào\nhùng.\nNổi bật ở chính giữa bức báo tường là hình ảnh hai người chiến sĩ trong màu áo\nxanh quân phục cùng một nữ thanh niên ôm cuốn sách. Ba hình ảnh đại diện cho\nsự tiếp nối giữa các thế hệ: những người lính đang bảo vệ Tổ quốc và thế hệ trẻ\nđang học tập, rèn luyện để xây dựng đất nước. Phía sau là bầu trời xanh, những\ncánh chim trắng và thành phố hiện đại, tượng trưng cho hòa bình, tự do và khát\nvọng phát triển.\nỞ bên trái, ô “Lời ngỏ” gửi gắm lòng biết ơn đối với người lính Cụ Hồ, đồng thời\nnhắc nhở thế hệ hôm nay phải trân trọng quá khứ và sống có trách nhiệm. Phía\ndưới là ô “Tuổi trẻ hành động – Vì một Việt Nam xanh”, với hình ảnh đôi bàn\ntay nâng Trái Đất, cây xanh, thùng rác tái chế và những công trình năng lượng\nsạch. Tất cả cùng truyền tải thông điệp hãy bắt đầu tình yêu quê hương bằng\nnhững hành động nhỏ nhưng thiết thực.\nỞ bên phải, ô “Tri ân quá khứ – Vững bước tương lai” được đặt cạnh bức ảnh\nlịch sử đen trắng về những người lính và lá cờ. Hình ảnh ấy gợi nhớ những năm\ntháng chiến tranh gian khổ, nhắc chúng ta không bao giờ được lãng quên sự hy\nsinh của cha anh. Bên dưới là ô “Thông điệp”, khẳng định tuổi trẻ Việt Nam luôn\nmang trong tim màu xanh của hòa bình, lý tưởng và khát vọng vươn lên.\n\nĐặc biệt, tại vị trí trung tâm phía dưới, hình trái tim lớn mang dòng chữ “Tri ân\nhôm nay – Lan tỏa yêu thương – Vì một tương lai xanh hơn!” chính là thông\nđiệp xuyên suốt của toàn bộ tác phẩm. Ngay bên dưới là cuốn sách đang mở cùng\nnhững mầm lá xanh, tượng trưng cho tri thức, sự trưởng thành và những ước mơ\nđang được vun đắp.\nKhép lại bức báo tường là ô “Kết nối tương lai” với lời nhắn nhủ thế hệ trẻ cần\nđoàn kết, sáng tạo, không ngừng học hỏi và rèn luyện. Dòng chữ “Vì Việt Nam\nXanh – Sạch – Đẹp!” chính là lời hứa của tuổi trẻ về trách nhiệm xây dựng quê\nhương ngày càng văn minh, giàu đẹp.\nToàn bộ tác phẩm được kết hợp bởi ba gam màu chủ đạo: đỏ của Tổ quốc và lòng\nnhiệt huyết; xanh lá của sự sống và hy vọng; xanh dương của hòa bình và tương\nlai. Những hình ảnh hoa hướng dương, cánh chim, cây xanh và thành phố hiện\nđại đã kết nối các phần thành một câu chuyện đầy ý nghĩa: trân trọng quá khứ,\nsống tốt trong hiện tại và hướng tới tương lai.\nKính thưa Ban Giám khảo!\nThông qua tác phẩm này, tập thể lớp 10A10 muốn gửi gắm một điều giản dị nhưng\nsâu sắc: Chúng em không thể quay lại quá khứ để cùng cha anh chiến đấu, nhưng\ncó thể tiếp bước cha anh bằng việc học tập tốt, rèn luyện tốt, sống có trách nhiệm\nvà cống hiến cho quê hương.\nBởi quá khứ là niềm tự hào, hiện tại là trách nhiệm và tương lai là khát vọng.\nXin được kết thúc phần thuyết minh bằng thông điệp:\n“Tri ân hôm nay – Lan tỏa yêu thương – Vì một tương lai xanh hơn!”\nTập thể lớp 10A10 – Trường Cao đẳng Nghề số 1 xin kính chúc Ban Giám khảo,\nquý thầy cô sức khỏe, hạnh phúc và thành công.\nChúng em xin trân trọng cảm ơn!",
    "link": "https://drive.google.com/file/d/190WqgV0EhRb7fp5dAhlyv8SRPKimR8Sj/view"
  },
  "10D11": {
    "text": "NGƯỜI THẦY\nTRƯỜNG NGHỀ\n“Thắp sáng ước mơ – Vững bước tương lai”\nChủ đề: Tôn vinh người thầy và giá trị của giáo dục nghề nghiệp\n\n1. Ý TƯỞNG CHỦ ĐẠO\nHình ảnh trung tâm\nNgười thầy mặc áo đồng phục màu xanh đang ân cần hướng dẫn học sinh tìm hiểu và thực hành với thiết bị kỹ thuật.\nKhông gian xung quanh\nXưởng thực hành, máy móc, dụng cụ và những cuốn sách gợi lên môi trường học tập gắn liền với kiến thức và kỹ năng nghề.\nThông điệp\nNgười thầy không chỉ truyền đạt kiến thức mà còn đồng hành, định hướng và tiếp thêm động lực để học sinh tự tin bước vào tương lai.\n\n2. Ý NGHĨA CÁC HÌNH ẢNH\nNgười thầy\nĐại diện cho sự tận tâm, trách nhiệm, lòng yêu nghề và tinh thần dìu dắt học trò.\nHọc sinh thực hành\nThể hiện sự chủ động học hỏi, rèn luyện tay nghề và vận dụng kiến thức vào thực tế.\nMáy móc, dụng cụ\nTượng trưng cho tri thức chuyên môn, kỹ năng lao động và sự phát triển của khoa học – kỹ thuật.\nNhững cuốn sách\nGợi nhắc rằng kiến thức là nền tảng để mỗi học sinh trưởng thành và xây dựng tương lai.\n\n3. THÔNG ĐIỆP CỦA BỨC TRANH\nNgười thầy trường nghề là người truyền lửa đam mê,\ntrang bị kiến thức và rèn luyện kỹ năng cho thế hệ trẻ.\nTẬN TÂM\nDạy bằng trách nhiệm\nvà tình yêu nghề\nĐỒNG HÀNH\nHướng dẫn, sẻ chia\nvà khích lệ học trò\nĐỊNH HƯỚNG\nGiúp học sinh tự tin\nlập nghiệp, dựng xây tương lai\n\n4. LỜI TRI ÂN\nLời kết\nQua bức tranh, chúng em muốn gửi lời tri ân sâu sắc đến các thầy cô giáo trường nghề – những người đang ngày ngày tận tụy truyền dạy kiến thức, kỹ năng và kinh nghiệm sống.\nKính chúc các thầy cô luôn mạnh khỏe, giữ mãi nhiệt huyết với nghề và tiếp tục chắp cánh cho nhiều thế hệ học sinh.\nCHÚNG EM XIN CHÂN THÀNH CẢM ƠN!",
    "link": "https://drive.google.com/file/d/1_M5ZuuPGiDP9f525zdPjnZSRCkIsvV8Z/view"
  },
  "10D12": {
    "text": "PHIẾU GIỚI THIỆU TÁC PHẨM\nCHÀO MỪNG 82 NĂM NGÀY THÀNH LẬP\nQUÂN ĐỘI NHÂN DÂN VIỆT NAM\n22/12/1944 – 22/12/2026 • 37 năm Ngày hội Quốc phòng toàn dân\nTÊN TÁC PHẨM\n“Vững tay súng, sáng trang đời”\nĐƠN VỊ THỰC HIỆN\nTập thể lớp 10A12 – 41 học sinh và cô giáo chủ nhiệm.\nÝ TƯỞNG\nTác phẩm khắc họa hình ảnh người lính trong vai trò người thầy, tận tụy\ngiảng dạy và truyền đạt kiến thức, tay nghề cho học viên. Từ những bài\ngiảng hôm nay, các thế hệ học sinh được trang bị tri thức và kỹ năng để\ntrưởng thành, góp sức xây dựng đất nước.\nTHÔNG ĐIỆP\nNgười lính vừa vững vàng bảo vệ Tổ quốc, vừa tận tâm gieo tri thức. Mỗi bài\ngiảng góp phần đào tạo những người thợ có tay nghề, chung sức dựng xây\nđất nước.\nHÌNH ẢNH VÀ Ý NGHĨA\nNgười lính đứng lớp là điểm nhấn của tác phẩm: từ sự tận tụy giảng dạy, học\nviên được trao tri thức và tay nghề để trưởng thành. Bản đồ Việt Nam, lá cờ đỏ\nsao vàng và các lực lượng quân đội gợi nhắc nhiệm vụ bảo vệ Tổ quốc; những\nbài giảng góp phần đào tạo con người xây dựng đất nước.\nTỰ HÀO TRUYỀN THỐNG – VỮNG BƯỚC TƯƠNG LAI\nTập thể lớp 10A12",
    "link": "https://drive.google.com/file/d/1jSE2ACUvtzNBEBGEtL9WctzkUi36zuB5/view"
  },
  "10D13": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM TRANH VẼ\nCHỦ ĐỀ: GIỮ VỮNG CHỦ QUYỀN BIỂN ĐẢO VIỆT NAM\n\n1. THÔNG TIN CHUNG\n• Tên tác phẩm: Giữ vững chủ quyền biển đảo Việt Nam\n• Chủ đề: Giữ vững chủ quyền biển đảo Việt Nam\n• Chất liệu: Màu nước, màu sáp, acrylic trên giấy vẽ chuyên dụng (Khổ A1)\n• Giáo viên chủ nhiệm: Trương Thị Lan\n• Danh sách học sinh thực hiện: Nguyễn Đức Phúc, Dương Bảo Nam, Nguyễn Anh Thái, Hoàng Tuấn Anh, Trịnh Gia Bảo, Đoàn Lê Giang\n\n2. Ý TƯỞNG SÁNG TÁC\nTác phẩm bắt nguồn từ tình yêu quê hương, đất nước, niềm tự hào và lòng biết ơn sâu sắc dành cho các chiến sĩ hải quân đang ngày đêm canh giữ biển trời Tổ quốc. Ý tưởng cốt lõi là khắc họa hình ảnh Tổ quốc toàn vẹn thông qua bản đồ Việt Nam đỏ thắm với ngôi sao vàng ở vị trí trung tâm, kết nối đất liền với hai quần đảo Hoàng Sa và Trường Sa. Sự kết hợp giữa hình ảnh người chiến sĩ hải quân kiên cường bên cột mốc chủ quyền ở phía bên trái và đoàn tàu tuần tra rẽ sóng, đàn chim bồ câu trắng tung cánh ở phía bên phải tạo nên sự hòa quyện giữa tinh thần quyết tâm bảo vệ chủ quyền và khát vọng hòa bình, bình yên cho đất nước.\n\n3. Ý NGHĨA VÀ NỘI DUNG TÁC PHẨM\n• Hình ảnh trung tâm: Bản đồ Việt Nam rực đỏ cùng ngôi sao vàng năm cánh – biểu tượng thiêng liêng khẳng định chủ quyền, sự thống nhất, toàn vẹn lãnh thổ bất khả xâm phạm. Dù là đất liền hay biển đảo xa xôi, tất cả đều là một phần máu thịt thiêng liêng của Tổ quốc.\n• Phía bên trái: Người chiến sĩ hải quân trong bộ quân phục màu trắng với ánh mắt kiên định, đại diện cho hàng nghìn cán bộ, chiến sĩ đang kiên cường vượt qua muôn vàn khó khăn, nắng gió để bảo vệ biển đảo. Cột mốc chủ quyền Trường Sa khẳng định niềm tự hào và chủ quyền lãnh thổ vững chãi.\n• Phía bên phải: Biển xanh bao la giàu đẹp, những con tàu vững vàng giữa khơi xa thể hiện ý chí kiên cường, tinh thần đoàn kết bảo vệ biển trời. Đàn chim bồ câu trắng bay lượn biểu trưng cho khát vọng hòa bình, độc lập và hạnh phúc.\n\n4. THÔNG ĐIỆP GỬI GẮM\n“Biển đảo là một phần máu thịt của Tổ quốc. Bảo vệ chủ quyền biển đảo là trách nhiệm và nghĩa vụ thiêng liêng của mỗi người dân Việt Nam.”\nThông qua tác phẩm, nhóm tác giả mong muốn kêu gọi thế hệ trẻ hôm nay thể hiện lòng yêu nước bằng những hành động thiết thực: chăm chỉ học tập, rèn luyện đạo đức, tìm hiểu lịch sử, nâng cao nhận thức và tích cực tuyên truyền bảo vệ chủ quyền biển đảo Việt Nam, góp phần xây dựng Tổ quốc thân yêu!",
    "link": "https://drive.google.com/file/d/1HXYDEO-ig3fbj5Utp-9_JK8bgq9NaqEm/view"
  },
  "10D14": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM BÁO TƯỜNG TẬP THỂ LỚP 10D14\n1. Tên tác phẩm: Báo tường chào mừng 22-12\n2. Chủ đề: Người lái đò thầm lặng (Chào mừng kỷ niệm Ngày thành lập Quân đội Nhân dân Việt Nam 22/12)\n3. Ý tưởng: Tháng Mười Hai về mang theo niềm tự hào hướng tới Ngày thành lập Quân đội Nhân dân Việt Nam 22/12. Dưới mái trường Cao đẳng Nghề số 1 thân yêu, học sinh lớp 10D14 không chỉ được học chữ, học nghề mà còn được rèn giũa bản lĩnh và tác phong của người lính Cụ Hồ. Xuất phát từ lòng biết ơn sâu sắc đó, tập thể lớp đã lên ý tưởng thiết kế tờ báo tường nhằm tri ân những người thầy, người cô mang màu xanh áo lính – những người đã tận tâm \"cầm tay chỉ việc\", truyền lửa đam mê và chắp cánh cho tay nghề của học viên thêm vững vàng.\nBố cục tờ báo được sắp xếp cân đối, kết hợp hài hòa giữa nét nghiêm trang, kỷ luật của môi trường quân đội và sức trẻ học đường:\n• Phần đầu báo: Nổi bật với dòng chữ \"CAO ĐẲNG NGHỀ SỐ 1\" cùng logo nhà trường, được tô điểm bởi hình ảnh hoa sen thanh cao và thân tre kiên cường, biểu trưng cho cốt cách cao đẹp của người thầy, người lính.\n• Trung tâm tờ báo: Hình ảnh hai bạn học sinh (nam và nữ) đứng trang nghiêm dưới lá cờ Tổ quốc đỏ thắm, thể hiện niềm tự hào dân tộc và tinh thần tiếp bước truyền thống cha anh.\n• Phần chân báo: Khung cảnh núi non hùng vĩ, hàng cây xanh tươi cùng logo trường tạo thế đứng vững chãi, gửi gắm niềm tin vào sự trưởng thành của thế hệ học viên hôm nay.\n4. Ý nghĩa, thông điệp\n• Ý nghĩa: Tờ báo tường là món quà tinh thần chân thành nhất của tập thể lớp 10D14 gửi tới các thầy cô giáo – những người lính tận tụy trên mặt trận giáo dục. Từ trên bục giảng đến từng giờ thực hành nơi xưởng trường, thầy cô luôn giữ trọn tác phong kỷ luật thép của người lính Cụ Hồ hòa quyện cùng sự tận tâm, dịu dàng của nhà giáo. Sự bao dung và tận tụy ấy chính là hành trang quý giá nhất để học viên tự tin bước vào đời. • Thông điệp: Tiếp nối truyền thống anh hùng của quân đội và nhà trường, tập thể lớp 10D14 xin hứa sẽ không ngừng nỗ lực học tập, rèn đức luyện tài, vững tay nghề, rèn giũa ý chí kiên cường, nếp sống chuẩn mực và lòng yêu lao động để trở thành những học viên \"vừa hồng, vừa chuyên\". Nhân dịp 22/12, lớp kính chúc quý thầy cô luôn dồi dào sức khỏe, vững tay lái và giữ vững ngọn lửa nhiệt huyết để tiếp tục dìu dắt thêm nhiều thế hệ học viên trưởng thành.\n5. Chất liệu và các chuyên mục\n• Chất liệu: Tác phẩm được thực hiện hoàn toàn thủ công bằng tay trên khổ giấy lớn. Tập thể lớp sử dụng màu sáp, bút dạ màu và bút chì để vẽ trực tiếp các họa tiết biểu tượng (hoa sen, thân tre, lá cờ, núi non, hoa lá trang trí...); kết hợp kỹ thuật cắt dán nổi 3D cho hình ảnh đôi chim bồ câu trắng mang thông điệp hòa bình cùng các khung bài viết trên giấy kẻ ngang, tạo chiều sâu sinh động và gần gũi.\n• Các chuyên mục (gồm 6 chuyên mục chính):\n1. Lời ngỏ: Giới thiệu chủ đề \"Người lái đò thầm lặng\", nêu bật niềm tự hào khi được học tập và rèn luyện tác phong người lính Cụ Hồ dưới mái trường Cao đẳng Nghề số 1.\n2. Xã luận: Ca ngợi truyền thống vẻ vang của Quân đội Nhân dân Việt Nam 22/12, tôn vinh sự kết hợp giữa kỷ luật thép và lòng tận tụy của thầy cô nơi xưởng thực hành, đồng thời khẳng định quyết tâm phấn đấu của lớp 10D14.\n3. Lời tri ân: Những dòng tâm sự mộc mạc gửi tới \"những người lính tận tụy trên mặt trận giáo dục\", bày tỏ lòng biết ơn trước sự kiên nhẫn chỉ bảo từng thao tác nghề của thầy cô.\n4. Thơ: Những vần thơ giản dị, sâu lắng viết về trái tim người lính, tình yêu Tổ quốc và tình cảm thầy trò.\n5. Góc đố vui (Câu hỏi tìm hiểu): Các câu hỏi nhỏ giúp các bạn học sinh cùng giao lưu, ôn lại kiến thức lịch sử về ngày thành lập Quân đội Nhân dân Việt Nam 22/12.\n6. Ca dao: Sưu tầm những câu ca dao truyền thống giàu ý nghĩa (\"Muốn sang thì bắc cầu kiều...\", \"Cơm cha áo mẹ, chữ thầy...\", \"Tôn sư trọng đạo từ xưa...\"), nhắc nhở mỗi học viên luôn khắc ghi công ơn dạy dỗ của thầy cô và đạo lý uống nước nhớ nguồn.\n7. Thơ: Nổi bật với bài thơ \"Trái tim người lính\", ngợi ca tấm lòng sắt son với Tổ quốc, tình yêu thương nhân dân sâu nặng và sự hy sinh thầm lặng vì bình yên đất nước của người chiến sĩ Bộ đội Cụ Hồ.\nDanh sách học sinh thực hiện: Tác phẩm là kết quả chung sức, đồng lòng của toàn thể học sinh lớp 10D14.",
    "link": "https://drive.google.com/file/d/1GwCsSi8utrT_aaGuFIABSdH_jrSr3Ees/view"
  },
  "10D15": {
    "text": "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\nLỚP 10D15\nCỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập - Tự do - Hạnh phúc\nBẢN THUYẾT MINH TÁC PHẨM\nHình thức dự thi: Tranh vẽ\n1. Tên tác phẩm: “TỰ HÀO QUÂN ĐỘI NHÂN DÂN VIỆT NAM”\n2. Chủ đề\nChào mừng kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944) và\nNgày hội Quốc phòng toàn dân (22/12/1989).\n3. Ý tưởng\nTác phẩm lấy hình chữ S của bản đồ Tổ quốc làm bố cục chính. Phía trên là cột cờ nơi\nđịa đầu Tổ quốc, người chiến sĩ bên đồng bào các dân tộc, các cụ già và em nhỏ. Trung\ntâm là hình ảnh người lính ba quân chủng Phòng không - Không quân, Lục quân, Hải\nquân với ánh mắt hướng về phía trước. Xen giữa là cảnh bộ đội gần gũi thiếu nhi, hỗ trợ\nnhân dân trong lúc khó khăn. Cuối bản đồ là chiến sĩ hải quân canh giữ biển đảo. Nền\ntrời đỏ cam, mây vàng tượng trưng cho màu cờ Tổ quốc và niềm tin vào tương lai.\n4. Ý nghĩa, thông điệp\nTác phẩm thể hiện niềm tự hào về truyền thống vẻ vang của Quân đội nhân dân Việt\nNam, hình ảnh “Bộ đội Cụ Hồ” luôn sẵn sàng bảo vệ vững chắc chủ quyền từ biên\ncương đến biển đảo và luôn gắn bó máu thịt với nhân dân. Thông điệp gửi gắm: “Quân\nvới dân một ý chí”, thế hệ trẻ hôm nay biết ơn, tiếp bước cha anh, chung tay xây dựng\nnền quốc phòng toàn dân vững mạnh.\n5. Chất liệu\nMàu nước kết hợp bút chì màu trên giấy vẽ.\n6. Học sinh thực hiện\nSTT\nHọ và tên\nLớp\n1\nMai Văn Thiện Hợp\n10D15\n7. Giáo viên chủ nhiệm: Ngô Thị Hải Yến\nThái Nguyên, ngày ..... tháng 12 năm 2026\nGIÁO VIÊN CHỦ NHIỆM\nHỌC SINH THỰC HIỆN\nNgô Thị Hải Yến\nMai Văn Thiện Hợp",
    "link": "https://drive.google.com/file/d/1Dmvtks2DkK_KHOeR39QEegtYGvrRcbW5/view"
  },
  "10D16": {
    "text": "SÁNG MÃI PHẨM CHẤT\nBỘ ĐỘI CỤ HỒ\n\nI. CHỦ ĐỀ\n-Hình tượng Bộ Đội Cụ Hồ qua các thời kỳ - từ Đội Tuyên Truyền Giải Phóng\nQuân cho đến Quân Đội Nhân Dân Việt Nam hiện nay\nII. Ý TƯỞNG\n-Khởi nguồn từ những rung cảm của trái tim là tự hào về truyền\nthống lịch sử vẻ vang của dân tộc ,tập thể lớp 10A16 đã thực hiện\nbức tranh như một dòng chảy ký ức hành trình hơn 80 năm xây\ndựng , chiến đấu và giữ gìn của Quân Đội Nhân Dân Việt Nam\n2a, bố cục\nMở đầu:\n-Hình ảnh chiến sĩ trong trang phục\ngiản dị của Đội Tuyên Truyền Giải\nPhóng Quân\n- Đại diện cho thời kỳ kháng chiến gian\nnan, gian khó và tinh thần “ Quyết tử\nCho Tổ Quốc Quyết Sinh ’’\nGiai đoạn giữa:\n-Người chiến sĩ lục quân cầm vững tay súng -đại diện cho thế hệ bộ đội\nbảo vệ lãnh thổ , hải đảo và xây dựng đất nước thể hiện tinh thần cảnh\ngiác và sẵn sàng chiến đấu hay “ Vì Nhân Dân Quên Mình , Vì Nhân Dân\nHy Sinh’’\nTiếp bước hôm nay:\n-Hình ảnh sĩ quan Quân Đội Nhân Dân Việt Nam mặc quân phục\nthường dùng K-08 - đại diện cho lực lượng quân đội cách mạng ,\ntinh nhuệ , từng bước tiến đến tương lai hiện đại và an toàn trong\nthời bình, thời đại mới “ Từ Nhân Dân Mà Ra, Vì Nhân Dân Mà\nChiến Đấu’’\nIII. CHẤT LIỆU VÀ KỸ THUẬT:\nKích Thước:\n-A1 tiêu chuẩn ,đảm bảo tỷ lệ cân đối và góc nhìn khách quan\n\n-Nhóm chọn màu gouache vì độ bám màu tốt , sắc độ , giúp\nthể hiện rõ nét sự tương phản giữa gam màu ấm của ký ức lịch\nsử và gam màu tươi sáng mạnh mẽ của thời đại mới\nKỹ Thuật :\n-Kỹ thuật vẽ mảng khối kết hợp nhấn nhá sáng -tối để làm nổi bật\nthần thái kiên định ,gần gũi trên gương mặt người lính qua từng\ngiai đoạn\nIV. Ý NGHĨA VÀ THÔNG ĐIỆP\nÝ Nghĩa :\nLời tri ân chân thành gửi tới các thế hệ cán bộ ,chiến sĩ đã cống hiến vì\nnền hòa bình hôm nay .Đồng thời khắc họa vẻ đẹp xuyên thời gian\nđược hiện hữu của phẩm chất “Bộ Đội Cụ Hồ ’’\nThông Điệp:\n‘Truyền thống anh hùng - tiếp bước tương lai . Thế hệ trẻ nguyện\nkhông ngừng học tập , rèn đức , luyện tài để xứng đáng với sự hy\nsinh của cha anh ’\nGVCN:Trần Linh Trang\n-Tập thể lớp 10A16·\nChất Liệu:\n-Màu gouache",
    "link": "https://drive.google.com/file/d/1jm0KEeZRDtoJ3u3VWU5m8VuFy_jSwu68/view"
  },
  "10D17": {
    "text": "BÀI THUYẾT MINH TÁC PHẨM\nTỪ LỜI NGƯỜI ĐẾN BƯỚC CHÂN NGƯỜI LÍNH\nTẬP THỂ LỚP 10D17 – TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\nGVCN: Lý Thị Ánh\nKính thưa quý thầy cô giáo cùng toàn thể các bạn!\nCó những lời nói đã trở thành ánh sáng soi đường cho cả một dân tộc. Có những bước chân đã viết\nnên lịch sử bằng lòng yêu nước, ý chí kiên cường và sự hy sinh cao cả. Đó chính là hình ảnh Chủ\ntịch Hồ Chí Minh kính yêu và những người chiến sĩ Quân đội nhân dân Việt Nam. Với niềm tự\nhào và lòng biết ơn sâu sắc, chúng em xin giới thiệu tác phẩm hội họa mang chủ đề “Từ lời Người\nđến bước chân người lính”, nhân dịp kỷ niệm ngày thành lập Quân đội nhân dân Việt Nam 22/12.\nTrung tâm phía trên bức tranh là chân dung Chủ tịch Hồ Chí Minh – vị lãnh tụ kính yêu của dân\ntộc Việt Nam. Hình ảnh Bác được đặt bên cạnh bản đồ Tổ quốc, nổi bật trong ánh sáng vàng ấm\náp. Đây là biểu tượng cho tư tưởng, tình yêu thương và niềm tin mà Người đã dành cho đất nước,\ncho nhân dân và các thế hệ chiến sĩ. Từ lời dạy của Bác, biết bao thế hệ thanh niên Việt Nam đã\nlên đường chiến đấu, sẵn sàng hiến dâng tuổi xuân để bảo vệ độc lập, tự do của Tổ quốc.\nHình ảnh chim bồ câu trắng tung cánh trên nền trời xanh tượng trưng cho khát vọng hòa bình, độc\nlập và tự do. Những bông hoa sen hồng khoe sắc giữa màu xanh của lá gợi lên vẻ đẹp thanh cao,\ngiản dị của con người Việt Nam, đồng thời thể hiện lòng biết ơn và sự tôn kính đối với Bác Hồ.\nPháo hoa rực sáng trên bầu trời như lời chúc mừng, niềm vui và niềm tự hào của dân tộc trong\nngày hội lớn 22/12.\nNổi bật ở phần giữa bức tranh là dòng chữ “22-12 – Kỉ niệm ngày thành lập Quân đội nhân dân\nViệt Nam”. Đây không chỉ là dấu mốc lịch sử đáng nhớ mà còn là dịp để mỗi người dân Việt Nam\ncùng nhìn lại truyền thống vẻ vang của quân đội ta – một đội quân từ nhân dân mà ra, vì nhân dân\nmà chiến đấu, luôn trung thành với Tổ quốc và nhân dân.\nỞ phía dưới bức tranh là hình ảnh những người lính và các em nhỏ. Hình ảnh ấy thể hiện sự gắn\nbó giữa quân đội với nhân dân, giữa những người đang ngày đêm bảo vệ bình yên đất nước với\nthế hệ tương lai. Những người lính hôm nay tiếp bước cha anh, không chỉ chắc tay súng bảo vệ\nchủ quyền lãnh thổ mà còn tích cực giúp đỡ nhân dân, phòng chống thiên tai, cứu hộ cứu nạn và\nxây dựng quê hương ngày càng giàu đẹp.\nThông qua tác phẩm, chúng em muốn gửi gắm một thông điệp sâu sắc: Từ lời dạy thiêng liêng\ncủa Bác Hồ đã hình thành nên những thế hệ người lính Việt Nam anh dũng, kiên cường, sẵn\nsàng hy sinh vì độc lập, tự do và hạnh phúc của nhân dân. Hòa bình hôm nay được đánh đổi\nbằng biết bao mồ hôi, nước mắt và xương máu của các thế hệ cha anh.\n\nLà những học sinh đang ngồi trên ghế nhà trường, chúng em tự nhắc nhở bản thân phải biết trân\ntrọng lịch sử, biết ơn các thế hệ đi trước, chăm chỉ học tập, rèn luyện đạo đức, nuôi dưỡng lòng\nyêu nước và có trách nhiệm với quê hương, đất nước.\nCuối cùng, chúng em xin kính chúc quý thầy cô giáo mạnh khỏe, hạnh phúc. Chúc các chú bộ đội\nluôn vững vàng tay súng, hoàn thành xuất sắc mọi nhiệm vụ được giao.\nChúng em xin trân trọng cảm ơn!",
    "link": "https://drive.google.com/file/d/1wgVpYzcJctlLgm5oUSEAsat3gTGEaEe1/view"
  },
  "11B1": {
    "text": "BÀI THUYẾT TRÌNH Ý TƯỞNG TÁC PHẨM\n1. Tên tác phẩm: “Tự hào Bộ đội Cụ Hồ – Vững bước dưới cờ Tổ quốc”\nKính thưa quý thầy cô cùng toàn thể ban giám khảo!\nHôm nay, tập thể lớp 11B1 xin giới thiệu tác phẩm tranh với chủ đề “Người lính Việt Nam – Vững bước dưới lá cờ Tổ quốc”. Đây là tác phẩm được chúng em thực hiện với tất cả tình cảm, lòng biết ơn và niềm tự hào dành cho những người chiến sĩ Quân đội nhân dân Việt Nam.\n2. Ý tưởng sáng tạo\nHướng tới kỷ niệm 82 năm Ngày thành lập Quân đội Nhân dân Việt nam (22/12/1944 – 22/12/2026) Tập thể lớp 11B1 đã lên ý tưởng thực hiện bức tranh với mong muốn tái hiện hình ảnh người chiến sĩ Quân đội Nhân dân Việt Nam một cách chân thực, gần gũi và đầy tự hào. Bố cục tranh được xây dựng hài hòa giữa hai mảng không gian: một bên là vẻ đẹp oai phong, kiên cường của người lính trẻ trên tuyến đầu bảo vệ Tổ quốc; một bên là sự ấm áp, nghĩa tình quân dân thắm thiết nơi hậu phương yên bình.\n3. Ý nghĩa của tác phẩm\nTừng đường nét và màu sắc trong bức tranh đều mang những tầng ý nghĩa sâu sắc:\nChân dung anh Bộ đội Cụ Hồ với ánh mắt kiên định, ngước nhìn lên lá cờ đỏ sao vàng tung bay phấp phới thể hiện ý chí sắt đá, lòng trung thành tuyệt đối với Đảng, với Tổ quốc và Nhân dân.\nKhung cảnh thiên nhiên và chim bồ câu: Những dãy núi trùng điệp, con đường uốn lượn cùng đàn chim bồ câu trắng chao liệng trên bầu trời xanh là biểu tượng cho khát vọng hòa bình, độc lập và sự bình yên của non sông đất nước hôm nay.\nGóc phải phía dưới: Khoảnh khắc người chiến sĩ ân cần trao món quà nghĩa tình cho bà cụ tóc bạc phơ bên mái nhà tranh giản dị khắc họa rõ nét phẩm chất cao đẹp của quân đội ta: \"Từ nhân dân mà ra, vì nhân dân phục vụ\".\nĐóa hoa sen hồng: Nở rộ rực rỡ ở góc trái như lời tôn vinh vẻ đẹp thanh cao, tâm hồn trong sáng và bản lĩnh kiên cường của người lính Việt Nam qua bao thế hệ.\n4. Thông điệp gửi gắm\nQua tác phẩm, tập thể lớp 11B1 muốn gửi gắm thông điệp tri ân sâu sắc đến các thế hệ cha anh đã cống hiến, hy sinh vì nền độc lập, tự do của dân tộc.\nHòa bình hôm nay được đánh đổi bằng biết bao mồ hôi, công sức và sự hy sinh.Đồng thời bức tranh cũng khẳng định sức mạnh của tình đoàn kết quân – dân bền chặt và nhắc nhở thế hệ trẻ hôm nay luôn ghi nhớ truyền thống hào hùng : “Một hành trình – Một niềm tin - Một đất nước Vì vậy, lớp trẻ chúng em cần biết trân trọng lịch sử, biết ơn những người lính và có trách nhiệm xây dựng, bảo vệ quê hương, đất nước.”\nChúng em hiểu rằng, lòng yêu nước không chỉ thể hiện qua những lời nói lớn lao mà còn bắt đầu từ những hành động nhỏ bé hằng ngày: chăm chỉ học tập, sống có trách nhiệm, đoàn kết, yêu thương mọi người và không ngừng nỗ lực để trở thành những công dân có ích cho xã hội.\n5. Chất liệu thực hiện\nTác phẩm được thực hiện trên nền giấy vẽ A1, sử dụng các chất liệu: màu sáp, màu nước và bút màu để tạo nên những hình ảnh sinh động, tươi sáng.\nChúng em lựa chọn gam màu chủ đạo là xanh lá cây, xanh da trời và đỏ. Màu xanh tượng trưng cho sức sống, thiên nhiên và màu áo người lính; màu đỏ thể hiện nhiệt huyết, lòng yêu nước và niềm tự hào dân tộc; màu trắng của cánh chim bồ câu tượng trưng cho khát vọng hòa bình.\nMỗi nét vẽ, mỗi mảng màu đều chứa đựng tình cảm và sự trân trọng mà chúng em muốn dành cho những người chiến sĩ Quân đội nhân dân Việt Nam.\n6. Tập thể thực hiện\nTác phẩm là thành quả sáng tạo và sự chung tay đóng góp của tập thể lớp 11B1.\nGiáo viên chủ nhiệm: Cô Trần Kim Thi\nMỗi thành viên đều mang đến những ý tưởng, sự nhiệt tình và tinh thần đoàn kết để cùng nhau hoàn thiện bức tranh. Đối với chúng em, đây không chỉ là một hoạt động nghệ thuật mà còn là dịp để tìm hiểu lịch sử, bày tỏ lòng biết ơn và nuôi dưỡng tình yêu quê hương, đất nước.\n7. Lời kết\nLà những học sinh đang học tập và rèn luyện dưới mái trường mang màu áo lính – Trường Cao đẳng nghề số 1 - Bộ Quốc phòng, tập thể lớp 11B1 luôn ý thức được niềm vinh dự và trách nhiệm của bản thân. Bức tranh không chỉ là món quà tinh thần chào mừng ngày lễ lớn 22/12, mà còn là lời hứa của tuổi trẻ 11B1: quyết tâm ra sức học tập, rèn luyện tay nghề và đạo đức để xứng đáng với truyền thống vẻ vang của Quân đội Nhân dân Việt Nam anh hùng.\nChúng em xin trân trọng cảm ơn!",
    "link": "https://drive.google.com/file/d/1ejJVMUsem38m2kPLkuDa0BDdtaIqyiF0/view"
  },
  "11B2": {
    "text": "BÀI THUYẾT TRÌNH Ý TƯỞNG TÁC PHẨM • LỚP 11B2\nTỔ QUỐC TRONG TIM – TỰ HÀO BIÊN CƯƠNG, HẢI\nĐẢO\nChào mừng kỷ niệm Ngày thành lập Quân đội Nhân dân Việt Nam 22/12\n1. TÊN Ý TƯỞNG\n“Tổ quốc trong tim – Tự hào biên cương, hải đảo”.\n2. Ý TƯỞNG SÁNG TẠO\nTác phẩm được xây dựng với bố cục hài hòa, lấy hình ảnh trung tâm là người chiến sĩ Quân đội\nnhân dân Việt Nam trong tư thế giơ tay chào điều lệnh đầy trang nghiêm, tự hào và rạng rỡ.\nPhía sau lưng người chiến sĩ là lá cờ đỏ sao vàng tung bay phấp phới trên nền trời trong xanh,\ntượng trưng cho độc lập, chủ quyền thiêng liêng và sức mạnh bất diệt của dân tộc Việt Nam.\nBên cạnh hình tượng người lính là bản đồ hình chữ S của đất nước Việt Nam trọn vẹn, nối liền dải\nđất liền thân yêu với hai quần đảo Hoàng Sa và Trường Sa thân thuộc giữa biển khơi. Các chi tiết\nđường nét đứt kết hợp mảng màu tươi sáng tạo nên cảm giác vừa gần gũi, sinh động, vừa khẳng\nđịnh sự gắn kết máu thịt không thể tách rời giữa đất liền và biển đảo.\nTổng thể bức tranh hướng đến một chủ đề xuyên suốt: Hình ảnh Tổ quốc vẹn toàn luôn nằm trong\ntrái tim mỗi người con đất Việt, và người chiến sĩ chính là lá chắn vững chắc bảo vệ từng tấc đất,\nvùng trời, vùng biển thiêng liêng của quê hương.\n3. Ý NGHĨA CỦA TÁC PHẨM\nTác phẩm không chỉ tôn vinh vẻ đẹp kiên trung, lạc quan của người lính Cụ Hồ mà còn khẳng định\nmạnh mẽ chủ quyền biên cương, hải đảo của Việt Nam.\nHình ảnh người chiến sĩ giơ tay chào bên lá cờ Tổ quốc thể hiện lòng trung thành tuyệt đối, sự sẵn\nsàng cống hiến tuổi xuân để giữ gìn sự bình yên cho nhân dân.\nHình ảnh bản đồ Việt Nam cùng quần đảo Hoàng Sa, Trường Sa nhắc nhở mỗi chúng ta về sự toàn\nvẹn lãnh thổ mà bao thế hệ cha ông đã đổ xương máu để gìn giữ và trao truyền lại cho hôm nay.\nQua đó, tác phẩm khơi dậy niềm tự hào dân tộc, tình yêu quê hương đất nước sâu sắc và ý thức\ntrách nhiệm của thế hệ trẻ đối với sự nghiệp xây dựng, bảo vệ chủ quyền biển đảo Tổ quốc.\nBài thuyết trình ý tưởng tác phẩm • Lớp 11B2\nPage 1 of 2\n\n4. THÔNG ĐIỆP GỬI GẮM\n“Tổ quốc không chỉ là dải đất liền hình chữ S, mà còn là từng ngọn sóng, từng hòn đảo\nnơi đầu sóng ngọn gió. Hoàng Sa, Trường Sa mãi mãi là máu thịt của Việt Nam”.\nTác phẩm muốn nhắn gửi đến thế hệ trẻ hãy luôn khắc ghi trong tim hình bóng quê hương, biết ơn\nsự hy sinh thầm lặng của những người lính đang ngày đêm canh giữ biên cương, hải đảo.\nMỗi học sinh hôm nay cần biến tình yêu Tổ quốc thành hành động thiết thực: chăm chỉ học tập, rèn\nluyện đạo đức, tìm hiểu lịch sử - địa lý nước nhà và tích cực tham gia các hoạt động hướng về biển\nđảo quê hương.\n5. CHẤT LIỆU THỰC HIỆN\nGiấy vẽ khổ A1 (hoặc khổ giấy theo quy định).\nMàu vẽ (màu nước/màu sáp/màu dạ) để thể hiện các mảng màu tươi sáng, nổi bật sắc đỏ cờ Tổ\nquốc và màu xanh áo lính, biển trời.\nBút chì dùng để phác thảo hình tượng nhân vật, bản đồ và các chi tiết.\nBút đi nét, cọ vẽ và các dụng cụ hỗ trợ hoàn thiện tác phẩm.\n6. DANH SÁCH HỌC SINH THỰC HIỆN\nSTT\nHọ và tên\nVai trò\n01\nNguyễn Phương Thảo\nHọc sinh thực hiện – Lớp 11B2\n02\nNông Huyền Trang\nHọc sinh thực hiện – Lớp 11B2\nGiáo viên chủ nhiệm: Nguyễn Thị Thu Hà\nGiáo viên hướng dẫn\n7. LỜI KẾT\nThông qua tác phẩm, chúng em muốn bày tỏ lòng biết ơn sâu sắc và niềm tự hào vô bờ bến đối với\ncác chiến sĩ Quân đội nhân dân Việt Nam – những người đang ngày đêm chắc tay súng bảo vệ bình\nyên cho Tổ quốc từ đất liền đến hải đảo xa xôi.\nChúng em hiểu rằng, được sống, học tập dưới bầu trời hòa bình hôm nay là nhờ công lao to lớn của\ncác thế hệ cha anh và sự hy sinh thầm lặng của người lính. Vì vậy, thế hệ trẻ chúng em xin hứa sẽ\nkhông ngừng nỗ lực học tập, rèn luyện để xứng đáng là những chủ nhân tương lai của đất nước,\ngóp phần xây dựng Việt Nam ngày càng giàu mạnh, văn minh.\nDù ở bất cứ nơi đâu, trong tim mỗi người Việt Nam luôn trọn vẹn hai tiếng “Tổ quốc” thiêng liêng!\nChúng em xin trân trọng cảm ơn!\nBài thuyết trình ý tưởng tác phẩm • Lớp 11B2\nPage 2 of 2",
    "link": "https://drive.google.com/file/d/1fFG8NY6ZYV6Bp8vMAanwPJVyMITPNo9T/view"
  },
  "11B4": {
    "text": "THUYẾT MINH TÁC PHẨM DỰ THI\nSắc màu áo lính – Sáng mãi niềm tin\n1. Chủ đề\nTác phẩm hướng đến chủ đề ca ngợi hình ảnh người chiến sĩ Quân đội nhân dân\nViệt Nam, thể hiện lòng biết ơn, niềm tự hào đối với các thế hệ cán bộ, chiến sĩ đã hy\nsinh, cống hiến vì độc lập, tự do và bình yên của Tổ quốc. Qua đó, chào mừng kỷ niệm\nNgày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026).\n2. Ý tưởng\nBức tranh lấy hình ảnh ba người chiến sĩ thuộc các lực lượng khác nhau của Quân\nđội nhân dân Việt Nam làm trung tâm, tượng trưng cho tinh thần đoàn kết, thống nhất và\nsức mạnh của quân đội. Phía sau là lá cờ đỏ sao vàng tung bay kiêu hãnh, cùng hình ảnh\nchim bồ câu trắng tượng trưng cho khát vọng hòa bình. Hình ảnh xe tăng và cột mốc chủ\nquyền thể hiện nhiệm vụ bảo vệ vững chắc lãnh thổ đất nước. Phía dưới, những bông hoa\nhướng dương vàng rực rỡ tượng trưng cho niềm tin, hy vọng và lòng biết ơn của thế hệ\ntrẻ đối với các thế hệ cha anh.\n3. Ý nghĩa\nTác phẩm khắc họa vẻ đẹp của người lính Việt Nam trong sự nghiệp xây dựng và\nbảo vệ Tổ quốc. Mỗi màu áo mang một nhiệm vụ riêng nhưng đều chung một lý tưởng,\nmột tình yêu quê hương và tinh thần sẵn sàng cống hiến. Bức tranh đồng thời thể hiện\nkhát vọng về một đất nước hòa bình, độc lập, phát triển và nhắc nhở thế hệ trẻ luôn trân\ntrọng những giá trị mà cha ông đã gìn giữ, vun đắp.\n4. Thông điệp\n“Dù trong bất cứ màu áo nào, người chiến sĩ Quân đội nhân dân Việt Nam vẫn\nluôn mang trong mình một trái tim yêu nước, một ý chí kiên cường và niềm tin son sắt\nvới Tổ quốc. Thế hệ trẻ hôm nay quyết tâm học tập, rèn luyện, tiếp bước cha anh, góp\nphần xây dựng và bảo vệ Tổ quốc Việt Nam thân yêu.”\n5. Chất liệu thực hiện\nGiấy vẽ A1, bút chì, bút viền, màu vẽ nước và các dụng cụ phục vụ quá trình phác\nhọa, tô màu, hoàn thiện tác phẩm.\n6. Danh sách học sinh thực hiện\n- Hoàng Bảo Yến Nhi\n- Lê Bình Nguyên Ánh\n- Nguyễn Ngọc Bích\n- Lý Như Ý\n- Phan Khánh Linh\n7. Giáo viên chủ nhiệm lớp : Bế Tuấn Anh",
    "link": "https://drive.google.com/file/d/17m9Rk-9nUCpiKZnbRAap4Dq03SVvfr1V/view"
  },
  "11B6": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM\nBẢN THUYẾT MINH TÁC PHẨM\nSẮC XANH NGƯỜI LÍNH – NIỀM TỰ HÀO VIỆT NAM\n1. Chủ đề\nTác phẩm hướng đến chủ đề ca ngợi hình ảnh Bộ đội Cụ Hồ, thể hiện lòng biết ơn đối với\nBác Hồ và các thế hệ chiến sĩ đã hy sinh, cống hiến vì độc lập, tự do và bình yên của Tổ\nquốc.\n2. Ý tưởng\nBức tranh lấy hình ảnh Bác Hồ và hai chú bộ đội làm trung tâm. Phía sau là lá cờ đỏ sao\nvàng tượng trưng cho Tổ quốc; chim bồ câu thể hiện khát vọng hòa bình; hoa sen tượng\ntrưng cho vẻ đẹp thanh cao của dân tộc Việt Nam. Hình ảnh núi non và đài tưởng niệm góp\nphần tạo nên không gian quê hương giàu truyền thống.\n3. Ý nghĩa\nTác phẩm thể hiện tình yêu quê hương, đất nước và sự trân trọng đối với những người lính\nđang ngày đêm bảo vệ chủ quyền, bình yên cho nhân dân. Qua đó, nhắc nhở thế hệ trẻ\nbiết ơn quá khứ, tự hào về truyền thống dân tộc và tiếp nối những phẩm chất tốt đẹp của\nngười lính Cụ Hồ.\n4. Thông điệp\n“Tuổi trẻ hôm nay tự hào truyền thống Bộ đội Cụ Hồ, quyết tâm học tập, rèn luyện và cống\nhiến để xây dựng, bảo vệ Tổ quốc Việt Nam ngày càng giàu đẹp, hòa bình.”\n5. Chất liệu thực hiện\nGiấy vẽ khổ A1, bút chì, bút viền, sáp màu và các dụng cụ tô màu.\n6. Danh sách học sinh thực hiện\n1. Hoàng Công Quảng\n2. Nguyễn Ngọc An\n3. Toàn Lê Nhật Huy\n4. Lê Mạnh Cường\n5. Phùng Phi Hoàng\n6. Nguyễn Văn Sang\n7. Giáo viên chủ nhiệm: Lê Trần Thảo Nguyên",
    "link": "https://drive.google.com/file/d/1cA64oev5zxBGucKf6n9oDnm5tB6wdJ-x/view"
  },
  "11B7": {
    "text": "PHIẾU GIỚI THIỆU TÁC PHẨM\nChào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026)\n\n★ Tên tác phẩm: Tranh vẽ “DẤU CHÂN QUÂN HÀNH” (Chủ đề: Hình tượng người lính Bộ đội Cụ Hồ qua các thời kì)\n★ Đơn vị thực hiện: Chi đoàn 11B7 – Trung tâm GD & ĐT Văn hóa (GVCN: Nguyễn Vũ Thùy Linh)\n\n★ Ý tưởng sáng tác & Ý nghĩa tác phẩm:\nBức tranh “Dấu chân quân hành” là một tác phẩm hội họa đầy tâm huyết, khắc họa sinh động, thiêng liêng hành trình vĩ đại của hình tượng người lính Bộ đội Cụ Hồ suốt các thời kỳ lịch sử.\nXuyên suốt tác phẩm là dòng chảy thời gian của những “dấu chân quân hành” không mỏi:\n- Trong các cuộc kháng chiến cứu nước: Hình ảnh những người chiến sĩ kiên cường, quả cảm từ người lính mũ nan, nón cối xông pha lửa đạn, sẵn sàng hy sinh xương máu, tuổi thanh xuân để giữ vững từng tấc đất thiêng liêng hình chữ S, giành lại độc lập, tự do cho dân tộc.\n- Giữa thời bình hôm nay: Tiếp nối truyền thống hào hùng, người lính can trường hiện diện trên mọi mặt trận: từ người chiến sĩ hải quân kiên trung nơi đầu sóng ngọn gió bảo vệ vùng biển đảo Hoàng Sa, Trường Sa, đến người lính trên thao trường nắng gió, người lính thợ trong nhà xưởng quốc phòng, và đặc biệt là hình ảnh “màu xanh áo lính” trong học đường – những người bộ đội làm giáo viên, cùng màu áo xanh đặc trưng của học sinh, học viên Trường Cao đẳng nghề số 1 vừa học văn hóa vừa rèn luyện tay nghề, kỷ luật quân đội. Dù ở thời kỳ nào, tinh thần thép, ý chí sắt đá và lòng trung thành vì nhân dân phục vụ vẫn luôn vẹn nguyên, kiên định.\nBố cục bức tranh kết hợp hài hòa chân dung các thế hệ chiến sĩ, dải đất hình chữ S, cánh chim hòa bình và huy hiệu Quân đội nhân dân Việt Nam quang vinh, thể hiện hành trình tiếp nối bền bỉ qua các thế hệ.\n\n★ Thông điệp gửi gắm:\nTác phẩm là tiếng lòng tri ân sâu sắc gửi tới các thế hệ cha anh, đồng thời gửi gắm thông điệp ý nghĩa đến học sinh, học viên Trường Cao đẳng nghề số 1 – Bộ Quốc phòng và thế hệ trẻ ngày nay:\nHãy trân quý nền hòa bình hôm nay, ra sức thi đua học tập, rèn đức luyện tài theo phương châm “Thực học – Thực hành – Kỷ luật – Hiệu quả – Phụng sự Tổ quốc”. Nuôi dưỡng lý tưởng cách mạng, vững vàng tay nghề, sẵn sàng cống hiến sức trẻ và tiếp bước những “dấu chân quân hành” để xây dựng và bảo vệ vững chắc Tổ quốc Việt Nam xã hội chủ nghĩa.\nThiết thực lập thành tích chào mừng kỷ niệm 82 năm Ngày thành lập QĐNDVN và 37 năm Ngày hội Quốc phòng toàn dân (22/12/1944 – 22/12/2026).",
    "link": "https://drive.google.com/file/d/13dwo5V6ZB5lOI2kI_ZZPwXcyWkyyS5Hy/view"
  },
  "11B8": {
    "text": "BÀI THUYẾT MINH Ý TƯỞNG TÁC PHẨM:\nNƠI ĐẦU SÓNG – GIỮ TRỌN BÌNH YÊN TỔ QUỐC\nChủ đề chào mừng kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12\nTác giả: Tập thể lớp 11B8Bức tranh “Nơi đầu sóng – Giữ trọn bình yên Tổ quốc” là lời tri ân sâu sắc mà tập thể lớp 11B8 muốn gửi tới các thế hệ cán bộ, chiến sĩ Quân đội nhân dân Việt Nam – những người đã và đang ngày đêm cống hiến, hy sinh để bảo vệ độc lập, chủ quyền và sự bình yên của đất nước.\nNổi bật trong bức tranh là hình ảnh những người lính khoác trên mình màu áo xanh thân thương, hiên ngang đứng trên những ghềnh đá ven biển. Mỗi người một nhiệm vụ, một tư thế khác nhau nhưng tất cả đều toát lên vẻ đẹp của người chiến sĩ cách mạng: dũng cảm, kiên cường, trách nhiệm và luôn sẵn sàng chiến đấu vì Tổ quốc. Người lính cầm ống nhòm quan sát biển xa, người đưa tay chỉ hướng về phía chân trời, người chắc tay súng trong tư thế cảnh giác. Những hình ảnh ấy khắc họa tinh thần cảnh giác, ý chí quyết tâm và trách nhiệm cao cả của người lính nơi tuyến đầu Tổ quốc.\nPhía xa là biển xanh bao la, những cánh chim hải âu tung bay trên nền trời rộng mở và con tàu mang lá cờ đỏ sao vàng đang vững vàng rẽ sóng vươn khơi. Tất cả tạo nên khung cảnh vừa hùng vĩ, vừa thanh bình, thể hiện tình yêu biển đảo quê hương và khát vọng về một đất nước hòa bình, phát triển. Những bông hoa nhỏ bên ghềnh đá càng tô điểm thêm sức sống, tượng trưng cho niềm tin, hy vọng và vẻ đẹp bất diệt của quê hương Việt Nam.\nQua tác phẩm, tập thể lớp 11B8 muốn gửi gắm thông điệp: Bình yên của Tổ quốc hôm nay được đánh đổi bằng biết bao mồ hôi, công sức và cả sự hy sinh thầm lặng của những người lính. Dù nơi biên cương xa xôi hay giữa biển khơi đầy sóng gió, các anh vẫn ngày đêm vững vàng tay súng, chắc lòng tin, bảo vệ từng tấc đất, vùng trời, vùng biển thiêng liêng của Tổ quốc.\nNhân dịp kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, tập thể lớp 11B8 xin gửi lời tri ân sâu sắc và lời chúc tốt đẹp nhất tới các thế hệ cán bộ, chiến sĩ. Chúng em xin hứa sẽ không ngừng học tập, rèn luyện đạo đức, nuôi dưỡng lòng yêu nước và tinh thần trách nhiệm, góp phần xây dựng quê hương, đất nước ngày càng giàu đẹp.\n“Màu áo xanh – Niềm tin của nhân dân.Nơi đầu sóng – Vững vàng giữ bình yên Tổ quốc!”",
    "link": "https://drive.google.com/file/d/15Mctpa4S7hHW_6E_XnaAUd3FHAb5BWKL/view"
  },
  "11B9": {
    "text": "TRÁI TIM MÀU XANH CỦA NGÀY 22/12\nTháng Mười Hai lại về, mang theo những cơn gió heo may se lạnh của những ngày cuối năm và cả sắc nắng vàng hanh hao trải dài trên khắp nẻo đường đất nước. Trong dòng chảy hối hả của thời gian, có một ngày mà mỗi khi nhắc tới, lòng người Việt Nam lại trào dâng niềm xúc động, tự hào và biết ơn sâu sắc – ngày 22 tháng 12, Ngày thành lập Quân đội Nhân dân Việt Nam. Nếu phải chọn một biểu tượng để gói trọn vẻ đẹp của ngày lễ thiêng liêng ấy, đó chắc chắn là hình ảnh \"Trái tim màu xanh\" – trái tim của những người lính Bộ đội Cụ Hồ.\nMàu xanh ấy trước hết là màu xanh của bộ quân phục đã đi vào ký ức của bao thế hệ. Từ những ngày đầu thành lập Đội Việt Nam Tuyên truyền Giải phóng quân tại khu rừng Trần Hưng Đạo năm 1944 với 34 chiến sĩ cùng vũ khí thô sơ, màu xanh áo lính đã trở thành điểm tựa niềm tin cho cả dân tộc. Trải qua hai cuộc kháng chiến trường kỳ chống thực dân Pháp và đế quốc Mỹ, màu xanh ấy hòa lẫn với màu xanh của núi rừng Trường Sơn, của đồng bằng sông Cửu Long, nhuộm thắm mồ hôi, nước mắt và cả máu đào của biết bao anh hùng liệt sĩ. Trong khói lửa đạn bom, trái tim người lính đập chung một nhịp với nhịp thở của Tổ quốc, sẵn sàng gác lại tuổi thanh xuân, gác lại tình riêng để \"quyết tử cho Tổ quốc quyết sinh\".\nBước ra khỏi chiến tranh, khi đất nước đã sạch bóng quân thù, màu xanh áo lính không hề phai nhạt mà tiếp tục tỏa sáng theo một cách rất riêng giữa thời bình. \"Trái tim màu xanh\" hôm nay là trái tim của những chiến sĩ hải quân ngày đêm bám trụ nơi đầu sóng ngọn gió Trường Sa, Hoàng Sa, lấy thân mình làm cột mốc sống khẳng định chủ quyền biển đảo thiêng liêng. Đó là trái tim của những người lính biên phòng lặng lẽ tuần tra nơi biên cương heo hút, sương giá phủ đầy vai áo, vừa giữ vững từng tấc đất biên thùy, vừa làm thầy giáo mang con chữ đến với trẻ em vùng cao, làm người thầy thuốc chăm lo sức khỏe cho đồng bào dân tộc.\nVà có lẽ, chưa bao giờ người dân cảm nhận rõ hơi ấm từ \"trái tim màu xanh\" bằng những lúc thiên tai, dịch bệnh ập đến. Mỗi khi bão lũ tràn qua miền Trung ruột thịt, sạt lở đất vùi lấp bản làng miền núi phía Bắc, hay những ngày cả nước gồng mình chống đại dịch, ở đâu khó khăn nhất, hiểm nguy nhất, ở đó có màu xanh áo lính. Các anh không quản ngại hiểm nguy, lao mình vào dòng nước lũ dữ để cứu dân, nhường cơm sẻ áo, dựng lại từng mái nhà cho bà con sau bão. Những bàn tay chai sạn cầm súng nay lại dịu dàng bế từng em nhỏ, cõng từng cụ già vượt qua vùng nguy hiểm. Giữa gian nan, màu xanh ấy hiện lên như một điểm tựa bình yên, làm ấm lòng biết bao phận người.\nMàu xanh của người lính không chỉ là màu của quân phục, mà còn là màu xanh của sự sống, của hy vọng và hòa bình. Trái tim người lính mang sắc xanh của sự thủy chung son sắt với Đảng, với Nhân dân; mang sự bao dung, nhân hậu và ý chí kiên cường không bao giờ khuất phục trước khó khăn. Đằng sau vẻ ngoài rắn rỏi, kỷ luật thép trên thao trường là một tâm hồn giàu tình cảm, luôn hướng về gia đình, quê hương và đồng bào bằng tất cả sự chân thành.\nKỷ niệm ngày 22/12 không chỉ là dịp để chúng ta ôn lại những trang sử vàng chói lọi của quân đội ta, mà còn là khoảng lặng để mỗi người tự soi chiếu lại mình. Là thế hệ trẻ được sinh ra và lớn lên trong hòa bình, được cắp sách đến trường dưới bầu trời tự do, chúng em hiểu rằng sự bình yên hôm nay không tự nhiên mà có. Đó là thành quả được đánh đổi bằng sự hy sinh thầm lặng của bao thế hệ cha anh đi trước và cả những cống hiến không ngừng nghỉ của các chú bộ đội hôm nay.\n\"Trái tim màu xanh\" của ngày 22/12 sẽ mãi là ngọn lửa thắp sáng niềm tin và lòng yêu nước trong mỗi người dân Việt Nam. Xin gửi lời tri ân sâu sắc nhất tới những người chiến sĩ Quân đội Nhân dân Việt Nam – những người đang ngày đêm canh giữ bình yên cho Tổ quốc, để mùa xuân mãi nở hoa trên dải đất hình chữ S thân yêu.",
    "link": "https://drive.google.com/file/d/1SvDa703OfO9egttLhM0O44spDwqrXQvZ/view"
  },
  "11B10": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM LỚP 11B10\nTên tác phẩm: Ngọn cờ Cụ Hồ, ngàn năm rực sáng.\nChủ đề: Hình tượng người lính Bộ đội cụ Hồ qua các thời kỳ, từ Đội Việt Nam\nTuyên truyền Giải phóng quân đến Quân đội nhân dân Việt Nam hôm nay.\nHình thức: Tranh vẽ khổ lớn\nChất liệu: bút marker, sáp dầu, bút line trên giấy.\nLớp: 11B10\n1. Ý tưởng\nTrong cuộc sống, có những hình ảnh không cần lời giải thích vẫn khiến lòng\nta xúc động. Lá cờ đỏ sao vàng tung bay là một hình ảnh như thế. Từ suy nghĩ ấy,\nchúng em chọn lá cờ Tổ quốc làm sợi dây kết nối các thế hệ, từ ông bà, cha mẹ đến\nnhững người học sinh như chúng em.\nỞ trung tâm bức tranh là một bạn học sinh đeo khăn quàng đỏ, đôi mắt cong\nlên, miệng cười tươi rạng rỡ, hai tay giơ cao lá cờ Tổ quốc. Bên cạnh là một cụ ông\ntóc bạc, gương mặt phúc hậu, cùng nâng lá cờ bằng đôi tay đã đi qua bao năm\ntháng. Hai nhân vật cùng giữ một lá cờ như một lời nhắn gửi: thế hệ đi trước đã gìn\ngiữ, thế hệ hôm nay sẽ tiếp bước.\nPhía sau là hình ảnh người bà ôm cháu nhỏ, em bé đội nón lá và những mái\nnhà quen thuộc, gợi lên một cuộc sống bình yên, ấm áp. Trên nền cờ có cả cờ Đảng\nvới búa liềm, nhắc nhở về sự lãnh đạo đã đưa dân tộc đi qua gian khó để có ngày\nhôm nay. Phần dưới bức tranh là một dải ngân hà màu tím hồng lấp lánh những vì\nsao, như con đường rộng mở phía trước đang chờ thế hệ trẻ bước tới.\n2. Ý nghĩa và thông điệp\nSự tiếp nối giữa các thế hệ. Cụ ông và em học sinh ở hai đầu cuộc đời\nnhưng cùng chung một niềm tin và một lá cờ. Điều đó cho thấy tình yêu nước\nkhông phải điều gì xa vời, mà được truyền từ ông bà sang cháu con qua những việc\ngiản dị hằng ngày.\nLòng biết ơn và niềm tự hào dân tộc. Cuộc sống hòa bình hôm nay được\nđánh đổi bằng mồ hôi, công sức và cả sự hy sinh của nhiều thế hệ. Nụ cười của em\nhọc sinh trong tranh chính là nụ cười của những người được thừa hưởng thành quả\nấy và biết trân trọng nó.\nNiềm tin vào tương lai. Dải ngân hà rực rỡ cùng những ngôi sao bay về\nphía trước thể hiện khát vọng vươn mình của đất nước, và cũng là ước mơ của tuổi\ntrẻ Việt Nam.\nThông điệp: Mỗi học sinh hôm nay hãy học tập thật tốt, sống có ước mơ và\ntrách nhiệm, để góp phần viết tiếp những trang sử vẻ vang của dân tộc.\n3. Bố cục và màu sắc\n\nBức tranh được xây dựng theo bố cục hướng lên: nhân vật chính đặt ở phía\ntrước, lá cờ nằm ở tầm cao nhất để thu hút ánh nhìn, các hình ảnh về gia đình và\nquê hương lùi dần ra phía sau, tạo chiều sâu cho tác phẩm.\nMàu đỏ và vàng của quốc kỳ, cùng màu đỏ của khăn quàng, được dùng làm\nđiểm nhấn chính, tạo cảm giác trang trọng và tự hào. Màu cam của chiếc áo sọc\nđem lại sự tươi vui, gần gũi với lứa tuổi học sinh. Phần nền sử dụng gam tím hồng\nvà vàng nhẹ, mang đến cảm giác mơ mộng, hy vọng, đối lập với các nét vẽ giản dị\ncủa nhân vật. Các nhân vật được vẽ theo phong cách hoạt hình vui tươi, giúp tác\nphẩm dễ gần với người xem ở mọi lứa tuổi.\n4. Quá trình thực hiện\nNhóm bắt đầu từ việc thảo luận ý tưởng và phác thảo bố cục bằng bút chì.\nSau đó, các thành viên phân công vẽ nhân vật, tô màu cờ, phối màu nền và hoàn\nthiện chi tiết. Trong quá trình làm, chúng em hiểu thêm rằng một tác phẩm chung\nchỉ đẹp khi mỗi người cùng góp sức, giống như một dân tộc chỉ mạnh khi mọi\nngười cùng chung lòng.\n5. Danh sách học sinh thực hiện\n1.\nDương Lâm Dũng\n2.\nNguyễn Đăng Chỉnh\n3.\nTriệu Sinh Tùng\n4.\nDương Đức Thảo\n5.\nNguyễn Đức Minh\n6.\nDương Trường Vũ\nGiáo viên chủ nhiệm: Phạm Mỹ Chinh\nNgoài ra còn có sự ủng hộ và động viên tinh thần của toàn bộ các bạn còn lại\ntrong lớp.",
    "link": "https://drive.google.com/file/d/1IK7tn_U7k6SMwuckPXLIMhwuyrWsO-QK/view"
  },
  "11B11": {
    "text": "Trường Cao đẳng nghề số 1\nTRUNG TÂM GD VÀ ĐT VĂN HÓA\nTập thể lớp: 11B11\n\nBẢN THUYẾT MINH TÁC PHẨM\nHình thức dự thi: vẽ tranh\n1. Tên tác phẩm: “TỪ KHÓI LỬA ĐẾN HÒA BÌNH”\n2. Chủ đề: Chào mừng kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944) và\nngày hội Quốc phòng toàn dân (22/12/1989) bức tranh thể hiện hình tượng “Người lính Việt Nam\n– Từ truyền thống đấu tranh anh hùng đến khát vọng hòa bình và xây dựng đất nước”.\n3. Ý tưởng sáng tác\nLấy cảm hứng từ lịch sử đấu tranh hào hùng của dân tộc, bức tranh khắc họa hình ảnh người lính\nViệt Nam với sự kết hợp giữa hai thế hệ: người chiến sĩ trong những năm tháng kháng chiến và\nngười lính trong thời đại hôm nay.\nHình ảnh người lính đứng ở vị trí trung tâm, trên nền bản đồ Việt Nam màu đỏ cùng ngôi sao\nvàng năm cánh, tượng trưng cho tình yêu quê hương, đất nước và tinh thần kiên cường bảo vệ\nchủ quyền dân tộc.\nHai mảng màu đối lập trong tranh thể hiện hai thời kỳ lịch sử: một bên là khói lửa chiến tranh,\nnhững mất mát, hy sinh; một bên là bầu trời xanh, thành phố hiện đại và cuộc sống thanh bình.\nSự đối lập ấy đã tái hiện hành trình đầy gian nan của dân tộc, từ những năm tháng chiến đấu gian\nkhổ đến ngày hôm nay – khi đất nước được sống trong độc lập, tự do và phát triển.\nHình ảnh cây súng, bộ quân phục cùng những tấm huân chương trên ngực áo người chiến sĩ là\nbiểu tượng cho lòng dũng cảm, tinh thần trách nhiệm và những cống hiến cao cả của các thế hệ\nquân nhân Việt Nam.\n4. Ý nghĩa tác phẩm\nTác phẩm không chỉ tái hiện hình ảnh người lính mà còn gửi gắm niềm tự hào về truyền thống\nvẻ vang của Quân đội nhân dân Việt Nam. Mà là biểu tượng của lòng yêu nước, ý chí kiên cường,\ntinh thần bất khuất và sự hy sinh thầm lặng vì độc lập, tự do của dân tộc. Những gam màu nóng\ncủa chiến tranh và sắc xanh của hòa bình tạo nên sự tương phản sâu sắc, nhắc nhở mỗi chúng ta\nrằng cuộc sống bình yên hôm nay được đánh đổi bằng biết bao mồ hôi, xương máu.\n\n5. Thông điệp gửi gắm\n“Từ khói lửa chiến tranh đến bầu trời hòa bình là cả một hành trình được viết nên bằng\nlòng yêu nước và sự hy sinh của các thế hệ cha anh. Thế hệ trẻ hôm nay hãy biết trân trọng\nquá khứ, sống có lý tưởng, trách nhiệm và không ngừng học tập, rèn luyện để tiếp bước\ncha anh, dựng xây và bảo vệ Tổ quốc Việt Nam thân yêu.”\n6. Chất liệu\na. Chất liệu: Màu nước, màu bột được vẽ trên nền giấy vẽ chuyên dụng.\nb. Dụng cụ: Bút chì phác thảo, cọ vẽ, màu sắc và các dụng cụ hỗ trợ hoàn thiện tác phẩm.\nLỜI KẾT\n“Từ khói lửa đến hòa bình” không chỉ là tên gọi của một bức tranh mà còn là câu chuyện\nvề lịch sử, lòng yêu nước và sự tiếp nối giữa các thế hệ người Việt Nam.\nThông qua tác phẩm, tập thể lớp 11B11 – Trường Cao đẳng nghề số 1 xin bày tỏ lòng biết\nơn sâu sắc đến các thế hệ cán bộ, chiến sĩ Quân đội nhân dân Việt Nam. Chúng em xin hứa\nsẽ không ngừng học tập, rèn luyện, phát huy tinh thần trách nhiệm của tuổi trẻ, góp phần\nxây dựng và bảo vệ Tổ quốc.\nXin trân trọng cảm ơn!\n\nGIÁO VIÊN CHỦ NHIỆM\nHòa\nTạ Thị Hòa\nThái Nguyên, ngày 10 tháng 12 năm 2026\nHỌC SINH THỰC HIỆN\nDuy\nPhùng Đức Duy",
    "link": "https://drive.google.com/file/d/1YhtxERtRMvHSJIiCQMinht0pgf_fd7AN/view"
  },
  "11B12": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM · TRANH VẼ · LỚP 11B12\nTRÁI TIM MÀU XANH\nKẾT NỐI QUÁ KHỨ – VỮNG BƯỚC TƯƠNG LAI\n82 năm\nQUÂN ĐỘI NHÂN DÂN\nVIỆT NAM\n22.12.2026\nTRI ÂN\nBIẾT ƠN\nTên tác phẩm: “TRÁI TIM MÀU XANH” – KẾT NỐI QUÁ KHỨ, VỮNG BƯỚC TƯƠNG LAI\nChủ đề: Kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 –\n22/12/2026); tri ân người thầy – cán bộ quân nhân, công nhân viên chức quốc phòng của\nTrường Cao đẳng nghề số 1\nThông điệp: Thầy trò Trường Cao đẳng nghề số 1 tri ân, biết ơn, tự hào về bậc cha anh đã\nngã xuống vì độc lập, tự do của Tổ quốc; nguyện học tập, sáng tạo để VỮNG TAY NGHỀ –\nKIẾN TẠO TƯƠNG LAI\nHình thức: Tranh vẽ khổ giấy A1 – Lớp 11B12\nKÍNH GỬI BAN TỔ CHỨC VÀ CÁC THẦY CÔ KÍNH MẾN!\nÝ tưởng. Chúng em, tập thể lớp 11B12 – Trường Cao đẳng nghề số 1, xin gửi đến các thầy cô bức\ntranh “TRÁI TIM MÀU XANH” như một lá thư tri ân. Ý tưởng bắt nguồn từ hình ảnh rất đỗi thân\nthương ở ngôi trường nghề của mình: người thầy đứng lớp cũng chính là người lính – cán bộ quân\nnhân, công nhân viên chức quốc phòng – vừa làm nhiệm vụ của Tổ quốc, vừa lặng lẽ dạy nghề, dạy\nngười cho thế hệ trẻ. Giữa tranh, trong khung trái tim màu xanh – màu của quân phục và của niềm tin\n– người thầy áo lính cùng hai học sinh chụm đầu bên một cuốn sách mở, nơi tri thức, tay nghề và lòng\nyêu nước được trao truyền từ thế hệ này sang thế hệ khác.\nBố cục và hình ảnh. Tranh đi từ quá khứ đến tương lai. Bên trái, khung giấy “82 năm Ngày thành\nlập Quân đội nhân dân Việt Nam” cùng đoàn quân cắm cờ trên đỉnh đồi gợi lại truyền thống hào hùng.\nBên phải, khung giấy “Người thầy của Trường Cao đẳng nghề số 1” dành cho lời tri ân của học trò. Lá\ncờ đỏ sao vàng và đôi chim bồ câu tượng trưng cho độc lập, hòa bình; những đóa hướng dương luôn\nhướng về ánh sáng tượng trưng cho niềm tin, lòng biết ơn và khát vọng vươn lên.\nÝ nghĩa và thông điệp. Hòa bình hôm nay được đổi bằng máu xương của bao thế hệ cha anh đã\nngã xuống vì độc lập, tự do của Tổ quốc. Thầy trò Trường Cao đẳng nghề số 1 xin được “Tri ân – Biết\nơn – Tự hào” về những người đi trước, và nguyện biến lòng biết ơn ấy thành hành động: chăm chỉ học\ntập, rèn luyện kỷ luật, không ngừng sáng tạo để “Vững tay nghề – Kiến tạo tương lai”, xứng đáng\nvới truyền thống “Bộ đội Cụ Hồ”. Có những trái tim đã ngừng đập để đất nước mãi bình yên; và có\nnhững trái tim màu xanh vẫn ngày ngày thắp lửa nghề cho học trò. Mỗi đôi bàn tay vững nghề hôm\nnay chính là viên gạch dựng xây đất nước ngày mai.\nChất liệu và bố cục. Tranh vẽ tay, tô màu thủ công trên giấy khổ A1. Bố cục gồm: (1) Tiêu đề\n“TRÁI TIM MÀU XANH”; (2) Khung “82 năm Ngày thành lập Quân đội nhân dân Việt Nam”; (3) Khung\n“Người thầy của Trường Cao đẳng nghề số 1”; (4) Khung trái tim “Thầy – Trò – Sách – Nghề”; (5)\nKhẩu hiệu “Vững tay nghề – Kiến tạo tương lai”.\nChúng em xin chân thành cảm ơn các thầy cô! Tri ân – Biết ơn – Tự hào!\nTẬP THỂ LỚP 11B12\nTRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\nCùng gửi lời tri ân đến các thầy cô.\nGIÁO VIÊN CHỦ NHIỆM\nCÔ CHUNG THỊ YẾN\n(Giáo viên chủ nhiệm lớp 11B12)\nVững tay nghề – Kiến tạo tương lai",
    "link": "https://drive.google.com/file/d/13pipJxZussQhd49Xfg6GiGnT82tVLsFp/view"
  },
  "12B1": {
    "text": "BÀI THUYẾT TRÌNH Ý TƯỞNG TÁC PHẨM\nNGƯỜI LÍNH VIỆT NAM – TỪ KHÓI LỬA CHIẾN TRANH ĐẾN BẦU\nTRỜI HÒA BÌNH\n1. Tên ý tưởng\n“Người lính Việt Nam – Từ khói lửa chiến tranh đến bầu trời hòa bình”.\n2. Ý tưởng sáng tạo\nTác phẩm được xây dựng với hình ảnh trung tâm là hai người lính, đại diện cho\nhai thời kỳ lịch sử của dân tộc Việt Nam: thời chiến và thời bình.\nBức tranh được chia thành hai mảng nội dung có sự đối lập về màu sắc và hình\nảnh nhưng cùng hướng đến một chủ đề chung là tình yêu quê hương, đất nước và hình\ntượng cao đẹp của người lính Việt Nam.\nỞ nửa bên trái là hình ảnh chú bộ đội thời chiến. Phía sau người chiến sĩ là bầu\ntrời đỏ rực, khói lửa chiến tranh, máy bay và chiến trường khốc liệt. Hình ảnh người\nlính cầm súng thể hiện tinh thần chiến đấu kiên cường, bất khuất, sẵn sàng hy sinh tuổi\ntrẻ và xương máu để bảo vệ độc lập, tự do cho dân tộc.\nỞ nửa bên phải là hình ảnh chú bộ đội thời bình trong bộ quân phục chỉnh tề, bên\ncạnh là chim bồ câu trắng tung cánh giữa bầu trời xanh cùng những sắc màu tươi vui.\nĐây là hình ảnh tượng trưng cho cuộc sống hòa bình, hạnh phúc, sự đoàn kết và niềm\ntin vào tương lai. Người lính thời bình không còn phải đối mặt với bom đạn nhưng vẫn\nluôn mang trên vai trọng trách bảo vệ Tổ quốc, giữ gìn bình yên cho nhân dân, góp phần\nxây dựng đất nước ngày càng phát triển.\nHai hình ảnh được đặt cạnh nhau nhằm khẳng định rằng: Dù ở bất kỳ thời đại\nnào, người lính Việt Nam vẫn luôn giữ vững phẩm chất cao đẹp, lòng trung thành, tinh\nthần trách nhiệm và tình yêu Tổ quốc.\n3. Ý nghĩa của tác phẩm\nTác phẩm không chỉ khắc họa hình ảnh người lính qua hai thời kỳ mà còn thể\nhiện sự biết ơn sâu sắc của thế hệ trẻ đối với những người đã hy sinh vì nền độc lập, tự\ndo của dân tộc.\nHình ảnh người lính thời chiến nhắc nhở chúng ta nhớ về những năm tháng đấu\ntranh gian khổ, những hy sinh, mất mát mà các thế hệ cha anh đã trải qua để đất nước\ncó được hòa bình hôm nay.\nHình ảnh người lính thời bình thể hiện trách nhiệm cao cả của Quân đội nhân dân\nViệt Nam trong công cuộc bảo vệ chủ quyền, giữ gìn an ninh, trật tự và cuộc sống bình\nyên cho nhân dân.\nQua đó, tác phẩm muốn gửi gắm thông điệp về sự tiếp nối giữa các thế hệ: Thế\nhệ cha anh đã chiến đấu để giành độc lập, thế hệ hôm nay có trách nhiệm gìn giữ hòa\nbình, xây dựng và bảo vệ Tổ quốc.\n4. Thông điệp gửi gắm\n“Không có hòa bình nào tự nhiên mà có. Hòa bình hôm nay được đánh đổi bằng\nbiết bao mồ hôi, xương máu và sự hy sinh của các thế hệ cha anh”.\n\nTác phẩm muốn nhắn gửi đến thế hệ trẻ hãy luôn biết trân trọng giá trị của hòa\nbình, ghi nhớ công lao của những người đi trước, nuôi dưỡng lòng yêu nước và ý thức\ntrách nhiệm với quê hương, đất nước.\nMỗi học sinh cần bắt đầu từ những việc làm thiết thực như chăm chỉ học tập, rèn\nluyện đạo đức, sống có trách nhiệm, đoàn kết và tích cực tham gia các hoạt động xây\ndựng quê hương.\n5. Chất liệu thực hiện\nGiấy vẽ khổ A1.\nMàu vẽ để thể hiện các mảng màu và hình ảnh.\nBút chì dùng để phác thảo hình tượng nhân vật và các chi tiết.\nCọ vẽ, bút vẽ và các dụng cụ hỗ trợ hoàn thiện tác phẩm.\n6. Danh sách học sinh thực hiện\nDương Tuấn Anh.\nNguyễn Mai Thảo.\nCao Thị Thảo Nguyên.\nNguyễn Văn Thanh.\nGiáo viên chủ nhiệm: Cô Trần Thị Duyên.\n7. Lời kết\nThông qua tác phẩm, chúng em muốn bày tỏ lòng biết ơn và sự kính trọng đối\nvới các thế hệ cha anh đã chiến đấu, hy sinh vì độc lập, tự do của Tổ quốc; đồng thời thể\nhiện niềm tự hào về hình ảnh người chiến sĩ Quân đội nhân dân Việt Nam trong thời\nbình.\nChúng em hiểu rằng mình được sinh ra và lớn lên trong hòa bình là một niềm\nhạnh phúc lớn lao. Vì vậy, thế hệ trẻ cần biết trân trọng quá khứ, sống có lý tưởng, có\nước mơ và không ngừng nỗ lực học tập, rèn luyện để góp phần xây dựng đất nước Việt\nNam ngày càng giàu đẹp, văn minh.\nMột nửa là ký ức về những năm tháng hào hùng, một nửa là khát vọng về\ntương lai tươi sáng. Nhưng cả hai đều chung một trái tim – trái tim của người lính\nViệt Nam, luôn dành trọn tình yêu cho Tổ quốc.\nChúng em xin trân trọng cảm ơn!",
    "link": "https://drive.google.com/file/d/1yHj5zTEzwl2Go-KjUzr3plAp67kGt5XC/view"
  },
  "12B3": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM DỰ THI VỮNG BƯỚC DƯỚI LÁ CỜ QUÂN ĐỘI NHÂN DÂN VIỆT NAM\nĐơn vị thực hiện: Chi đoàn lớp 12B3\n1.Tên tác phẩm Vững bước dưới lá cờ Quân đội nhân dân Việt Nam.\n2. Chủ đề Chào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026), ca ngợi truyền thống vẻ vang, phẩm chất cao đẹp của Bộ đội Cụ Hồ; thể hiện lòng biết ơn, niềm tự hào và trách nhiệm của thế hệ trẻ đối với sự nghiệp xây dựng và bảo vệ Tổ quốc.\n3. Ý tưởng sáng tạo Lấy hình ảnh người chiến sĩ Quân đội nhân dân Việt Nam làm trung tâm, tác phẩm được xây dựng với bố cục nổi bật, màu sắc tươi sáng, khỏe khoắn và giàu tính biểu tượng. Hình ảnh người chiến sĩ trong bộ quân phục xanh, chiếc mũ cối mang ngôi sao vàng và tư thế hiên ngang hướng về phía trước tượng trưng cho bản lĩnh, ý chí kiên cường, tinh thần sẵn sàng chiến đấu, hy sinh vì độc lập, tự do của Tổ quốc. Phía sau người chiến sĩ là lá cờ đỏ sao vàng tung bay rực rỡ, biểu tượng thiêng liêng của Tổ quốc và niềm tin son sắt vào Đảng, vào con đường cách mạng mà dân tộc đã lựa chọn. Hình ảnh những người lính đang hành quân trên nền núi non hùng vĩ thể hiện tinh thần đoàn kết, ý chí vượt qua mọi khó khăn, gian khổ, tiếp nối truyền thống anh hùng của các thế hệ cha anh. Những bông hoa hướng dương ở phía dưới tác phẩm mang ý nghĩa tượng trưng cho niềm tin, khát vọng, lý tưởng sống đẹp và tương lai tươi sáng của thế hệ trẻ. Dòng chữ kỷ niệm 22/12/2026 được đặt ở vị trí nổi bật, kết hợp với khẩu hiệu: “Vinh quang người chiến sĩ Quân đội nhân dân Việt Nam!”, tạo điểm nhấn và khẳng định tình cảm trân trọng, tự hào đối với những người đang ngày đêm bảo vệ bình yên cho Tổ quốc.\n4. Ý nghĩa và thông điệp của tác phẩm Tác phẩm không chỉ là một sản phẩm mỹ thuật chào mừng ngày truyền thống của Quân đội nhân dân Việt Nam mà còn là lời tri ân sâu sắc của thế hệ học sinh hôm nay đối với những hy sinh, cống hiến to lớn của các thế hệ cán bộ, chiến sĩ trong sự nghiệp đấu tranh giải phóng dân tộc, xây dựng và bảo vệ đất nước. Qua hình ảnh người chiến sĩ hiên ngang, tác phẩm muốn nhắc nhở mỗi học sinh về giá trị của hòa bình, độc lập, tự do; từ đó biết trân trọng lịch sử, tự hào về truyền thống dân tộc và ý thức rõ hơn trách nhiệm của bản thân.\nĐặc biệt, đối với học sinh đang học tập trong môi trường giáo dục nghề nghiệp mang đậm truyền thống quân đội, lòng yêu nước không chỉ được thể hiện qua lời nói mà cần được cụ thể hóa bằng những hành động thiết thực: học tập nghiêm túc, rèn luyện kỷ luật, sống có trách nhiệm, đoàn kết, chủ động vượt khó và không ngừng hoàn thiện bản thân. Thông điệp mà Chi đoàn 12B3 muốn gửi gắm: “Tự hào truyền thống – Vững bước tương lai. Thế hệ trẻ hôm nay nguyện tiếp bước cha anh, phát huy phẩm chất Bộ đội Cụ Hồ, sống có lý tưởng, có trách nhiệm, quyết tâm học tập và rèn luyện để góp sức xây dựng và bảo vệ Tổ quốc Việt Nam thân yêu.”\n5. Chất liệu và hình thức thể hiện Tác phẩm được thể hiện dưới hình thức tranh minh họa, thiết kế đồ họa với các hình ảnh, biểu tượng mang đậm màu sắc lịch sử và truyền thống quân đội. Màu đỏ, vàng, xanh được sử dụng làm gam màu chủ đạo, tạo sự hài hòa, nổi bật, trang trọng và giàu cảm xúc.\n6. Danh sách học sinh thực hiện Chi đoàn lớp 12B3 – Trường Cao đẳng nghề số 1-BQP.\n7. Giáo viên chủ nhiệm và tập thể Chi đoàn 12B3 xin gửi tới các thế hệ cán bộ, chiến sĩ Quân đội nhân dân Việt Nam lời tri ân sâu sắc và những tình cảm tốt đẹp nhất. Kính chúc các đồng chí luôn vững vàng tay súng, hoàn thành xuất sắc mọi nhiệm vụ, xứng đáng với niềm tin yêu của Đảng, Nhà nước và Nhân dân.\nTỰ HÀO NGƯỜI LÍNH CỤ HỒ – TỰ HÀO QUÂN ĐỘI NHÂN DÂN VIỆT NAM!",
    "link": "https://drive.google.com/file/d/1qdWmNYEfUspBkVzcZCaC967EFn9k1TRF/view"
  },
  "12B4": {
    "text": "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1 – BỘ QUỐC PHÒNG\nTRUNG TÂM GIÁO DỤC VÀ ĐÀO TẠO VĂN HÓA – CHI ĐOÀN LỚP\n12B4\nBÀI THUYẾT MINH Ý TƯỞNG TÁC PHẨM\nNGƯỜI GIEO MẦM XANH\n1. Tên tác phẩm và chủ đề\n“Người gieo mầm xanh” – Tập thể Chi đoàn lớp 12B4 (Ngành Công\nnghệ ô tô), chủ đề “Trái tim màu xanh” chào mừng kỷ niệm 82 năm ngày\nthành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026).\n2. Ý tưởng sáng tạo\nTác phẩm được xây dựng như một dòng chảy lịch sử liền mạch, kết nối\ntruyền thống anh hùng 82 năm của “Bộ đội Cụ Hồ” với sự nghiệp trồng người\ntại Trường Cao đẳng nghề số 1 – Bộ Quốc phòng.\nBố cục bức tranh chia làm hai tầng không gian gắn kết hài hòa. Phía trên\nlà cội nguồn truyền thống với đoàn quân chiến sĩ hiên ngang tiến bước dưới lá\ncờ đỏ sao vàng tung bay, ôm trọn trong biểu tượng trái tim kết từ nhành lá xanh\nvà bánh răng cơ khí – biểu trưng cho tình yêu Tổ quốc hòa quyện cùng tinh thần\nlao động, sáng tạo.\nPhía dưới là khung cảnh gần gũi tại xưởng thực hành Công nghệ ô tô:\nngười thầy giáo quân nhân trong bộ quân phục chỉnh tề, ánh mắt hiền từ, ân cần\ncầm tay chỉ việc hướng dẫn học sinh thao tác bên khối động cơ. Nối liền hai\ntầng không gian là dải lụa “Trái tim màu xanh” cùng các khẩu hiệu “Dạy tốt –\nHọc tốt – Rèn luyện nghiêm”, “Vững tay nghề – Kiến tạo tương lai”, tôn vinh\nbản sắc mái trường áo lính hôm nay.\n3. Ý nghĩa của tác phẩm\nTác phẩm khẳng định người lính thời bình không chỉ giữ vững tay súng\nbảo vệ Tổ quốc mà còn giữ vững “tay nghề” kiến thiết đất nước, nhắc nhở thế hệ\ntrẻ khắc ghi công lao của các thế hệ cha anh.\nĐồng thời, bức tranh gửi gắm lòng tri ân sâu sắc của học sinh lớp 12B4\ntới những “người thầy mặc áo lính” tại Trường Cao đẳng nghề số 1 – những\nngười tận tụy truyền đạt tri thức, tay nghề và rèn giũa cho chúng em tác phong\nkỷ luật, bản lĩnh và tinh thần phụng sự Tổ quốc.\n4. Thông điệp gửi gắm\n“Dạy tốt – Học tốt – Rèn luyện nghiêm; Vững tay nghề – Kiến tạo\ntương lai.”\nTác phẩm nhắn gửi đến mỗi đoàn viên, học sinh hãy trân trọng giá trị hòa\nbình và tiếp nối truyền thống 82 năm vẻ vang bằng hành động thiết thực: chăm\nchỉ học tập, rèn kỷ luật thép, luyện tay nghề vàng để xứng đáng với niềm tin yêu\ncủa thầy cô.\n\n5. Chất liệu thực hiện\nGiấy vẽ chuyên dụng khổ A1 (594 x 841 mm) cùng khung giả gỗ và giá\nđỡ cao 150 cm.\nMàu nước để thể hiện các mảng màu, sắc độ và chiều sâu tác phẩm.\nBút chì, cọ vẽ và bút đi nét để phác thảo nhân vật và hoàn thiện chi tiết.\n6. Danh sách học sinh thực hiện\nNguyễn Minh Trí.\nKiều Duy Đạt.\nPhạm Quốc Bảo.\nNguyễn Nam Tùng.\nNguyễn Đình Khánh.\nGiáo viên chủ nhiệm: Thầy Nguyễn Văn Sang.\n7. Lời kết\nThông qua tác phẩm “Người gieo mầm xanh”, tập thể lớp 12B4 xin bày tỏ\nlòng biết ơn sâu sắc tới các thế hệ Bộ đội Cụ Hồ và những người thầy mặc áo\nlính đang thầm lặng gieo mầm tri thức dưới mái trường Cao đẳng nghề số 1 –\nBộ Quốc phòng.\nMột nửa là hào khí 82 năm lịch sử vẻ vang, một nửa là khát vọng vững\ntay nghề, kiến tạo tương lai. Nhưng tất cả đều hòa chung một nhịp đập – nhịp\nđập của “Trái tim màu xanh” luôn dành trọn tình yêu cho Tổ quốc.\nTập thể lớp 12B4 xin trân trọng cảm ơn!",
    "link": "https://drive.google.com/file/d/1_pqRZ-XEt8B4YTkkhcve8YDgVEGMBkWt/view"
  },
  "12B5": {
    "text": "✦ 22 • 12 • 2026 ✦\nTRƯỜNG CAO ĐẲNG NGHỀ SỐ 1 – BQP\nBẢN THUYẾT MINH TÁC PHẨM\nMẢNH GHÉP TỰ HÀO\nTri ân người thầy áo lính\nKỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam\n(22/12/1944 – 22/12/2026)\nVà 37 năm Ngày hội Quốc phòng toàn dân (1989 – 2026)\n◆\nNhân dịp kỷ niệm ngày 22/12, chúng em thực hiện bức tranh “Mảnh ghép tự hào – Tri\nân người thầy áo lính”. Qua bức tranh, chúng em muốn bày tỏ niềm tự hào về truyền thống\nQuân đội nhân dân Việt Nam, về mái trường Cao đẳng nghề số 1 – BQP và gửi lời cảm ơn\nđến những người thầy đã luôn tận tình dạy dỗ chúng em.\nĐiểm đặc biệt của bức tranh là hình ảnh xe tăng và lá cờ Tổ quốc được tạo nên từ\nnhững mảnh ghép Domino. Xe tăng gồm chín cặp câu hỏi – câu trả lời về Nhà trường, từ\nngày truyền thống 03/7/1965, dấu mốc 61 năm xây dựng và phát triển, Ban Giám hiệu, các\ncơ sở đào tạo đến ý thức kỷ luật và trách nhiệm của học sinh. Những mảnh ghép trên lá cờ\ngiúp chúng em hiểu thêm về truyền thống quân đội và ý nghĩa ngày 22/12. Chúng em chọn\ncách thể hiện này để mỗi mảnh ghép vừa làm đẹp cho bức tranh, vừa mang đến một kiến\nthức bổ ích.\nHình ảnh mà chúng em muốn dành nhiều tình cảm nhất là người thầy áo lính, được vẽ\ndựa trên hình ảnh thầy Hiệu trưởng, Trung tá Nguyễn Hữu Tiệp. Hình ảnh thầy ân cần trò\nchuyện cùng học sinh, bên bó hoa hướng dương, gợi cho chúng em nhớ đến sự quan tâm,\nchỉ bảo của các thầy trong những ngày học tập dưới mái trường quân đội. Các thầy không\nchỉ dạy chúng em kiến thức mà còn rèn cho chúng em tính kỷ luật, sự tự giác và tinh thần\ntrách nhiệm.\nĐể bức tranh thêm sinh động, chúng em kết hợp hình ảnh các chiến sĩ, núi rừng, lũy tre,\nhoa sen, chim bồ câu và bản đồ Tổ quốc. Những trang sách đặt bên mũ và ba lô của người\nlính gợi lên hình ảnh người quân nhân làm nhiệm vụ trồng người. Ánh bình minh phía xa\ncũng là niềm hy vọng của chúng em về một tương lai tươi sáng.\nQua tác phẩm này, chúng em xin gửi lời tri ân đến các thế hệ cán bộ, chiến sĩ và các\nthầy cô giáo của Nhà trường. Chúng em hiểu rằng cách thiết thực nhất để thể hiện lòng biết\nơn là cố gắng học tập, rèn luyện mỗi ngày, sống có trách nhiệm và trở thành những người\ncó ích cho gia đình, xã hội.\nTIẾP NỐI TRUYỀN THỐNG – VỮNG BƯỚC TƯƠNG LAI",
    "link": "https://drive.google.com/file/d/1-eHBQ1_j1MF3kta248zoMadW-mMaD3Iy/view"
  },
  "12B6": {
    "text": "BẢN THUYẾT MINH TÁC PHẨM DỰ THI – TRIỂN LÃM CHÀO MỪNG NGÀY 22/12\nViết tiếp màu xanh hòa bình\nĐơn vị thực hiện: Lớp 12B6 – Trường Cao đẳng Nghề số 1\nTác phẩm: Viết tiếp màu xanh hòa bình – Tri ân người lính, lan tỏa yêu thương\nTên tác phẩm\nViết tiếp màu xanh hòa bình\nChủ đề\nTri ân người lính – Lan tỏa yêu thương; Tiếp nối truyền thống\nBộ đội Cụ Hồ và khát vọng rèn luyện của học sinh Trường Cao\nđẳng Nghề số 1\nChất liệu\nTranh vẽ tay bằng màu nước kết hợp bút nét trên giấy vẽ mỹ\nthuật khổ A1\nGiáo viên chủ nhiệm\nNguyễn Thị Phương Thảo\n1. Ý tưởng sáng tác\nTác phẩm “Viết tiếp màu xanh hòa bình” lấy hình tượng trung tâm là trái tim lớn\nmang sắc xanh thanh bình, tượng trưng cho nhiệt huyết tuổi trẻ và lòng biết ơn hướng\nvề người chiến sĩ Quân đội nhân dân Việt Nam. Bên trong trái tim hiện lên hình ảnh các\nchiến sĩ thời kháng chiến với gam màu trầm hào hùng, người lính trẻ mũ cối xanh kiên\nđịnh dưới lá cờ đỏ sao vàng, cùng người chiến sĩ thời đại mới vững vàng bảo vệ bầu\ntrời Tổ quốc bên cánh chim bồ câu trắng hòa bình.\nPhía dưới là nhịp cầu nối truyền thống và hiện tại: góc trái khắc họa nghĩa tình quân –\ndân gắn bó trên dải lụa “Tri ân người lính – Lan tỏa yêu thương”; bên phải là mái\ntrường Trường Cao đẳng Nghề số 1 với cô giáo quân đội tận tâm dìu dắt học sinh áo\nxanh bên trang sách “Vững tay nghề – Kiến tạo tương lai” cùng những đóa sen hồng\nthanh cao. Sự tiếp nối giữa hình ảnh các anh hùng liệt sĩ năm xưa cầm súng và thế hệ\ntrẻ hôm nay bình yên cầm bút chính là mạch nguồn cảm xúc chủ đạo của bức tranh.\n\nTrang 2 / 2\nBản thuyết minh tác phẩm dự thi – Lớp 12B6\n2. Ý nghĩa và thông điệp\nTri ân các anh hùng liệt sĩ và thế hệ người lính: Tôn vinh sự hy sinh cao cả của\nnhững người đã cầm súng để thế hệ trẻ ngày nay được cầm bút, đã nằm xuống cho\nchúng ta được đứng thẳng đầu trong hòa bình, độc lập.\nLan tỏa tình quân – dân bền chặt: Thể hiện tinh thần nhân ái, trách nhiệm và sự\ngắn bó máu thịt giữa quân đội với nhà trường, nhân dân.\nKhơi dậy khát vọng rèn nghề: Gửi gắm quyết tâm của học sinh lớp 12B6 biến lòng\nbiết ơn thành động lực học tập, vững tay nghề để kiến tạo tương lai.\nThông điệp cốt lõi\n“Tri ân người lính – Lan tỏa yêu thương; thế hệ trẻ lớp 12B6 – Trường Cao đẳng Nghề\nsố 1 nguyện sống xứng đáng với sự hy sinh của cha anh, rèn đức, luyện tài, vững tay\nnghề để viết tiếp màu xanh hòa bình.”\n3. Danh sách học sinh thực hiện\nSTT\nHọ và tên học sinh\n1\nNguyễn Thu Hương\n2\nPhùng Thị Thu Hiền\n3\nTrương Bảo Nhi\n4\nDương Thị Lan Anh\n5\nNông Khánh Ly\n6\nĐặng Thị Vân Anh\n7\nĐào Thị Vương\n8\nTrần Thúy Quỳnh\n9\nPhạm Hồng Anh",
    "link": "https://drive.google.com/file/d/1NDAueWZEurJ3ybDrDwbLfqhCtBzwQbGp/view"
  }
};

/**
 * Phục vụ giao diện Web App hoặc JSON API (khi gọi từ GitHub Pages với ?api=1)
 */
function doGet(e) {
  ensureInitialized_();
  if (e && e.parameter && e.parameter.api === '1') {
    const data = getPublicDashboardData(e.parameter.deviceToken || '');
    return ContentService.createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);
  }
  let template;
  try {
    template = HtmlService.createTemplateFromFile('index');
  } catch (err) {
    try {
      template = HtmlService.createTemplateFromFile('Index');
    } catch (err2) {
      const lopParam = (e && e.parameter && e.parameter.lop) ? ('?lop=' + encodeURIComponent(String(e.parameter.lop).trim().toUpperCase())) : '';
      const ghUrl = 'https://sanginnova.github.io/trai-tim-mau-xanh/' + lopParam;
      return HtmlService.createHtmlOutput(
        '<meta http-equiv="refresh" content="0;url=' + ghUrl + '">' +
        '<p>Đang mở <a href="' + ghUrl + '">Triển lãm Trái Tim Màu Xanh</a>...</p>'
      );
    }
  }
  template.initialLop = (e && e.parameter && e.parameter.lop) ? String(e.parameter.lop).trim().toUpperCase() : '';
  return template.evaluate()
    .setTitle('Triển lãm Trái Tim Màu Xanh 2026 - CĐN số 1 BQP')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Nhận request POST JSON (text/plain tránh CORS preflight) từ GitHub Pages
 */
function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = req.fn;
    const args = Array.isArray(req.args) ? req.args : [];
    const allowed = {
      getPublicDashboardData: getPublicDashboardData,
      toggleVote: toggleVote,
      submitVote: toggleVote,
      authenticateJudge: authenticateJudge,
      submitJudgeScore: submitJudgeScore,
      getAdminSummary: getAdminSummary,
      syncDrivePresentations: syncDrivePresentations,
      updateArtworkMeta: updateArtworkMeta,
      uploadArtworkImage: uploadArtworkImage,
      updateBtcSettings: updateBtcSettings,
      getFullExportData: getFullExportData,
      saveJudgesList: saveJudgesList
    };
    if (!allowed[fn]) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, message: 'Hành động không hợp lệ: ' + fn }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const result = allowed[fn].apply(null, args);
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, message: 'Lỗi API: ' + err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * Khởi tạo cấu trúc Google Sheets nếu chưa có
 * Có thể chạy trực tiếp hàm này 1 lần trong Apps Script Editor để tạo trước các sheet.
 */
function initSystem() {
  ensureInitialized_();
  return { ok: true, message: 'Đã khởi tạo đầy đủ 5 sheet dữ liệu cho Triển lãm Trái tim màu xanh.' };
}

function ensureInitialized_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Sheet Cấu hình
  let cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  if (!cfgSheet) {
    cfgSheet = ss.insertSheet(SHEET_NAMES.CONFIG);
    cfgSheet.appendRow(['Tham_So', 'Gia_Tri', 'Mo_Ta']);
    cfgSheet.appendRow(['VOTE_OPEN', 'TRUE', 'Mở bình chọn online (TRUE/FALSE)']);
    cfgSheet.appendRow(['SHOW_LIVE_VOTES', 'TRUE', 'Hiển thị công khai số lượt bình chọn (TRUE/FALSE)']);
    cfgSheet.appendRow(['MAX_VOTES_PER_USER', 3, 'Số tác phẩm tối đa mỗi người được bình chọn']);
    cfgSheet.appendRow(['WEIGHT_BGK', 0.7, 'Tỷ trọng điểm Ban Giám Khảo (0.7 = 70%)']);
    cfgSheet.appendRow(['WEIGHT_VOTE', 0.3, 'Tỷ trọng điểm Bình chọn online (0.3 = 30%)']);
    cfgSheet.appendRow(['ADMIN_PIN', '686868', 'Mã PIN Ban Tổ Chức / Tổ Thư Ký']);
    cfgSheet.appendRow(['VOTE_START_AT', '', 'Ngày giờ mở cổng bình chọn (YYYY-MM-DDTHH:mm, giờ VN)']);
    cfgSheet.appendRow(['VOTE_END_AT', '', 'Ngày giờ đóng cổng bình chọn (YYYY-MM-DDTHH:mm, giờ VN)']);
    cfgSheet.appendRow(['RANKING_TOP_N', 5, 'Số lớp hiển thị trên Bảng xếp hạng công khai']);
    styleHeader_(cfgSheet, 3);
  }

  // 2. Sheet Danh sách Giám khảo
  let judgeSheet = ss.getSheetByName(SHEET_NAMES.JUDGES);
  if (!judgeSheet) {
    judgeSheet = ss.insertSheet(SHEET_NAMES.JUDGES);
    judgeSheet.appendRow(['STT', 'Ho_Ten_BGK', 'Chuc_Vu', 'Ma_PIN']);
    judgeSheet.appendRow([1, 'Nguyễn Thị Cẩm Vân', 'Bí thư Đoàn trường', '2026']);
    judgeSheet.appendRow([2, 'Dương Thị Thoa', 'Giám đốc Trung tâm GD và ĐT VH', '2026']);
    judgeSheet.appendRow([3, 'Hoàng Vũ Vân Hoa', 'Bí thư LCĐ', '2026']);
    judgeSheet.getRange(2, 4, 3, 1).setNumberFormat('@');
    styleHeader_(judgeSheet, 4);
  }

  // 3. Sheet Tác phẩm (35 lớp)
  let artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
  if (!artSheet) {
    artSheet = ss.insertSheet(SHEET_NAMES.ARTWORKS);
    artSheet.appendRow([
      'STT', 'Lop', 'Khoi', 'Hinh_Thuc', 'Ten_Tac_Pham',
      'Tom_Tat', 'Link_Anh', 'Link_Thuyet_Minh',
      'Luot_Binh_Chon', 'Diem_BGK_TB', 'Diem_Tong_Hop'
    ]);
    const rows = INITIAL_ARTWORKS.map(item => {
      const p = OFFICIAL_PRESENTATIONS_2026[item.lop] || {};
      return [
        item.stt, item.lop, item.khoi, item.hinhthuc, item.tentacpham,
        p.text || '', '', p.link || '', 0, 0, 0
      ];
    });
    artSheet.getRange(2, 1, rows.length, 11).setValues(rows);
    styleHeader_(artSheet, 11);
  }

  // 4. Sheet Bình chọn khán giả
  let voteSheet = ss.getSheetByName(SHEET_NAMES.VOTES);
  if (!voteSheet) {
    voteSheet = ss.insertSheet(SHEET_NAMES.VOTES);
    voteSheet.appendRow(['Thoi_Gian', 'Lop', 'Vai_Tro', 'Ho_Ten', 'Don_Vi_SDT', 'Device_Token', 'Ghi_Chu']);
    styleHeader_(voteSheet, 7);
  }

  // 5. Sheet Điểm Ban Giám Khảo
  let scoreSheet = ss.getSheetByName(SHEET_NAMES.SCORES);
  if (!scoreSheet) {
    scoreSheet = ss.insertSheet(SHEET_NAMES.SCORES);
    scoreSheet.appendRow([
      'Thoi_Gian', 'Ten_BGK', 'Lop',
      'TC1_ChuDe_30', 'TC2_NgheThuat_25', 'TC3_SangTao_20',
      'TC4_ThuyetMinh_15', 'TC5_TapThe_10', 'Tong_Diem', 'Nhan_Xet'
    ]);
    styleHeader_(scoreSheet, 10);
  }
}

function styleHeader_(sheet, numCols) {
  const rng = sheet.getRange(1, 1, 1, numCols);
  rng.setBackground('#0F5132').setFontColor('#FFFFFF').setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function formatDateTimeLocal_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    return Utilities.formatDate(val, 'Asia/Ho_Chi_Minh', "yyyy-MM-dd'T'HH:mm");
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}/.test(s)) return s.slice(0, 16);
  if (/^\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}/.test(s)) return s.slice(0, 10) + 'T' + s.slice(11, 16);
  return '';
}

function parseVnDateTime_(str) {
  const s = formatDateTimeLocal_(str);
  if (!s) return null;
  const d = new Date(s + ':00+07:00');
  return isNaN(d.getTime()) ? null : d;
}

function formatVnDisplay_(str) {
  const s = formatDateTimeLocal_(str);
  if (!s) return '';
  const parts = s.split('T');
  const dParts = parts[0].split('-');
  return parts[1] + ' ngày ' + dParts[2] + '/' + dParts[1] + '/' + dParts[0];
}

function computeVoteStatus_(cfg) {
  if (!cfg.voteOpen) {
    return {
      effectiveVoteOpen: false,
      code: 'MANUAL_CLOSED',
      message: 'Cổng bình chọn đang tạm đóng theo quyết định của Ban Tổ chức.'
    };
  }
  const now = new Date();
  const startDt = parseVnDateTime_(cfg.voteStartAt);
  const endDt = parseVnDateTime_(cfg.voteEndAt);

  if (startDt && now.getTime() < startDt.getTime()) {
    return {
      effectiveVoteOpen: false,
      code: 'NOT_STARTED',
      message: 'Cổng bình chọn chưa mở. Thời gian mở: ' + formatVnDisplay_(cfg.voteStartAt) + '.'
    };
  }
  if (endDt && now.getTime() > endDt.getTime()) {
    return {
      effectiveVoteOpen: false,
      code: 'ENDED',
      message: 'Cổng bình chọn đã kết thúc lúc ' + formatVnDisplay_(cfg.voteEndAt) + '.'
    };
  }
  return {
    effectiveVoteOpen: true,
    code: 'OPEN',
    message: endDt
      ? ('Cổng bình chọn đang mở (đến ' + formatVnDisplay_(cfg.voteEndAt) + ').')
      : 'Cổng bình chọn đang mở.'
  };
}

function getConfig_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const values = cfgSheet.getDataRange().getValues();
  const cfg = {};
  for (let i = 1; i < values.length; i++) {
    const k = String(values[i][0]).trim();
    const v = values[i][1];
    if (k) cfg[k] = v;
  }
  const result = {
    voteOpen: String(cfg.VOTE_OPEN).toUpperCase() !== 'FALSE',
    showLiveVotes: String(cfg.SHOW_LIVE_VOTES).toUpperCase() !== 'FALSE',
    maxVotesPerUser: Number(cfg.MAX_VOTES_PER_USER) || 3,
    weightBgk: Number(cfg.WEIGHT_BGK) || 0.7,
    weightVote: Number(cfg.WEIGHT_VOTE) || 0.3,
    adminPin: String(cfg.ADMIN_PIN || '686868').trim(),
    voteStartAt: formatDateTimeLocal_(cfg.VOTE_START_AT),
    voteEndAt: formatDateTimeLocal_(cfg.VOTE_END_AT),
    rankingTopN: Math.min(35, Math.max(1, Math.round(Number(cfg.RANKING_TOP_N) || 5)))
  };
  const st = computeVoteStatus_(result);
  result.effectiveVoteOpen = st.effectiveVoteOpen;
  result.voteStatusCode = st.code;
  result.voteStatusMessage = st.message;
  return result;
}

/**
 * Tải dữ liệu khởi tạo cho Web App (Public data: không trả về PIN hay danh sách SĐT người bình chọn)
 */
function getPublicDashboardData(deviceToken) {
  ensureInitialized_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig_();

  const artRows = ss.getSheetByName(SHEET_NAMES.ARTWORKS).getDataRange().getValues();
  const artworks = [];
  for (let i = 1; i < artRows.length; i++) {
    const r = artRows[i];
    if (!r[1]) continue;
    artworks.push({
      stt: Number(r[0]),
      lop: String(r[1]).trim(),
      khoi: String(r[2]).trim(),
      hinhthuc: String(r[3]).trim(),
      tentacpham: String(r[4] || '').trim(),
      tomtat: String(r[5] || '').trim(),
      linkAnh: normalizeDriveImageUrl_(String(r[6] || '').trim()),
      linkThuyetMinh: String(r[7] || '').trim(),
      votes: cfg.showLiveVotes ? (Number(r[8]) || 0) : null
    });
  }

  const judgeRows = ss.getSheetByName(SHEET_NAMES.JUDGES).getDataRange().getValues();
  const judges = [];
  for (let i = 1; i < judgeRows.length; i++) {
    if (judgeRows[i][1]) {
      judges.push({
        name: String(judgeRows[i][1]).trim(),
        role: String(judgeRows[i][2] || 'BGK').trim()
      });
    }
  }

  // Đồng bộ các tác phẩm thiết bị này đã bình chọn từ Sheet Binh_Chon
  const myVotedClasses = [];
  const cleanToken = String(deviceToken || '').trim();
  if (cleanToken) {
    const voteRows = ss.getSheetByName(SHEET_NAMES.VOTES).getDataRange().getValues();
    for (let i = 1; i < voteRows.length; i++) {
      if (String(voteRows[i][5] || '').trim() === cleanToken) {
        const vLop = String(voteRows[i][1] || '').trim().toUpperCase();
        if (vLop && myVotedClasses.indexOf(vLop) === -1) {
          myVotedClasses.push(vLop);
        }
      }
    }
  }

  return {
    ok: true,
    config: {
      voteOpen: cfg.voteOpen,
      effectiveVoteOpen: cfg.effectiveVoteOpen,
      voteStatusCode: cfg.voteStatusCode,
      voteStatusMessage: cfg.voteStatusMessage,
      voteStartAt: cfg.voteStartAt,
      voteEndAt: cfg.voteEndAt,
      showLiveVotes: cfg.showLiveVotes,
      maxVotesPerUser: cfg.maxVotesPerUser,
      rankingTopN: cfg.rankingTopN,
      weightBgk: cfg.weightBgk,
      weightVote: cfg.weightVote
    },
    artworks: artworks,
    judges: judges,
    myVotedClasses: myVotedClasses,
    driveFolderUrl: 'https://drive.google.com/drive/folders/' + DRIVE_FOLDER_ID
  };
}

function normalizeDriveImageUrl_(url) {
  if (!url) return '';
  const m = url.match(/\/d\/([a-zA-Z0-9_-]+)/) || url.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (m && url.indexOf('drive.google.com') !== -1) {
    return 'https://lh3.googleusercontent.com/d/' + m[1];
  }
  return url;
}

/**
 * Xử lý bình chọn / bỏ bình chọn trực tiếp (ấn 1 lần để chọn, ấn lần 2 để bỏ chọn)
 */
function toggleVote(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureInitialized_();
    const cfg = getConfig_();
    if (!cfg.effectiveVoteOpen) {
      return { ok: false, message: cfg.voteStatusMessage || 'Cổng bình chọn hiện đang đóng.' };
    }

    const lop = String(payload.lop || '').trim().toUpperCase();
    const vaiTro = String(payload.vaiTro || 'Khách / Học sinh').trim();
    const hoTen = String(payload.hoTen || '').trim();
    const donViSdt = String(payload.donViSdt || '').trim();
    const deviceToken = String(payload.deviceToken || '').trim();

    if (!lop || !deviceToken) {
      return { ok: false, message: 'Không xác định được mã thiết bị điện thoại. Vui lòng bật Cookie/Bộ nhớ trình duyệt.' };
    }

    const maxVotes = Math.min(35, Math.max(1, Math.round(Number(cfg.maxVotesPerUser) || 3)));
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const voteSheet = ss.getSheetByName(SHEET_NAMES.VOTES);
    const voteRows = voteSheet.getDataRange().getValues();

    let votedClasses = [];
    let matchedRowIdx = -1;
    let totalLopVotes = 0;

    for (let i = 1; i < voteRows.length; i++) {
      const rLop = String(voteRows[i][1]).trim().toUpperCase();
      if (rLop === lop) totalLopVotes++;

      const rToken = String(voteRows[i][5] || '').trim();
      if (rToken === deviceToken) {
        if (votedClasses.indexOf(rLop) === -1) {
          votedClasses.push(rLop);
        }
        if (rLop === lop) {
          matchedRowIdx = i + 1; // 1-based sheet row
        }
      }
    }

    // Ấn lần 2: Bỏ bình chọn
    if (matchedRowIdx > 0) {
      voteSheet.deleteRow(matchedRowIdx);
      recalculateTotals_();
      const remaining = votedClasses.filter(c => c !== lop);
      return {
        ok: true,
        action: 'removed',
        lop: lop,
        message: 'Đã bỏ bình chọn tác phẩm lớp ' + lop + ' (' + remaining.length + '/' + maxVotes + ' phiếu).',
        usedVotes: remaining.length,
        maxVotes: maxVotes,
        votedClasses: remaining,
        newVotes: Math.max(0, totalLopVotes - 1)
      };
    }

    // Ấn lần 1: Mỗi điện thoại tối đa 3 phiếu cho 3 tác phẩm
    if (votedClasses.length >= maxVotes) {
      return {
        ok: false,
        message: 'Mỗi điện thoại chỉ được bình chọn tối đa ' + maxVotes + ' phiếu cho ' + maxVotes + ' tác phẩm (' + votedClasses.join(', ') + '). Hãy nhấn lại vào lớp đã chọn để bỏ chọn nếu muốn đổi!'
      };
    }

    voteSheet.appendRow([
      new Date(),
      lop,
      vaiTro,
      hoTen || 'Bình chọn trực tiếp',
      donViSdt || deviceToken,
      deviceToken,
      String(payload.ghiChu || '').trim()
    ]);

    recalculateTotals_();
    const updatedList = votedClasses.concat([lop]);

    return {
      ok: true,
      action: 'added',
      lop: lop,
      message: 'Đã bình chọn cho tác phẩm lớp ' + lop + ' (' + updatedList.length + '/' + maxVotes + ' phiếu)!',
      usedVotes: updatedList.length,
      maxVotes: maxVotes,
      votedClasses: updatedList,
      newVotes: totalLopVotes + 1
    };
  } finally {
    lock.releaseLock();
  }
}

function submitVote(payload) {
  return toggleVote(payload);
}

/**
 * Xác thực Giám khảo & lấy danh sách điểm giám khảo này đã chấm
 */
function authenticateJudge(judgeName, pin) {
  ensureInitialized_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const judgeRows = ss.getSheetByName(SHEET_NAMES.JUDGES).getDataRange().getValues();

  let valid = false;
  let role = '';
  for (let i = 1; i < judgeRows.length; i++) {
    if (String(judgeRows[i][1]).trim() === String(judgeName).trim() &&
        String(judgeRows[i][3]).trim() === String(pin).trim()) {
      valid = true;
      role = String(judgeRows[i][2] || 'BGK').trim();
      break;
    }
  }

  if (!valid) {
    return { ok: false, message: 'Sai mã PIN giám khảo. Vui lòng kiểm tra lại với Tổ Thư ký.' };
  }

  const scoreRows = ss.getSheetByName(SHEET_NAMES.SCORES).getDataRange().getValues();
  const myScores = {};
  for (let i = 1; i < scoreRows.length; i++) {
    if (String(scoreRows[i][1]).trim() === String(judgeName).trim()) {
      const lop = String(scoreRows[i][2]).trim().toUpperCase();
      myScores[lop] = {
        tc1: Number(scoreRows[i][3]) || 0,
        tc2: Number(scoreRows[i][4]) || 0,
        tc3: Number(scoreRows[i][5]) || 0,
        tc4: Number(scoreRows[i][6]) || 0,
        tc5: Number(scoreRows[i][7]) || 0,
        tong: Number(scoreRows[i][8]) || 0,
        nhanXet: String(scoreRows[i][9] || '')
      };
    }
  }

  return {
    ok: true,
    judgeName: judgeName,
    role: role,
    myScores: myScores
  };
}

/**
 * Lưu điểm chấm của Ban Giám Khảo
 */
function submitJudgeScore(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureInitialized_();
    const auth = authenticateJudge(payload.judgeName, payload.pin);
    if (!auth.ok) return auth;

    const lop = String(payload.lop || '').trim().toUpperCase();
    const tc1 = Math.min(30, Math.max(0, Number(payload.tc1) || 0));
    const tc2 = Math.min(25, Math.max(0, Number(payload.tc2) || 0));
    const tc3 = Math.min(20, Math.max(0, Number(payload.tc3) || 0));
    const tc4 = Math.min(15, Math.max(0, Number(payload.tc4) || 0));
    const tc5 = Math.min(10, Math.max(0, Number(payload.tc5) || 0));
    const tong = tc1 + tc2 + tc3 + tc4 + tc5;
    const nhanXet = String(payload.nhanXet || '').trim();

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const scoreSheet = ss.getSheetByName(SHEET_NAMES.SCORES);
    const rows = scoreSheet.getDataRange().getValues();

    let foundRow = -1;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]).trim() === String(payload.judgeName).trim() &&
          String(rows[i][2]).trim().toUpperCase() === lop) {
        foundRow = i + 1;
        break;
      }
    }

    const rowData = [new Date(), payload.judgeName, lop, tc1, tc2, tc3, tc4, tc5, tong, nhanXet];
    if (foundRow > 0) {
      scoreSheet.getRange(foundRow, 1, 1, 10).setValues([rowData]);
    } else {
      scoreSheet.appendRow(rowData);
    }

    recalculateTotals_();

    return {
      ok: true,
      message: 'Đã lưu điểm lớp ' + lop + ' (' + tong + '/100 điểm).',
      saved: { lop: lop, tc1: tc1, tc2: tc2, tc3: tc3, tc4: tc4, tc5: tc5, tong: tong, nhanXet: nhanXet }
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Tính lại toàn bộ Lượt bình chọn, Điểm TB BGK và Điểm Tổng hợp vào sheet Tac_Pham
 */
function recalculateTotals_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig_();
  const artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
  const voteRows = ss.getSheetByName(SHEET_NAMES.VOTES).getDataRange().getValues();
  const scoreRows = ss.getSheetByName(SHEET_NAMES.SCORES).getDataRange().getValues();

  const voteCounts = {};
  for (let i = 1; i < voteRows.length; i++) {
    const lop = String(voteRows[i][1]).trim().toUpperCase();
    if (lop) voteCounts[lop] = (voteCounts[lop] || 0) + 1;
  }

  const scoreSums = {};
  const scoreCounts = {};
  for (let i = 1; i < scoreRows.length; i++) {
    const lop = String(scoreRows[i][2]).trim().toUpperCase();
    const pts = Number(scoreRows[i][8]) || 0;
    if (lop) {
      scoreSums[lop] = (scoreSums[lop] || 0) + pts;
      scoreCounts[lop] = (scoreCounts[lop] || 0) + 1;
    }
  }

  let maxVotes = 0;
  Object.keys(voteCounts).forEach(k => {
    if (voteCounts[k] > maxVotes) maxVotes = voteCounts[k];
  });

  const artRange = artSheet.getDataRange();
  const artVals = artRange.getValues();
  const updates = [];

  for (let i = 1; i < artVals.length; i++) {
    const lop = String(artVals[i][1]).trim().toUpperCase();
    const vCount = voteCounts[lop] || 0;
    const sCnt = scoreCounts[lop] || 0;
    const bgkAvg = sCnt > 0 ? Math.round((scoreSums[lop] / sCnt) * 100) / 100 : 0;
    const voteScaled = maxVotes > 0 ? (vCount / maxVotes) * 100 : 0;
    const finalScore = Math.round((bgkAvg * cfg.weightBgk + voteScaled * cfg.weightVote) * 100) / 100;
    updates.push([vCount, bgkAvg, finalScore]);
  }

  if (updates.length > 0) {
    artSheet.getRange(2, 9, updates.length, 3).setValues(updates);
  }
}

/**
 * Lấy bảng tổng hợp kết quả đầy đủ (Yêu cầu PIN BTC / Thư ký)
 */
function getAdminSummary(adminPin) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  recalculateTotals_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const artRows = ss.getSheetByName(SHEET_NAMES.ARTWORKS).getDataRange().getValues();
  const scoreRows = ss.getSheetByName(SHEET_NAMES.SCORES).getDataRange().getValues();

  const judgeCountMap = {};
  for (let i = 1; i < scoreRows.length; i++) {
    const lop = String(scoreRows[i][2]).trim().toUpperCase();
    if (lop) judgeCountMap[lop] = (judgeCountMap[lop] || 0) + 1;
  }

  const rows = [];
  for (let i = 1; i < artRows.length; i++) {
    const r = artRows[i];
    if (!r[1]) continue;
    const lop = String(r[1]).trim().toUpperCase();
    rows.push({
      stt: Number(r[0]),
      lop: lop,
      khoi: String(r[2]).trim(),
      hinhthuc: String(r[3]).trim(),
      tentacpham: String(r[4] || '').trim(),
      tomtat: String(r[5] || '').trim(),
      linkAnh: normalizeDriveImageUrl_(String(r[6] || '').trim()),
      linkThuyetMinh: String(r[7] || '').trim(),
      votes: Number(r[8]) || 0,
      bgkAvg: Number(r[9]) || 0,
      finalScore: Number(r[10]) || 0,
      judgeCount: judgeCountMap[lop] || 0
    });
  }

  const judgeRows = ss.getSheetByName(SHEET_NAMES.JUDGES).getDataRange().getValues();
  const judges = [];
  for (let i = 1; i < judgeRows.length; i++) {
    if (judgeRows[i][1]) {
      judges.push({
        name: String(judgeRows[i][1]).trim(),
        role: String(judgeRows[i][2] || '').trim(),
        pin: String(judgeRows[i][3] || '').trim()
      });
    }
  }

  return { ok: true, rows: rows, judges: judges };
}

/**
 * Tự động quét thư mục Google Drive nộp bài để gắn Link Thuyết minh & Ảnh theo tên lớp
 */
function findClassFromDriveName_(nameStr, classList) {
  let upper = String(nameStr || '').toUpperCase().replace(/\b10A(\d+)/g, '10D$1');
  for (let c = 0; c < classList.length; c++) {
    const target = classList[c];
    const regex = new RegExp('(^|[^A-Z0-9])' + target.lop + '([^0-9]|$)');
    if (regex.test(upper)) return target;
  }
  return null;
}

function syncDrivePresentations(adminPin) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  const rootFolder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
  const artVals = artSheet.getDataRange().getValues();

  // Sắp xếp danh sách lớp theo độ dài giảm dần (để khớp 10D10 trước 10D1)
  const classList = [];
  for (let i = 1; i < artVals.length; i++) {
    const lop = String(artVals[i][1]).trim().toUpperCase();
    if (lop) classList.push({ rowIdx: i + 1, lop: lop });
  }
  classList.sort((a, b) => b.lop.length - a.lop.length);

  let matchedDocs = 0;
  let matchedImgs = 0;

  function processFile_(file, forcedTarget) {
    const fname = file.getName().toUpperCase();
    const mime = file.getMimeType();
    const url = 'https://drive.google.com/file/d/' + file.getId() + '/view';
    const target = forcedTarget || findClassFromDriveName_(fname, classList);
    if (!target) return;

    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {}

    const looksLikeDoc = mime.indexOf('image/') !== 0 || /THUYET|PHIEU|GIOI_THIEU|PRESENTATION/i.test(fname);
    if (!looksLikeDoc && mime.indexOf('image/') === 0) {
      artSheet.getRange(target.rowIdx, 7).setValue(normalizeDriveImageUrl_(url));
      matchedImgs++;
    } else {
      artSheet.getRange(target.rowIdx, 8).setValue(url);
      matchedDocs++;
    }
  }

  const rootFiles = rootFolder.getFiles();
  while (rootFiles.hasNext()) {
    processFile_(rootFiles.next(), null);
  }

  const subFolders = rootFolder.getFolders();
  while (subFolders.hasNext()) {
    const sf = subFolders.next();
    const folderTarget = findClassFromDriveName_(sf.getName(), classList);
    const subFiles = sf.getFiles();
    while (subFiles.hasNext()) {
      processFile_(subFiles.next(), folderTarget);
    }
  }

  const imported = applyOfficialPresentations_(false);

  return {
    ok: true,
    message: 'Đồng bộ hoàn tất: gắn ' + matchedDocs + ' link thuyết minh Drive, ' + matchedImgs + ' ảnh và cập nhật ' + imported.updatedCount + ' bài thuyết minh.'
  };
}

/**
 * Cập nhật nhanh thông tin 1 tác phẩm từ trang Quản trị BTC
 */
function updateArtworkMeta(adminPin, item) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  const lop = String(item.lop || '').trim().toUpperCase();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
  const artVals = artSheet.getDataRange().getValues();

  for (let i = 1; i < artVals.length; i++) {
    if (String(artVals[i][1]).trim().toUpperCase() === lop) {
      if (item.hinhthuc !== undefined) artSheet.getRange(i + 1, 4).setValue(String(item.hinhthuc).trim());
      if (item.tentacpham !== undefined) artSheet.getRange(i + 1, 5).setValue(String(item.tentacpham).trim());
      if (item.tomtat !== undefined) artSheet.getRange(i + 1, 6).setValue(String(item.tomtat).trim());
      if (item.linkAnh !== undefined) artSheet.getRange(i + 1, 7).setValue(normalizeDriveImageUrl_(String(item.linkAnh).trim()));
      if (item.linkThuyetMinh !== undefined) artSheet.getRange(i + 1, 8).setValue(String(item.linkThuyetMinh).trim());
      return { ok: true, message: 'Đã cập nhật thông tin lớp ' + lop + '.' };
    }
  }
  return { ok: false, message: 'Không tìm thấy lớp ' + lop };
}

/**
 * Tải ảnh vẽ / báo tường trực tiếp từ máy quản trị lên Google Drive và gắn vào lớp
 */
function uploadArtworkImage(adminPin, lop, base64Data, mimeType, fileName) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  const targetLop = String(lop || '').trim().toUpperCase();
  if (!targetLop || !base64Data) {
    return { ok: false, message: 'Thiếu dữ liệu ảnh hoặc mã lớp.' };
  }

  let cleanBase64 = String(base64Data);
  const commaIdx = cleanBase64.indexOf(',');
  if (commaIdx !== -1) {
    cleanBase64 = cleanBase64.slice(commaIdx + 1);
  }

  const mime = String(mimeType || 'image/jpeg').trim();
  const ext = mime.indexOf('png') !== -1 ? 'png' : mime.indexOf('webp') !== -1 ? 'webp' : 'jpg';
  const safeName = targetLop + '_TacPham_' + Date.now() + '.' + ext;
  const bytes = Utilities.base64Decode(cleanBase64);
  const blob = Utilities.newBlob(bytes, mime, safeName);

  const folderName = 'Anh_Tac_Pham_Trai_Tim_Mau_Xanh_2026';
  let folder = null;
  try {
    const ssFile = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
    const parents = ssFile.getParents();
    const parentFolder = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
    const existing = parentFolder.getFoldersByName(folderName);
    folder = existing.hasNext() ? existing.next() : parentFolder.createFolder(folderName);
  } catch (e) {
    const existing = DriveApp.getRootFolder().getFoldersByName(folderName);
    folder = existing.hasNext() ? existing.next() : DriveApp.getRootFolder().createFolder(folderName);
  }

  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {}

  const imageUrl = 'https://lh3.googleusercontent.com/d/' + file.getId() + '=w1200';

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
  const artVals = artSheet.getDataRange().getValues();
  for (let i = 1; i < artVals.length; i++) {
    if (String(artVals[i][1]).trim().toUpperCase() === targetLop) {
      artSheet.getRange(i + 1, 7).setValue(imageUrl);
      return {
        ok: true,
        lop: targetLop,
        imageUrl: imageUrl,
        message: 'Đã tải lên và gắn ảnh tác phẩm cho lớp ' + targetLop + '!'
      };
    }
  }
  return { ok: false, message: 'Không tìm thấy lớp ' + targetLop + ' trong bảng.' };
}

/**
 * Cập nhật thiết lập bình chọn từ Bảng Điều Khiển BTC (Số lần bình chọn / điện thoại, Mở/Đóng cổng, Ẩn/Hiện số phiếu)
 */
function updateBtcSettings(adminPin, settings) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  const maxVotes = Math.min(35, Math.max(1, Math.round(Number(settings.maxVotesPerUser) || 3)));
  const rankingTopN = Math.min(35, Math.max(1, Math.round(Number(settings.rankingTopN) || 5)));
  const voteOpenStr = settings.voteOpen === false || String(settings.voteOpen).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE';
  const showLiveStr = settings.showLiveVotes === false || String(settings.showLiveVotes).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE';
  const voteStartAt = formatDateTimeLocal_(settings.voteStartAt || '');
  const voteEndAt = formatDateTimeLocal_(settings.voteEndAt || '');

  const startDt = parseVnDateTime_(voteStartAt);
  const endDt = parseVnDateTime_(voteEndAt);
  if (startDt && endDt && endDt.getTime() <= startDt.getTime()) {
    return { ok: false, message: 'Ngày giờ đóng cổng phải sau ngày giờ mở cổng bình chọn!' };
  }

  const updates = {
    MAX_VOTES_PER_USER: maxVotes,
    RANKING_TOP_N: rankingTopN,
    VOTE_OPEN: voteOpenStr,
    SHOW_LIVE_VOTES: showLiveStr,
    VOTE_START_AT: voteStartAt,
    VOTE_END_AT: voteEndAt
  };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const rows = cfgSheet.getDataRange().getValues();

  Object.keys(updates).forEach(key => {
    let found = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === key) {
        const cell = cfgSheet.getRange(i + 1, 2);
        if (key === 'VOTE_START_AT' || key === 'VOTE_END_AT') cell.setNumberFormat('@');
        cell.setValue(updates[key]);
        found = true;
        break;
      }
    }
    if (!found) {
      cfgSheet.appendRow([key, updates[key], 'Cấu hình BTC']);
      if (key === 'VOTE_START_AT' || key === 'VOTE_END_AT') {
        cfgSheet.getRange(cfgSheet.getLastRow(), 2).setNumberFormat('@');
      }
    }
  });

  const newCfg = getConfig_();
  return {
    ok: true,
    config: {
      voteOpen: newCfg.voteOpen,
      effectiveVoteOpen: newCfg.effectiveVoteOpen,
      voteStatusCode: newCfg.voteStatusCode,
      voteStatusMessage: newCfg.voteStatusMessage,
      voteStartAt: newCfg.voteStartAt,
      voteEndAt: newCfg.voteEndAt,
      showLiveVotes: newCfg.showLiveVotes,
      maxVotesPerUser: newCfg.maxVotesPerUser,
      rankingTopN: newCfg.rankingTopN,
      weightBgk: newCfg.weightBgk,
      weightVote: newCfg.weightVote
    },
    message: 'Đã lưu cấu hình! ' + newCfg.voteStatusMessage + ' (Tối đa ' + newCfg.maxVotesPerUser + ' tác phẩm/điện thoại).'
  };
}

/**
 * Xuất toàn bộ dữ liệu tổng hợp & chi tiết BGK/Bình chọn cho file Excel (.xlsx)
 */
function getFullExportData(adminPin) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  recalculateTotals_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';

  const summaryRes = getAdminSummary(adminPin);
  if (!summaryRes.ok) return summaryRes;

  const scoreRows = ss.getSheetByName(SHEET_NAMES.SCORES).getDataRange().getValues();
  const judgeDetails = [];
  for (let i = 1; i < scoreRows.length; i++) {
    const r = scoreRows[i];
    if (!r[1]) continue;
    const dt = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm:ss') : String(r[0] || '');
    judgeDetails.push({
      thoiGian: dt,
      giamKhao: String(r[1]).trim(),
      lop: String(r[2]).trim().toUpperCase(),
      tc1: Number(r[3]) || 0,
      tc2: Number(r[4]) || 0,
      tc3: Number(r[5]) || 0,
      tc4: Number(r[6]) || 0,
      tc5: Number(r[7]) || 0,
      tong: Number(r[8]) || 0,
      nhanXet: String(r[9] || '').trim()
    });
  }

  const voteRows = ss.getSheetByName(SHEET_NAMES.VOTES).getDataRange().getValues();
  const voteDetails = [];
  for (let i = 1; i < voteRows.length; i++) {
    const r = voteRows[i];
    if (!r[1]) continue;
    const dt = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm:ss') : String(r[0] || '');
    voteDetails.push({
      thoiGian: dt,
      lop: String(r[1]).trim().toUpperCase(),
      vaiTro: String(r[2] || '').trim(),
      hoTen: String(r[3] || '').trim(),
      donViSdt: String(r[4] || '').trim(),
      ghiChu: String(r[6] || '').trim()
    });
  }

  return {
    ok: true,
    config: {
      maxVotesPerUser: cfg.maxVotesPerUser,
      rankingTopN: cfg.rankingTopN,
      weightBgk: cfg.weightBgk,
      weightVote: cfg.weightVote
    },
    summary: summaryRes.rows,
    judgeDetails: judgeDetails,
    voteDetails: voteDetails
  };
}

/**
 * Lưu danh sách Ban Giám Khảo & Mã PIN từ Bảng Điều Khiển BTC vào sheet DS_BGK
 */
function saveJudgesList(adminPin, judgesList) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  if (!Array.isArray(judgesList) || judgesList.length === 0) {
    return { ok: false, message: 'Danh sách Ban Giám Khảo phải có ít nhất 1 thành viên.' };
  }

  const cleanList = [];
  for (let i = 0; i < judgesList.length; i++) {
    const j = judgesList[i] || {};
    const name = String(j.name || '').trim();
    const role = String(j.role || 'Thành viên BGK').trim();
    const pin = String(j.pin || '').trim();
    if (!name || !pin) {
      return { ok: false, message: 'Vui lòng nhập đầy đủ Họ tên và Mã PIN cho tất cả Giám khảo (dòng ' + (i + 1) + ').' };
    }
    cleanList.push({ name: name, role: role, pin: pin });
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const judgeSheet = ss.getSheetByName(SHEET_NAMES.JUDGES);
  if (judgeSheet.getLastRow() > 1) {
    judgeSheet.deleteRows(2, judgeSheet.getLastRow() - 1);
  }

  const rows = cleanList.map((j, idx) => [idx + 1, j.name, j.role, j.pin]);
  const range = judgeSheet.getRange(2, 1, rows.length, 4);
  judgeSheet.getRange(2, 4, rows.length, 1).setNumberFormat('@');
  range.setValues(rows);

  return {
    ok: true,
    judges: cleanList,
    message: 'Đã lưu ' + cleanList.length + ' thành viên Ban Giám Khảo vào Google Sheets!'
  };
}

/**
 * Chạy 1 lần trong Apps Script Editor để đặt lại mã PIN BTC (686868), Top 5 BXH và 3 BGK chính thức (PIN 2026)
 */
function applyOfficialPresentations_(overwriteExisting) {
  ensureInitialized_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
  const artVals = artSheet.getDataRange().getValues();
  const titleMap = {};
  INITIAL_ARTWORKS.forEach(a => { titleMap[a.lop] = a.tentacpham || ''; });

  let updatedCount = 0;
  for (let i = 1; i < artVals.length; i++) {
    const lop = String(artVals[i][1] || '').trim().toUpperCase();
    if (!lop) continue;
    const rowIdx = i + 1;

    const curTitle = String(artVals[i][4] || '').trim();
    if (!curTitle && titleMap[lop]) {
      artSheet.getRange(rowIdx, 5).setValue(titleMap[lop]);
    }

    const p = OFFICIAL_PRESENTATIONS_2026[lop];
    if (!p) continue;

    const curText = String(artVals[i][5] || '').trim();
    const curLink = String(artVals[i][7] || '').trim();

    if (p.text && (overwriteExisting || !curText || curText.length < 180)) {
      artSheet.getRange(rowIdx, 6).setValue(p.text);
      updatedCount++;
    }
    if (p.link && (overwriteExisting || !curLink || curLink.indexOf('/folders/') !== -1)) {
      artSheet.getRange(rowIdx, 8).setValue(p.link);
    }
  }
  return { ok: true, updatedCount: updatedCount };
}

function importOfficialPresentations2026() {
  const res = applyOfficialPresentations_(true);
  return { ok: true, message: 'Đã chèn ' + res.updatedCount + ' bài thuyết minh chính thức vào Sheet Tac_Pham.' };
}

function setupOfficialConfig2026() {
  ensureInitialized_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const rows = cfgSheet.getDataRange().getValues();
  const targets = {
    ADMIN_PIN: '686868',
    RANKING_TOP_N: 5
  };
  Object.keys(targets).forEach(key => {
    let found = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === key) {
        const cell = cfgSheet.getRange(i + 1, 2);
        if (key === 'ADMIN_PIN') cell.setNumberFormat('@');
        cell.setValue(targets[key]);
        found = true;
        break;
      }
    }
    if (!found) {
      cfgSheet.appendRow([key, targets[key], 'Cấu hình BTC']);
      if (key === 'ADMIN_PIN') cfgSheet.getRange(cfgSheet.getLastRow(), 2).setNumberFormat('@');
    }
  });

  const judgeSheet = ss.getSheetByName(SHEET_NAMES.JUDGES);
  if (judgeSheet.getLastRow() > 1) {
    judgeSheet.deleteRows(2, judgeSheet.getLastRow() - 1);
  }
  const officialJudges = [
    [1, 'Nguyễn Thị Cẩm Vân', 'Bí thư Đoàn trường', '2026'],
    [2, 'Dương Thị Thoa', 'Giám đốc Trung tâm GD và ĐT VH', '2026'],
    [3, 'Hoàng Vũ Vân Hoa', 'Bí thư LCĐ', '2026']
  ];
  judgeSheet.getRange(2, 4, officialJudges.length, 1).setNumberFormat('@');
  judgeSheet.getRange(2, 1, officialJudges.length, 4).setValues(officialJudges);

  const presRes = applyOfficialPresentations_(true);

  return {
    ok: true,
    message: 'Đã cập nhật PIN BTC 686868, Top 5 BXH, 3 BGK (PIN 2026) và ' + presRes.updatedCount + ' bài thuyết minh!'
  };
}

function resetAdminPinDefault() {
  return setupOfficialConfig2026();
}
