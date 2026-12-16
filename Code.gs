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
  { stt: 20, lop: '11B3', khoi: '11', hinhthuc: 'Báo tường A0', tentacpham: 'Sắc xanh trên bục giảng' },
  { stt: 21, lop: '11B4', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Sắc màu áo lính - Sáng mãi niềm tin' },
  { stt: 22, lop: '11B5', khoi: '11', hinhthuc: 'Báo tường A0', tentacpham: 'Một đời áo lính – Một đời gieo chữ' },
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
  "10D1": { text: "Tên tác phẩm: HÀO KHÍ VIỆT NAM – VỮNG BƯỚC DƯỚI QUÂN KỲ\n\nHọc sinh tham gia:\n\nNgô Sỹ Long\n\nTrần Hùng Anh\n\nTống Quang Huy\n\nCùng với sự hỗ trợ của toàn bộ các thành viên khác trong lớp\n\nGVCN: Nguyễn Thị Thu Chang\n\nBÀI THUYẾT MINH\n\nCó những hình ảnh chỉ cần nhìn thấy đã khiến trái tim ta rung lên niềm tự hào. Có những âm thanh dù đã đi qua hàng nghìn năm lịch sử vẫn còn vang vọng mãi trong tâm thức mỗi người Việt Nam. Và có những con người đã dành cả tuổi thanh xuân, thậm chí hy sinh cả cuộc đời mình để đổi lấy độc lập, tự do và bình yên cho Tổ quốc.\n\nĐó chính là hình ảnh người chiến sĩ Quân đội nhân dân Việt Nam – những con người bình dị mà cao đẹp, những người luôn mang trong tim tình yêu Tổ quốc, trong trái tim là niềm tin, trong hành trang là lý tưởng và trên vai là trách nhiệm thiêng liêng với non sông đất nước.\n\nHướng tới kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, chúng em xin gửi tới quý thầy cô và các bạn bức tranh mang chủ đề:\n\n“HÀO KHÍ VIỆT NAM – VỮNG BƯỚC DƯỚI QUÂN KỲ”.\n\nĐây không chỉ là một bức tranh được tạo nên từ màu sắc và đường nét, mà còn là lời tri ân sâu sắc, là tình cảm yêu thương, lòng biết ơn và niềm tự hào của thế hệ trẻ đối với những người lính đã và đang ngày đêm bảo vệ Tổ quốc.\n\nTrước hết, hình ảnh chú bộ đội chính là điểm nhấn trung tâm của bức tranh. Khoác trên mình màu xanh áo lính, các anh mang vẻ đẹp của lòng dũng cảm, tinh thần kỷ luật, ý chí kiên cường và đức hy sinh cao cả. Màu áo ấy đã trở nên thân thuộc trong tâm trí mỗi người Việt Nam. Đó là màu áo của những người lính từng đi qua khói lửa chiến tranh, không tiếc máu xương để giành lại độc lập, tự do cho dân tộc. Đó cũng là màu áo của những người lính hôm nay đang ngày đêm canh giữ biên cương, hải đảo, giúp đỡ nhân dân khi thiên tai, bão lũ, góp phần giữ gìn cuộc sống bình yên cho quê hương.\n\nCác anh có thể là những người con xa gia đình, xa quê hương, gác lại những ước mơ riêng để thực hiện nhiệm vụ chung. Có những bước chân không ngại gian khó, có những đêm dài thức trắng nơi biên giới, hải đảo, có những hy sinh thầm lặng mà không phải ai cũng nhìn thấy. Nhưng dù ở bất cứ nơi đâu, người lính vẫn luôn giữ vững lời thề danh dự, một lòng trung thành với Đảng, với Tổ quốc và nhân dân.\n\nHình ảnh con rồng xuất hiện trong bức tranh là biểu tượng của cội nguồn dân tộc, gợi nhắc truyền thuyết Con Rồng cháu Tiên, nhắc nhớ mỗi chúng ta về dòng máu Lạc Hồng và truyền thống hàng nghìn năm dựng nước, giữ nước. Rồng còn tượng trưng cho sức mạnh, ý chí quật cường và khát vọng vươn lên của dân tộc Việt Nam. Trải qua bao thăng trầm lịch sử, đất nước ta vẫn hiên ngang đứng vững, con người Việt Nam vẫn kiên cường, đoàn kết và không khuất phục trước bất kỳ khó khăn, thử thách nào. Hình ảnh ấy như tiếp thêm sức mạnh cho người lính trên hành trình bảo vệ chủ quyền và toàn vẹn lãnh thổ thiêng liêng của Tổ quốc.\n\nHình ảnh hoa sen mang đến cho bức tranh một vẻ đẹp dịu dàng, thanh khiết mà sâu lắng. Hoa sen tượng trưng cho phẩm chất cao đẹp của con người Việt Nam: giản dị, chân thành, kiên cường và giàu lòng nhân ái. Sen mọc lên từ bùn đất nhưng vẫn tỏa hương thơm ngát, cũng như người lính dù trải qua bao gian khổ, thử thách vẫn giữ trọn phẩm chất cao quý, tình yêu thương đồng đội và tình cảm gắn bó với nhân dân. Hoa sen còn gửi gắm ước vọng về một đất nước hòa bình, nơi trẻ em được cắp sách đến trường, mọi người được sống trong hạnh phúc và không còn tiếng bom đạn chiến tranh.\n\nĐặc biệt, hình ảnh trống đồng Đông Sơn là biểu tượng thiêng liêng của nền văn minh Việt cổ, của lịch sử và bản sắc văn hóa dân tộc. Những hoa văn trên mặt trống không chỉ thể hiện đời sống lao động, sinh hoạt và tín ngưỡng của cha ông mà còn gợi nhắc tinh thần đoàn kết, sức mạnh cộng đồng và ý chí dựng xây đất nước. Âm vang trống đồng như tiếng gọi từ ngàn xưa vọng về hiện tại, nhắc nhở mỗi người Việt Nam rằng: chúng ta được sinh ra từ một dân tộc có truyền thống lịch sử hào hùng, được lớn lên trên mảnh đất thấm đẫm mồ hôi, công sức và cả máu xương của biết bao thế hệ cha anh.\n\nBốn hình ảnh – một ý nghĩa. Chú bộ đội đại diện cho tinh thần bảo vệ Tổ quốc; con rồng tượng trưng cho sức mạnh và khát vọng dân tộc; hoa sen thể hiện phẩm chất cao đẹp của con người Việt Nam; trống đồng nhắc nhớ về cội nguồn và truyền thống lịch sử. Tất cả hòa quyện, tạo nên một bức tranh vừa mang vẻ đẹp truyền thống, vừa thể hiện khí thế hào hùng của dân tộc trong thời đại mới.\n\nChúng ta đang được sống trong hòa bình, được học tập dưới mái trường, được vui chơi bên gia đình và bạn bè. Nhưng có lẽ đôi khi chúng ta chưa thực sự hiểu hết giá trị của hai tiếng “hòa bình”. Bởi để có được cuộc sống bình yên hôm nay, biết bao thế hệ cha anh đã phải đánh đổi bằng tuổi trẻ, mồ hôi, nước mắt và cả sự hy sinh của mình.\n\nNgày 22/12 không chỉ là dịp để chúng ta ôn lại truyền thống vẻ vang của Quân đội nhân dân Việt Nam, mà còn là dịp để mỗi người tự nhắc nhở mình về trách nhiệm đối với quê hương, đất nước.\n\nLà thế hệ trẻ hôm nay, chúng em hiểu rằng lòng yêu nước không nhất thiết phải bắt đầu từ những điều lớn lao. Lòng yêu nước có thể bắt đầu từ việc chăm chỉ học tập, rèn luyện đạo đức, sống có kỷ luật, biết yêu thương, đoàn kết, giúp đỡ mọi người và có trách nhiệm với cộng đồng. Đối với học sinh trong môi trường giáo dục nghề nghiệp mang truyền thống quân đội, chúng em càng ý thức sâu sắc hơn về giá trị của kỷ luật, tinh thần tự giác, ý chí vượt khó và tác phong của người quân nhân.\n\nChúng em xin hứa sẽ không ngừng nỗ lực học tập, rèn luyện bản thân, nuôi dưỡng ước mơ và khát vọng cống hiến; quyết tâm trở thành những công dân có ích, góp phần xây dựng quê hương, đất nước ngày càng giàu mạnh.\n\nBức tranh khép lại, nhưng thông điệp vẫn còn vang vọng. Đó là lời nhắc nhở về cội nguồn, là niềm tự hào về truyền thống dân tộc, là tình yêu dành cho những người lính và cũng là lời hứa của thế hệ trẻ hôm nay đối với tương lai đất nước.", link: "https://drive.google.com/file/d/1xwCkKv809zCxJcVQji-PzZHn4WIFhsLr/view" },
  "10D10": { text: "BẢN THUYẾT MINH BÁO TƯỜNG\n\nTRÁI TIM MÀU XANH\n\nTên tác phẩm: TRI ÂN QUÁ KHỨ - KIẾN TẠO TƯƠNG LAI\n\nTập thể lớp: 10A10 – Trường Cao đẳng Nghề số 1\n\nGVCN: Nguyễn Anh Hiếu Kính thưa Ban Giám khảo, quý thầy cô giáo cùng toàn thể các bạn!\n\nCó những thế hệ đã gửi lại tuổi thanh xuân nơi chiến trường để đất nước có được hòa bình hôm nay. Có những hy sinh không thể đong đếm bằng lời, nhưng sẽ mãi được ghi nhớ trong trái tim mỗi người Việt Nam.\n\nVới lòng biết ơn và niềm tự hào ấy, tập thể lớp 10A10 xin giới thiệu tác phẩm báo tường mang tên “Trái tim Màu Xanh – Tuổi trẻ hôm nay, tiếp bước cha anh”, chào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026).\n\nTrước hết, ở phần đầu tác phẩm, hình ảnh Chủ tịch Hồ Chí Minh bên lá cờ đỏ sao vàng thể hiện lòng kính yêu đối với vị lãnh tụ vĩ đại của dân tộc. Đối diện là dòng chữ kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam, nhắc nhở chúng ta về truyền thống vẻ vang của quân đội và những chặng đường lịch sử hào hùng.\n\nNổi bật ở chính giữa bức báo tường là hình ảnh hai người chiến sĩ trong màu áo xanh quân phục cùng một nữ thanh niên ôm cuốn sách. Ba hình ảnh đại diện cho sự tiếp nối giữa các thế hệ: những người lính đang bảo vệ Tổ quốc và thế hệ trẻ đang học tập, rèn luyện để xây dựng đất nước. Phía sau là bầu trời xanh, những cánh chim trắng và thành phố hiện đại, tượng trưng cho hòa bình, tự do và khát vọng phát triển.\n\nỞ bên trái, ô “Lời ngỏ” gửi gắm lòng biết ơn đối với người lính Cụ Hồ, đồng thời nhắc nhở thế hệ hôm nay phải trân trọng quá khứ và sống có trách nhiệm. Phía dưới là ô “Tuổi trẻ hành động – Vì một Việt Nam xanh”, với hình ảnh đôi bàn tay nâng Trái Đất, cây xanh, thùng rác tái chế và những công trình năng lượng sạch. Tất cả cùng truyền tải thông điệp hãy bắt đầu tình yêu quê hương bằng những hành động nhỏ nhưng thiết thực.\n\nỞ bên phải, ô “Tri ân quá khứ – Vững bước tương lai” được đặt cạnh bức ảnh lịch sử đen trắng về những người lính và lá cờ. Hình ảnh ấy gợi nhớ những năm tháng chiến tranh gian khổ, nhắc chúng ta không bao giờ được lãng quên sự hy sinh của cha anh. Bên dưới là ô “Thông điệp”, khẳng định tuổi trẻ Việt Nam luôn mang trong tim màu xanh của hòa bình, lý tưởng và khát vọng vươn lên.\n\nĐặc biệt, tại vị trí trung tâm phía dưới, hình trái tim lớn mang dòng chữ “Tri ân hôm nay – Lan tỏa yêu thương – Vì một tương lai xanh hơn!” chính là thông điệp xuyên suốt của toàn bộ tác phẩm. Ngay bên dưới là cuốn sách đang mở cùng những mầm lá xanh, tượng trưng cho tri thức, sự trưởng thành và những ước mơ đang được vun đắp.\n\nKhép lại bức báo tường là ô “Kết nối tương lai” với lời nhắn nhủ thế hệ trẻ cần đoàn kết, sáng tạo, không ngừng học hỏi và rèn luyện. Dòng chữ “Vì Việt Nam Xanh – Sạch – Đẹp!” chính là lời hứa của tuổi trẻ về trách nhiệm xây dựng quê hương ngày càng văn minh, giàu đẹp.\n\nToàn bộ tác phẩm được kết hợp bởi ba gam màu chủ đạo: đỏ của Tổ quốc và lòng nhiệt huyết; xanh lá của sự sống và hy vọng; xanh dương của hòa bình và tương lai. Những hình ảnh hoa hướng dương, cánh chim, cây xanh và thành phố hiện đại đã kết nối các phần thành một câu chuyện đầy ý nghĩa: trân trọng quá khứ, sống tốt trong hiện tại và hướng tới tương lai.\n\nKính thưa Ban Giám khảo!\n\nThông qua tác phẩm này, tập thể lớp 10A10 muốn gửi gắm một điều giản dị nhưng sâu sắc: Chúng em không thể quay lại quá khứ để cùng cha anh chiến đấu, nhưng có thể tiếp bước cha anh bằng việc học tập tốt, rèn luyện tốt, sống có trách nhiệm và cống hiến cho quê hương.\n\nBởi quá khứ là niềm tự hào, hiện tại là trách nhiệm và tương lai là khát vọng.\n\nXin được kết thúc phần thuyết minh bằng thông điệp: “Tri ân hôm nay – Lan tỏa yêu thương – Vì một tương lai xanh hơn!”\n\nTập thể lớp 10A10 – Trường Cao đẳng Nghề số 1 xin kính chúc Ban Giám khảo, quý thầy cô sức khỏe, hạnh phúc và thành công.\n\nChúng em xin trân trọng cảm ơn!", link: "https://drive.google.com/file/d/190WqgV0EhRb7fp5dAhlyv8SRPKimR8Sj/view" },
  "10D11": { text: "NGƯỜI THẦY TRƯỜNG NGHỀ\n\n“Thắp sáng ước mơ – Vững bước tương lai”\n\nChủ đề: Tôn vinh người thầy và giá trị của giáo dục nghề nghiệp\n\n1. Ý TƯỞNG CHỦ ĐẠO\n\nHình ảnh trung tâm Người thầy mặc áo đồng phục màu xanh đang ân cần hướng dẫn học sinh tìm hiểu và thực hành với thiết bị kỹ thuật.\n\nKhông gian xung quanh Xưởng thực hành, máy móc, dụng cụ và những cuốn sách gợi lên môi trường học tập gắn liền với kiến thức và kỹ năng nghề.\n\nThông điệp Người thầy không chỉ truyền đạt kiến thức mà còn đồng hành, định hướng và tiếp thêm động lực để học sinh tự tin bước vào tương lai.\n\n2. Ý NGHĨA CÁC HÌNH ẢNH\n\nNgười thầy Đại diện cho sự tận tâm, trách nhiệm, lòng yêu nghề và tinh thần dìu dắt học trò.\n\nHọc sinh thực hành Thể hiện sự chủ động học hỏi, rèn luyện tay nghề và vận dụng kiến thức vào thực tế.\n\nMáy móc, dụng cụ Tượng trưng cho tri thức chuyên môn, kỹ năng lao động và sự phát triển của khoa học – kỹ thuật.\n\nNhững cuốn sách Gợi nhắc rằng kiến thức là nền tảng để mỗi học sinh trưởng thành và xây dựng tương lai.\n\n3. THÔNG ĐIỆP CỦA BỨC TRANH\n\nNgười thầy trường nghề là người truyền lửa đam mê, trang bị kiến thức và rèn luyện kỹ năng cho thế hệ trẻ.\n\nTẬN TÂM\n\nDạy bằng trách nhiệm và tình yêu nghề\n\nĐỒNG HÀNH\n\nHướng dẫn, sẻ chia và khích lệ học trò\n\nĐỊNH HƯỚNG\n\nGiúp học sinh tự tin lập nghiệp, dựng xây tương lai\n\n4. LỜI TRI ÂN\n\nLời kết Qua bức tranh, chúng em muốn gửi lời tri ân sâu sắc đến các thầy cô giáo trường nghề – những người đang ngày ngày tận tụy truyền dạy kiến thức, kỹ năng và kinh nghiệm sống.\n\nKính chúc các thầy cô luôn mạnh khỏe, giữ mãi nhiệt huyết với nghề và tiếp tục chắp cánh cho nhiều thế hệ học sinh.\n\nCHÚNG EM XIN CHÂN THÀNH CẢM ƠN!", link: "https://drive.google.com/file/d/1_M5ZuuPGiDP9f525zdPjnZSRCkIsvV8Z/view" },
  "10D12": { text: "PHIẾU GIỚI THIỆU TÁC PHẨM CHÀO MỪNG 82 NĂM NGÀY THÀNH LẬP QUÂN ĐỘI NHÂN DÂN VIỆT NAM\n\n22/12/1944 – 22/12/2026 • 37 năm Ngày hội Quốc phòng toàn dân\n\nTÊN TÁC PHẨM\n\n“Vững tay súng, sáng trang đời”\n\nĐƠN VỊ THỰC HIỆN\n\nTập thể lớp 10A12 – 41 học sinh và cô giáo chủ nhiệm.\n\nÝ TƯỞNG\n\nTác phẩm khắc họa hình ảnh người lính trong vai trò người thầy, tận tụy giảng dạy và truyền đạt kiến thức, tay nghề cho học viên. Từ những bài giảng hôm nay, các thế hệ học sinh được trang bị tri thức và kỹ năng để trưởng thành, góp sức xây dựng đất nước.\n\nTHÔNG ĐIỆP\n\nNgười lính vừa vững vàng bảo vệ Tổ quốc, vừa tận tâm gieo tri thức. Mỗi bài giảng góp phần đào tạo những người thợ có tay nghề, chung sức dựng xây đất nước.\n\nHÌNH ẢNH VÀ Ý NGHĨA\n\nNgười lính đứng lớp là điểm nhấn của tác phẩm: từ sự tận tụy giảng dạy, học viên được trao tri thức và tay nghề để trưởng thành. Bản đồ Việt Nam, lá cờ đỏ sao vàng và các lực lượng quân đội gợi nhắc nhiệm vụ bảo vệ Tổ quốc; những bài giảng góp phần đào tạo con người xây dựng đất nước.\n\nTỰ HÀO TRUYỀN THỐNG – VỮNG BƯỚC TƯƠNG LAI\n\nTập thể lớp 10A12", link: "https://drive.google.com/file/d/1jSE2ACUvtzNBEBGEtL9WctzkUi36zuB5/view" },
  "10D13": { text: "BẢN THUYẾT MINH TÁC PHẨM TRANH VẼ\n\nCHỦ ĐỀ: GIỮ VỮNG CHỦ QUYỀN BIỂN ĐẢO VIỆT NAM\n\n1. THÔNG TIN CHUNG\n\n• Tên tác phẩm: Giữ vững chủ quyền biển đảo Việt Nam\n\n• Chủ đề: Giữ vững chủ quyền biển đảo Việt Nam\n\n• Chất liệu: Màu nước, màu sáp, acrylic trên giấy vẽ chuyên dụng (Khổ A1)\n\n• Giáo viên chủ nhiệm: Trương Thị Lan\n\n• Danh sách học sinh thực hiện: Nguyễn Đức Phúc, Dương Bảo Nam, Nguyễn Anh Thái, Hoàng Tuấn Anh, Trịnh Gia Bảo, Đoàn Lê Giang\n\n2. Ý TƯỞNG SÁNG TÁC\n\nTác phẩm bắt nguồn từ tình yêu quê hương, đất nước, niềm tự hào và lòng biết ơn sâu sắc dành cho các chiến sĩ hải quân đang ngày đêm canh giữ biển trời Tổ quốc. Ý tưởng cốt lõi là khắc họa hình ảnh Tổ quốc toàn vẹn thông qua bản đồ Việt Nam đỏ thắm với ngôi sao vàng ở vị trí trung tâm, kết nối đất liền với hai quần đảo Hoàng Sa và Trường Sa. Sự kết hợp giữa hình ảnh người chiến sĩ hải quân kiên cường bên cột mốc chủ quyền ở phía bên trái và đoàn tàu tuần tra rẽ sóng, đàn chim bồ câu trắng tung cánh ở phía bên phải tạo nên sự hòa quyện giữa tinh thần quyết tâm bảo vệ chủ quyền và khát vọng hòa bình, bình yên cho đất nước.\n\n3. Ý NGHĨA VÀ NỘI DUNG TÁC PHẨM\n\n• Hình ảnh trung tâm: Bản đồ Việt Nam rực đỏ cùng ngôi sao vàng năm cánh – biểu tượng thiêng liêng khẳng định chủ quyền, sự thống nhất, toàn vẹn lãnh thổ bất khả xâm phạm. Dù là đất liền hay biển đảo xa xôi, tất cả đều là một phần máu thịt thiêng liêng của Tổ quốc.\n\n• Phía bên trái: Người chiến sĩ hải quân trong bộ quân phục màu trắng với ánh mắt kiên định, đại diện cho hàng nghìn cán bộ, chiến sĩ đang kiên cường vượt qua muôn vàn khó khăn, nắng gió để bảo vệ biển đảo. Cột mốc chủ quyền Trường Sa khẳng định niềm tự hào và chủ quyền lãnh thổ vững chãi.\n\n• Phía bên phải: Biển xanh bao la giàu đẹp, những con tàu vững vàng giữa khơi xa thể hiện ý chí kiên cường, tinh thần đoàn kết bảo vệ biển trời. Đàn chim bồ câu trắng bay lượn biểu trưng cho khát vọng hòa bình, độc lập và hạnh phúc.\n\n4. THÔNG ĐIỆP GỬI GẮM\n\n“Biển đảo là một phần máu thịt của Tổ quốc. Bảo vệ chủ quyền biển đảo là trách nhiệm và nghĩa vụ thiêng liêng của mỗi người dân Việt Nam.”\n\nThông qua tác phẩm, nhóm tác giả mong muốn kêu gọi thế hệ trẻ hôm nay thể hiện lòng yêu nước bằng những hành động thiết thực: chăm chỉ học tập, rèn luyện đạo đức, tìm hiểu lịch sử, nâng cao nhận thức và tích cực tuyên truyền bảo vệ chủ quyền biển đảo Việt Nam, góp phần xây dựng Tổ quốc thân yêu!", link: "https://drive.google.com/file/d/1HXYDEO-ig3fbj5Utp-9_JK8bgq9NaqEm/view" },
  "10D14": { text: "BẢN THUYẾT MINH TÁC PHẨM BÁO TƯỜNG TẬP THỂ LỚP 10D14\n\n1. Tên tác phẩm: Báo tường chào mừng 22-12\n\n2. Chủ đề: Người lái đò thầm lặng (Chào mừng kỷ niệm Ngày thành lập Quân đội Nhân dân Việt Nam 22/12)\n\n3. Ý tưởng: Tháng Mười Hai về mang theo niềm tự hào hướng tới Ngày thành lập Quân đội Nhân dân Việt Nam 22/12. Dưới mái trường Cao đẳng Nghề số 1 thân yêu, học sinh lớp 10D14 không chỉ được học chữ, học nghề mà còn được rèn giũa bản lĩnh và tác phong của người lính Cụ Hồ. Xuất phát từ lòng biết ơn sâu sắc đó, tập thể lớp đã lên ý tưởng thiết kế tờ báo tường nhằm tri ân những người thầy, người cô mang màu xanh áo lính – những người đã tận tâm \"cầm tay chỉ việc\", truyền lửa đam mê và chắp cánh cho tay nghề của học viên thêm vững vàng.\n\nBố cục tờ báo được sắp xếp cân đối, kết hợp hài hòa giữa nét nghiêm trang, kỷ luật của môi trường quân đội và sức trẻ học đường:\n\n• Phần đầu báo: Nổi bật với dòng chữ \"CAO ĐẲNG NGHỀ SỐ 1\" cùng logo nhà trường, được tô điểm bởi hình ảnh hoa sen thanh cao và thân tre kiên cường, biểu trưng cho cốt cách cao đẹp của người thầy, người lính.\n\n• Trung tâm tờ báo: Hình ảnh hai bạn học sinh (nam và nữ) đứng trang nghiêm dưới lá cờ Tổ quốc đỏ thắm, thể hiện niềm tự hào dân tộc và tinh thần tiếp bước truyền thống cha anh.\n\n• Phần chân báo: Khung cảnh núi non hùng vĩ, hàng cây xanh tươi cùng logo trường tạo thế đứng vững chãi, gửi gắm niềm tin vào sự trưởng thành của thế hệ học viên hôm nay.\n\n4. Ý nghĩa, thông điệp\n\n• Ý nghĩa: Tờ báo tường là món quà tinh thần chân thành nhất của tập thể lớp 10D14 gửi tới các thầy cô giáo – những người lính tận tụy trên mặt trận giáo dục. Từ trên bục giảng đến từng giờ thực hành nơi xưởng trường, thầy cô luôn giữ trọn tác phong kỷ luật thép của người lính Cụ Hồ hòa quyện cùng sự tận tâm, dịu dàng của nhà giáo. Sự bao dung và tận tụy ấy chính là hành trang quý giá nhất để học viên tự tin bước vào đời.\n\n• Thông điệp: Tiếp nối truyền thống anh hùng của quân đội và nhà trường, tập thể lớp 10D14 xin hứa sẽ không ngừng nỗ lực học tập, rèn đức luyện tài, vững tay nghề, rèn giũa ý chí kiên cường, nếp sống chuẩn mực và lòng yêu lao động để trở thành những học viên \"vừa hồng, vừa chuyên\". Nhân dịp 22/12, lớp kính chúc quý thầy cô luôn dồi dào sức khỏe, vững tay lái và giữ vững ngọn lửa nhiệt huyết để tiếp tục dìu dắt thêm nhiều thế hệ học viên trưởng thành.\n\n5. Chất liệu và các chuyên mục\n\n• Chất liệu: Tác phẩm được thực hiện hoàn toàn thủ công bằng tay trên khổ giấy lớn. Tập thể lớp sử dụng màu sáp, bút dạ màu và bút chì để vẽ trực tiếp các họa tiết biểu tượng (hoa sen, thân tre, lá cờ, núi non, hoa lá trang trí...); kết hợp kỹ thuật cắt dán nổi 3D cho hình ảnh đôi chim bồ câu trắng mang thông điệp hòa bình cùng các khung bài viết trên giấy kẻ ngang, tạo chiều sâu sinh động và gần gũi.\n\n• Các chuyên mục (gồm 6 chuyên mục chính):\n\n1. Lời ngỏ: Giới thiệu chủ đề \"Người lái đò thầm lặng\", nêu bật niềm tự hào khi được học tập và rèn luyện tác phong người lính Cụ Hồ dưới mái trường Cao đẳng Nghề số 1.\n\n2. Xã luận: Ca ngợi truyền thống vẻ vang của Quân đội Nhân dân Việt Nam 22/12, tôn vinh sự kết hợp giữa kỷ luật thép và lòng tận tụy của thầy cô nơi xưởng thực hành, đồng thời khẳng định quyết tâm phấn đấu của lớp 10D14.\n\n3. Lời tri ân: Những dòng tâm sự mộc mạc gửi tới \"những người lính tận tụy trên mặt trận giáo dục\", bày tỏ lòng biết ơn trước sự kiên nhẫn chỉ bảo từng thao tác nghề của thầy cô.\n\n4. Thơ: Những vần thơ giản dị, sâu lắng viết về trái tim người lính, tình yêu Tổ quốc và tình cảm thầy trò.\n\n5. Góc đố vui (Câu hỏi tìm hiểu): Các câu hỏi nhỏ giúp các bạn học sinh cùng giao lưu, ôn lại kiến thức lịch sử về ngày thành lập Quân đội Nhân dân Việt Nam 22/12.\n\n6. Ca dao: Sưu tầm những câu ca dao truyền thống giàu ý nghĩa (\"Muốn sang thì bắc cầu kiều...\", \"Cơm cha áo mẹ, chữ thầy...\", \"Tôn sư trọng đạo từ xưa...\"), nhắc nhở mỗi học viên luôn khắc ghi công ơn dạy dỗ của thầy cô và đạo lý uống nước nhớ nguồn.\n\n7. Thơ: Nổi bật với bài thơ \"Trái tim người lính\", ngợi ca tấm lòng sắt son với Tổ quốc, tình yêu thương nhân dân sâu nặng và sự hy sinh thầm lặng vì bình yên đất nước của người chiến sĩ Bộ đội Cụ Hồ.\n\nDanh sách học sinh thực hiện: Tác phẩm là kết quả chung sức, đồng lòng của toàn thể học sinh lớp 10D14.", link: "https://drive.google.com/file/d/1GwCsSi8utrT_aaGuFIABSdH_jrSr3Ees/view" },
  "10D15": { text: "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\n\nLỚP 10D15 CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n\nĐộc lập - Tự do - Hạnh phúc\n\nBẢN THUYẾT MINH TÁC PHẨM\n\nHình thức dự thi: Tranh vẽ\n\n1. Tên tác phẩm: “TỰ HÀO QUÂN ĐỘI NHÂN DÂN VIỆT NAM”\n\n2. Chủ đề\n\nChào mừng kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944) và Ngày hội Quốc phòng toàn dân (22/12/1989).\n\n3. Ý tưởng\n\nTác phẩm lấy hình chữ S của bản đồ Tổ quốc làm bố cục chính. Phía trên là cột cờ nơi địa đầu Tổ quốc, người chiến sĩ bên đồng bào các dân tộc, các cụ già và em nhỏ. Trung tâm là hình ảnh người lính ba quân chủng Phòng không - Không quân, Lục quân, Hải quân với ánh mắt hướng về phía trước. Xen giữa là cảnh bộ đội gần gũi thiếu nhi, hỗ trợ nhân dân trong lúc khó khăn. Cuối bản đồ là chiến sĩ hải quân canh giữ biển đảo. Nền trời đỏ cam, mây vàng tượng trưng cho màu cờ Tổ quốc và niềm tin vào tương lai.\n\n4. Ý nghĩa, thông điệp Tác phẩm thể hiện niềm tự hào về truyền thống vẻ vang của Quân đội nhân dân Việt Nam, hình ảnh “Bộ đội Cụ Hồ” luôn sẵn sàng bảo vệ vững chắc chủ quyền từ biên cương đến biển đảo và luôn gắn bó máu thịt với nhân dân. Thông điệp gửi gắm: “Quân với dân một ý chí”, thế hệ trẻ hôm nay biết ơn, tiếp bước cha anh, chung tay xây dựng nền quốc phòng toàn dân vững mạnh.\n\n5. Chất liệu\n\nMàu nước kết hợp bút chì màu trên giấy vẽ.\n\n6. Học sinh thực hiện STT Họ và tên\n\nLớp Mai Văn Thiện Hợp\n\n10D15\n\n7.\n\nGiáo viên chủ nhiệm: Ngô Thị Hải Yến Thái Nguyên, ngày ..... tháng 12 năm 2026\n\nGIÁO VIÊN CHỦ NHIỆM HỌC SINH THỰC HIỆN\n\nNgô Thị Hải Yến Mai Văn Thiện Hợp", link: "https://drive.google.com/file/d/1Dmvtks2DkK_KHOeR39QEegtYGvrRcbW5/view" },
  "10D16": { text: "SÁNG MÃI PHẨM CHẤT BỘ ĐỘI CỤ HỒ\n\nI. CHỦ ĐỀ\n\n-Hình tượng Bộ Đội Cụ Hồ qua các thời kỳ - từ Đội Tuyên Truyền Giải Phóng Quân cho đến Quân Đội Nhân Dân Việt Nam hiện nay\n\nII. Ý TƯỞNG\n\n-Khởi nguồn từ những rung cảm của trái tim là tự hào về truyền thống lịch sử vẻ vang của dân tộc ,tập thể lớp 10A16 đã thực hiện bức tranh như một dòng chảy ký ức hành trình hơn 80 năm xây dựng , chiến đấu và giữ gìn của Quân Đội Nhân Dân Việt Nam\n\n2a, bố cục\n\nMở đầu:\n\n-Hình ảnh chiến sĩ trong trang phục giản dị của Đội Tuyên Truyền Giải Phóng Quân\n\n- Đại diện cho thời kỳ kháng chiến gian nan, gian khó và tinh thần “ Quyết tử Cho Tổ Quốc Quyết Sinh ’’\n\nGiai đoạn giữa:\n\n-Người chiến sĩ lục quân cầm vững tay súng -đại diện cho thế hệ bộ đội bảo vệ lãnh thổ , hải đảo và xây dựng đất nước thể hiện tinh thần cảnh giác và sẵn sàng chiến đấu hay “ Vì Nhân Dân Quên Mình , Vì Nhân Dân Hy Sinh’’ Tiếp bước hôm nay:\n\n-Hình ảnh sĩ quan Quân Đội Nhân Dân Việt Nam mặc quân phục thường dùng K-08 - đại diện cho lực lượng quân đội cách mạng , tinh nhuệ , từng bước tiến đến tương lai hiện đại và an toàn trong thời bình, thời đại mới “ Từ Nhân Dân Mà Ra, Vì Nhân Dân Mà Chiến Đấu’’\n\nIII. CHẤT LIỆU VÀ KỸ THUẬT:\n\nKích Thước:\n\n-A1 tiêu chuẩn ,đảm bảo tỷ lệ cân đối và góc nhìn khách quan\n\n-Nhóm chọn màu gouache vì độ bám màu tốt , sắc độ , giúp thể hiện rõ nét sự tương phản giữa gam màu ấm của ký ức lịch sử và gam màu tươi sáng mạnh mẽ của thời đại mới Kỹ Thuật :\n\n-Kỹ thuật vẽ mảng khối kết hợp nhấn nhá sáng -tối để làm nổi bật thần thái kiên định ,gần gũi trên gương mặt người lính qua từng\n\ngiai đoạn\n\nIV. Ý NGHĨA VÀ THÔNG ĐIỆP\n\nÝ Nghĩa :\n\nLời tri ân chân thành gửi tới các thế hệ cán bộ ,chiến sĩ đã cống hiến vì nền hòa bình hôm nay .Đồng thời khắc họa vẻ đẹp xuyên thời gian được hiện hữu của phẩm chất “Bộ Đội Cụ Hồ ’’\n\nThông Điệp:\n\n‘Truyền thống anh hùng - tiếp bước tương lai . Thế hệ trẻ nguyện không ngừng học tập , rèn đức , luyện tài để xứng đáng với sự hy sinh của cha anh ’\n\nGVCN:Trần Linh Trang\n\n-Tập thể lớp 10A16·\n\nChất Liệu:\n\n-Màu gouache", link: "https://drive.google.com/file/d/1jm0KEeZRDtoJ3u3VWU5m8VuFy_jSwu68/view" },
  "10D17": { text: "BÀI THUYẾT MINH TÁC PHẨM\n\nTỪ LỜI NGƯỜI ĐẾN BƯỚC CHÂN NGƯỜI LÍNH\n\nTẬP THỂ LỚP 10D17 – TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\n\nGVCN: Lý Thị Ánh Kính thưa quý thầy cô giáo cùng toàn thể các bạn!\n\nCó những lời nói đã trở thành ánh sáng soi đường cho cả một dân tộc. Có những bước chân đã viết nên lịch sử bằng lòng yêu nước, ý chí kiên cường và sự hy sinh cao cả. Đó chính là hình ảnh Chủ tịch Hồ Chí Minh kính yêu và những người chiến sĩ Quân đội nhân dân Việt Nam. Với niềm tự hào và lòng biết ơn sâu sắc, chúng em xin giới thiệu tác phẩm hội họa mang chủ đề “Từ lời Người đến bước chân người lính”, nhân dịp kỷ niệm ngày thành lập Quân đội nhân dân Việt Nam 22/12.\n\nTrung tâm phía trên bức tranh là chân dung Chủ tịch Hồ Chí Minh – vị lãnh tụ kính yêu của dân tộc Việt Nam. Hình ảnh Bác được đặt bên cạnh bản đồ Tổ quốc, nổi bật trong ánh sáng vàng ấm áp. Đây là biểu tượng cho tư tưởng, tình yêu thương và niềm tin mà Người đã dành cho đất nước, cho nhân dân và các thế hệ chiến sĩ. Từ lời dạy của Bác, biết bao thế hệ thanh niên Việt Nam đã lên đường chiến đấu, sẵn sàng hiến dâng tuổi xuân để bảo vệ độc lập, tự do của Tổ quốc.\n\nHình ảnh chim bồ câu trắng tung cánh trên nền trời xanh tượng trưng cho khát vọng hòa bình, độc lập và tự do. Những bông hoa sen hồng khoe sắc giữa màu xanh của lá gợi lên vẻ đẹp thanh cao, giản dị của con người Việt Nam, đồng thời thể hiện lòng biết ơn và sự tôn kính đối với Bác Hồ.\n\nPháo hoa rực sáng trên bầu trời như lời chúc mừng, niềm vui và niềm tự hào của dân tộc trong ngày hội lớn 22/12.\n\nNổi bật ở phần giữa bức tranh là dòng chữ “22-12 – Kỉ niệm ngày thành lập Quân đội nhân dân Việt Nam”. Đây không chỉ là dấu mốc lịch sử đáng nhớ mà còn là dịp để mỗi người dân Việt Nam cùng nhìn lại truyền thống vẻ vang của quân đội ta – một đội quân từ nhân dân mà ra, vì nhân dân mà chiến đấu, luôn trung thành với Tổ quốc và nhân dân.\n\nỞ phía dưới bức tranh là hình ảnh những người lính và các em nhỏ. Hình ảnh ấy thể hiện sự gắn bó giữa quân đội với nhân dân, giữa những người đang ngày đêm bảo vệ bình yên đất nước với thế hệ tương lai. Những người lính hôm nay tiếp bước cha anh, không chỉ chắc tay súng bảo vệ chủ quyền lãnh thổ mà còn tích cực giúp đỡ nhân dân, phòng chống thiên tai, cứu hộ cứu nạn và xây dựng quê hương ngày càng giàu đẹp.\n\nThông qua tác phẩm, chúng em muốn gửi gắm một thông điệp sâu sắc: Từ lời dạy thiêng liêng của Bác Hồ đã hình thành nên những thế hệ người lính Việt Nam anh dũng, kiên cường, sẵn sàng hy sinh vì độc lập, tự do và hạnh phúc của nhân dân. Hòa bình hôm nay được đánh đổi bằng biết bao mồ hôi, nước mắt và xương máu của các thế hệ cha anh.\n\nLà những học sinh đang ngồi trên ghế nhà trường, chúng em tự nhắc nhở bản thân phải biết trân trọng lịch sử, biết ơn các thế hệ đi trước, chăm chỉ học tập, rèn luyện đạo đức, nuôi dưỡng lòng yêu nước và có trách nhiệm với quê hương, đất nước.\n\nCuối cùng, chúng em xin kính chúc quý thầy cô giáo mạnh khỏe, hạnh phúc. Chúc các chú bộ đội luôn vững vàng tay súng, hoàn thành xuất sắc mọi nhiệm vụ được giao.\n\nChúng em xin trân trọng cảm ơn!", link: "https://drive.google.com/file/d/1wgVpYzcJctlLgm5oUSEAsat3gTGEaEe1/view" },
  "10D2": { text: "BẢN THUYẾT MINH TÁC PHẨM\n\nMÀU ÁO LÍNH – MÁI TRƯỜNG EM YÊU\n\nChào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026)\n\n1. Tên tác phẩm: Màu áo lính – Mái trường em yêu.\n\n2. Chủ đề: Hình tượng người lính Bộ đội Cụ Hồ và tình yêu đối với mái trường Cao đẳng nghề số 1\n\n3. Ý tưởng sáng tác\n\nCó những màu áo đi cùng năm tháng, có những mái trường trở thành một phần ký ức không thể nào quên. Với chúng em, màu xanh áo lính không chỉ gợi nhớ đến những người chiến sĩ đang ngày đêm bảo vệ Tổ quốc mà còn là màu sắc thân thuộc của mái trường nơi chúng em đang học tập và trưởng thành.\n\nHướng tới kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam, tập thể lớp chúng em thực hiện tác phẩm “Màu áo lính – Mái trường em yêu” bằng tất cả sự trân trọng, lòng biết ơn và niềm tự hào đối với những người lính Bộ đội Cụ Hồ, đồng thời gửi gắm tình cảm chân thành dành cho Trường Cao đẳng nghề số 1 – Bộ Quốc phòng.\n\nÝ tưởng của tác phẩm được xây dựng từ sự kết hợp giữa hai hình ảnh gần gũi và giàu\n\ný nghĩa: người chiến sĩ trong màu áo xanh quân đội và mái trường thân yêu. Nếu hình tượng người lính tượng trưng cho tinh thần yêu nước, lòng dũng cảm, ý chí kiên cường và sự cống hiến thì hình ảnh mái trường lại đại diện cho tri thức, tuổi trẻ, niềm tin và những ước mơ về tương lai.\n\nĐối với chúng em, được học tập trong một ngôi trường thuộc Bộ Quốc phòng là niềm tự hào, đồng thời cũng là động lực để mỗi học sinh không ngừng cố gắng. Nơi đây, chúng em không chỉ được tiếp thu kiến thức văn hóa mà còn được rèn luyện ý thức tổ chức kỷ luật, tinh thần đoàn kết, trách nhiệm và nghị lực vượt qua khó khăn.\n\n4. Ý nghĩa của tác phẩm\n\nTrải qua 82 năm xây dựng, chiến đấu và trưởng thành, Quân đội nhân dân Việt Nam luôn gắn bó với nhân dân, sẵn sàng vượt qua gian khổ, hy sinh để bảo vệ độc lập, chủ quyền và sự bình yên của Tổ quốc. Hình ảnh người lính Bộ đội Cụ Hồ đã trở thành biểu tượng đẹp đẽ của lòng yêu nước, tinh thần trách nhiệm và sự tận tụy.\n\nChúng em hiểu rằng, để có được những ngày tháng bình yên, được cắp sách đến trường, được học tập và theo đuổi những ước mơ của mình, biết bao thế hệ cha anh đã phải đánh đổi bằng mồ hôi, công sức và cả sự hy sinh. Trong thời bình, những người chiến sĩ vẫn âm thầm thực hiện nhiệm vụ, bảo vệ biên giới, biển đảo, giúp đỡ nhân dân khi gặp thiên tai và khó khăn.\n\nBên cạnh hình ảnh người lính, tác phẩm còn là lời tri ân dành cho những người thầy, người cô đang công tác tại Trường Cao đẳng nghề số\n\n1. Đặc biệt, hình ảnh những người thầy mặc áo lính đã để lại trong chúng em nhiều tình cảm sâu sắc. Các thầy không chỉ truyền đạt kiến thức mà còn giúp chúng em hiểu được giá trị của kỷ luật, sự tự giác, tinh thần trách nhiệm và cách sống có ích cho cộng đồng.\n\nCó thể chúng em chưa làm được những việc lớn lao, chưa thể đứng nơi biên cương để bảo vệ từng tấc đất quê hương, nhưng chúng em có thể bắt đầu bằng những hành động nhỏ mỗi ngày: đi học đúng giờ, nghiêm túc trong học tập, đoàn kết với bạn bè, kính trọng thầy cô và có trách nhiệm với bản thân.\n\nĐó chính là cách để thế hệ trẻ chúng em thể hiện lòng biết ơn đối với những người đi trước và tiếp nối những phẩm chất tốt đẹp của Bộ đội Cụ Hồ.\n\nTác phẩm còn thể hiện sự gắn kết của tập thể lớp. Qua hoạt động sáng tạo nghệ thuật, mỗi thành viên có cơ hội đóng góp ý tưởng, phát huy năng khiếu, học cách phối hợp và cùng nhau tạo nên một sản phẩm mang dấu ấn chung của tuổi học trò.\n\n5. Thông điệp của tác phẩm\n\nThông qua bức tranh, chúng em muốn gửi gắm thông điệp:\n\n“Tự hào màu áo lính – Yêu mái trường – Vững bước tương lai.”\n\nYêu nước không nhất thiết phải bắt đầu từ những việc làm lớn lao. Lòng yêu nước có thể được nuôi dưỡng từ tình yêu đối với gia đình, thầy cô, bạn bè, mái trường và từ sự cố gắng hoàn thiện bản thân mỗi ngày.\n\nMàu xanh áo lính là màu của sự bình yên, niềm tin và hy vọng. Mái trường là nơi chắp cánh cho những ước mơ, nơi giúp chúng em có thêm hành trang để vững bước trên con đường phía trước.\n\nChúng em mong muốn mỗi người khi ngắm nhìn tác phẩm sẽ cảm nhận được vẻ đẹp của người lính, tình cảm trong sáng của tuổi học trò và niềm tự hào khi được học tập dưới mái trường Cao đẳng nghề số 1 – Bộ Quốc phòng.\n\n6. Chất liệu và hình thức thể hiện\n\n• Thể loại: Tranh vẽ tay.\n\n• Kích thước: Khổ A1 (594 × 841 mm).\n\n• Chất liệu: vẽ tranh giấy A1,màu nước, bút dạ, chì\n\n• Hình thức thể hiện: Kết hợp hình tượng người lính với hình ảnh mái trường, hướng đến sự hài hòa về màu sắc, bố cục và cảm xúc nghệ thuật.\n\nTác phẩm hướng đến vẻ đẹp gần gũi, chân thực, trang trọng, thể hiện tinh thần sáng tạo và tình cảm của tập thể học sinh đối với chủ đề triển lãm “Trái tim màu xanh”.\n\n7. Thông tin thực hiện\n\n• Đơn vị: Tập thể lớp 10D2 • Trường: Cao đẳng nghề số 1 •\n\nDanh sách học sinh thực hiện: Tập thể lớp 10D2\n\n• Giáo viên chủ nhiệm: Nguyễn Quỳnh Mai\n\nNhân dịp kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam, tập thể lớp chúng em xin gửi lời tri ân sâu sắc đến các thế hệ cán bộ, chiến sĩ, những người thầy, người cô đã và đang cống hiến cho sự nghiệp xây dựng, bảo vệ Tổ quốc và giáo dục thế hệ trẻ.\n\nChúng em tự hào về màu xanh áo lính, tự hào về mái trường đang học tập và nguyện không ngừng cố gắng, rèn luyện để trở thành những người trẻ có tri thức, có trách nhiệm và sống có ích.\n\nMàu áo lính thắp sáng niềm tin, mái trường yêu thương chắp cánh những ước mơ.", link: "https://drive.google.com/file/d/1HIF1IK0T6TXlDuA9IyxzYZ4bZTSDgZP4/view" },
  "10D3": { text: "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\n\nLIÊN CHI ĐOÀN TTGĐ&ĐT VĂN HOÁ\n\nCHI ĐOÀN LỚP 10D3\n\nĐOÀN TNCS HỒ CHÍ MINH\n\nThái Nguyên, ngày 09 tháng 12 năm 2026\n\nBẢN THUYẾT MINH BÁO TƯỜNG DỰ THI\n\nCuộc thi vẽ tranh, làm báo tường và Triển lãm “Trái tim màu xanh”\n\nChào mừng kỷ niệm 82 năm ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944–22/12/2026)\n\nI. THÔNG TIN CHUNG VỀ TỜ BÁO TƯỜNG\n\nTên tác phẩm báo tường\n\n“TRÁI TIM MÀU XANH – HÀNH TRÌNH NGƯỜI LÁI ĐÒ ÁO LÍNH”\n\nChủ đề thực hiện “Người thầy của Trường Cao đẳng nghề số 1” – Tri ân các thầy cô giảng dạy và những người thầy mặc áo lính.\n\nHình thức & Quy cách Báo tường khổ A0 (841 × 1189 mm) vẽ tay kết hợp bài viết trên nền formex cứng, đóng viền hoa gọn đẹp, đặt trên giá đỡ cao 150 cm; chữ rõ đọc được ở khoảng cách 1,5 m.\n\nCác chuyên mục (06 mục)\n\nLời ngỏ; Xã luận “Người thầy mặc áo lính”; Vè 22/12; Thơ 5 chữ; Những giờ lên lớp đặc biệt & Xưởng thực hành (Bài giảng không quên); Bài hát “Hát mãi khúc quân hành”.\n\nĐơn vị thực hiện\n\nTập thể Chi đoàn lớp 10D3 – Trung tâm GD&ĐT Văn hoá (GVCN: Đinh Thị Thu Trang).\n\nII. Ý TƯỞNG BỐ CỤC VÀ NỘI DUNG TÁC PHẨM\n\nTờ báo tường khổ A0 lấy hình tượng ngọn hải đăng soi đường và con tàu tri thức vượt sóng làm trục bố cục trung tâm, tôn vinh truyền thống hơn 60 năm của Trường Cao đẳng nghề số 1 (tiền thân Trường Lái xe Quân khu Việt Bắc thành lập năm 1965, trụ sở tại Ngõ 233 Quang Trung, phường Phan Đình Phùng, tỉnh Thái Nguyên):\n\n• Phía trên & bầu trời đèn trời: Huy hiệu Đoàn TNCS Hồ Chí Minh cùng biểu tượng cánh chim số 1 dẫn lối tới các đèn trời mang tên chuyên mục Lời ngỏ, Xã luận, Vè 22/12, Thơ 5 chữ.\n\n• Khu trung tâm – Con thuyền trên sóng biển: Cánh buồm lớn trang trọng đặt bài thơ 5 chữ sáng tác về nghề và người thầy áo lính; hai bên điểm xuyết 2 khung ảnh thực tế “Những giờ lên lớp đặc biệt” và “Xưởng thực hành” (ghi rõ nguồn ảnh); góc dưới trái là khuông nhạc “Hát mãi khúc quân hành” (Diệp Minh Tuyền) và góc phải là ngọn đuốc tri thức bừng sáng trên chồng sách học nghề, thể hiện phương châm “Thực học – Thực hành – Kỷ luật – Hiệu quả – Phụng sự Tổ quốc”.\n\nIII. Ý NGHĨA, THÔNG ĐIỆP VÀ PHIẾU GIỚI THIỆU NGẮN (5–7 DÒNG)\n\nTác phẩm báo tường: “Trái tim màu xanh – Hành trình người lái đò áo lính” —\n\nLớp: 10D3\n\nÝ tưởng & Thông điệp: Kết nối hình tượng ngọn hải đăng màu xanh soi đường, con thuyền căng buồm hướng dương và ngọn đuốc tri ân trên trang vở – xưởng máy, tờ báo khắc họa hành trình hơn 60 năm (1965–2026) dìu dắt học trò của những người thầy mặc áo lính. Tri ân thầy cô giữ lửa theo phương châm “Thực học – Thực hành – Kỷ luật – Hiệu quả – Phụng sự Tổ quốc”, tập thể 40 học sinh 10D3 quyết tâm “Vững tay nghề – Sáng tương lai”, chào mừng 82 năm QĐNDVN (22/12/1944–22/12/2026).\n\nIV. BÀI THUYẾT TRÌNH TRỰC TIẾP TẠI TRIỂN LÃM\n\nKính thưa Quý vị đại biểu, Quý thầy cô giáo cùng toàn thể các bạn học sinh!\n\nChào mừng kỷ niệm 82 năm ngày thành lập Quân đội nhân dân Việt Nam, tập thể lớp 10D3 xin giới thiệu tờ báo tường khổ A0 mang tên “Trái tim màu xanh – Hành trình người lái đò áo lính”. Hình ảnh ngọn hải đăng rực sáng và con thuyền căng buồm ra khơi tượng trưng cho sự dìu dắt tận tụy của các thầy cô Trường Cao đẳng nghề số 1 – ngôi trường có bề dày truyền thống từ năm 1965. Qua từng trang Lời ngỏ, Xã luận, Vè 22/12, Thơ 5 chữ, những bức ảnh lớp học – xưởng thực hành và giai điệu Hát mãi khúc quân hành, lớp 10D3 kính chúc quý thầy cô luôn giữ mãi ngọn lửa nhiệt huyết để đưa các thế hệ học sinh “Vững tay nghề – Sáng tương lai”. Em xin trân trọng cảm ơn!\n\nV. DANH SÁCH BAN BIÊN TẬP VÀ HỌC SINH THỰC HIỆN\n\nSTT Họ và tên Nhiệm vụ Phân công thực hiện Đặng Văn Hiệp\n\nLớp trưởng Tổng biên tập, thuyết trình triển lãm Đặng Bảo Quốc\n\nLớp phó học tập Biên tập Lời ngỏ, Xã luận, chính tả Nguyễn Thế Phong\n\nLớp phó LĐ Làm nền formex A0, viền hoa, giá đỡ Nguyễn Trọng Hùng Tổ trưởng Tổ 1 Vẽ hải đăng, con thuyền & đèn trời Hoàng Trung Hiếu Tổ trưởng Tổ 2 Sưu tầm ảnh Giờ học & Xưởng nghề Ninh Quảng Vũ Tổ trưởng Tổ 3 Sáng tác Vè 22/12, Thơ 5 chữ, Truyện Trần Quang Huy Tổ phó Tổ 3 Chép khuông nhạc & bình chọn QR\n\nTập thể lớp 10D3 40 đoàn viên, HS Góp ý tưởng, chép bài, tô màu & cổ vũ\n\nGIÁO VIÊN CHỦ NHIỆM\n\n(Ký và ghi rõ họ tên)\n\nĐinh Thị Thu Trang\n\nTM. TẬP THỂ LỚP 10D3 LỚP TRƯỞNG\n\n(Ký và ghi rõ họ tên)\n\nĐặng Văn Hiệp", link: "https://drive.google.com/file/d/1hGqLlNnZ-y9qq2AA7Hz87jjq_zI5dvQ-/view" },
  "10D4": { text: "TÊN TÁC PHẨM: TIẾP BƯỚC TRUYỀN THỐNG – VỮNG BƯỚC TƯƠNG LAI\n\nHọc sinh tham gia:\n\n1- Nguyễn Quang Huy\n\n2- Nguyễn Lưu Bảo Thanh\n\nCùng với sự hỗ trợ của toàn bộ các thành viên trong lớp.\n\nGVCN: Nguyễn Thu Huyền\n\nBài thuyết minh:\n\nBức tranh mang tên “Tiếp bước truyền thống – Vững bước tương lai” là thông điệp mà chúng em muốn gửi gắm về niềm tự hào truyền thống quân đội, tinh thần hiếu học và khát vọng vươn lên của thế hệ trẻ hôm nay.\n\nỞ phần trên bức tranh là hình ảnh những người chiến sĩ trong màu áo quân phục, đại diện cho tinh thần yêu nước, lòng dũng cảm, ý chí kiên cường và sự hy sinh cao cả của các thế hệ cha anh. Hình ảnh người chiến sĩ trao gửi trái tim cũng thể hiện tình cảm gắn bó quân dân, sự sẻ chia và trách nhiệm đối với thế hệ trẻ. Đó chính là truyền thống tốt đẹp cần được gìn giữ và phát huy.\n\nỞ phần dưới là hình ảnh người thầy tận tình hướng dẫn học viên thực hành trên máy móc, thiết bị kỹ thuật. Những người học viên chăm chú học tập, rèn luyện từng thao tác thể hiện tinh thần chủ động, sáng tạo, quyết tâm làm chủ khoa học công nghệ và nâng cao tay nghề. Đặc biệt, khẩu hiệu “Thầy dạy tốt – Trò học tốt” chính là phương châm, là động lực để thầy và trò không ngừng phấn đấu trong sự nghiệp giáo dục và đào tạo.\n\nHai phần của bức tranh tuy khác nhau về hình ảnh nhưng cùng hòa quyện trong một ý nghĩa: Lấy truyền thống làm nền tảng, lấy tri thức và tay nghề làm hành trang để xây dựng tương lai.\n\nThông qua bức tranh, chúng em muốn gửi gắm thông điệp: Mỗi học viên hôm nay cần biết trân trọng truyền thống, nuôi dưỡng lý tưởng sống đẹp, tích cực học tập, rèn luyện kỷ luật, nâng cao trình độ chuyên môn để trở thành những người lao động có tay nghề, có trách nhiệm, góp phần xây dựng và bảo vệ Tổ quốc.\n\nTự hào truyền thống – Vững vàng bản lĩnh – Giỏi chuyên môn – Sáng tương lai!\n\nĐó cũng chính là lời hứa và quyết tâm của thế hệ trẻ hôm nay.\n\nXin trân trọng cảm ơn!", link: "https://drive.google.com/file/d/1UjjVJq9_lgs7eNwb3Q5WF_fyDGK0StiS/view" },
  "10D5": { text: "BẢN THUYẾT MINH TÁC PHẨM\n\n22/12- Vang mãi bản hùng ca người lính Việt Nam Chào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944– 22/12/2026)\n\n1. Tên tác phẩm: 22/12- Vang mãi bản hùng ca người lính Việt Nam\n\n2. Chủ đề: Hình tượng người lính Bộ đội Cụ Hồ qua các thời kỳ\n\n3. Ý tưởng sáng tác Khi bắt tay vào thực hiện tác phẩm, chúng em đã suy nghĩ làm thế nào để có thể truyền tải được không khí trang nghiêm, hào hùng của ngày 22/12 thông qua một bức tranh. Từ đó, chúng em đã lựa chọn cách bố trí hình ảnh chân dung ở vị trí trung tâm, kết hợp với những dòng chữ lớn như “Kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam” để làm nổi bật nội dung chính của tác phẩm.\n\nHình ảnh chân dung Bác Hồ ở trung tâm là điểm nhấn quan trọng, gợi lên sự kính trọng đối với những thế hệ đi trước, những con người đã dành cả cuộc đời mình cho sự nghiệp cách mạng và độc lập dân tộc. Những dòng chữ được trình bày nổi bật xung quanh nhằm nhấn mạnh dấu mốc lịch sử đáng nhớ của Quân đội nhân dân Việt Nam.\n\nBên cạnh đó, chúng em còn sử dụng các hình ảnh và họa tiết trang trí mang ý nghĩa lịch sử, quân đội và đất nước để tạo nên sự hài hòa cho tổng thể bức tranh. Em lựa chọn cách thể hiện bằng những nét vẽ phác thảo trước, sau đó sẽ hoàn thiện bằng màu sắc để làm nổi bật từng chi tiết.\n\nMỗi đường nét, mỗi hình ảnh trong tranh đều được em thực hiện bằng sự tập trung và tình cảm chân thành. Dù tác phẩm chưa phải là một bức tranh hoàn hảo về mặt kỹ thuật, nhưng em mong muốn gửi gắm vào đó tất cả lòng biết ơn, niềm kính trọng và niềm tự hào của mình đối với những người chiến sĩ Việt Nam.\n\n4. Ý nghĩa của tác phẩm Đối với em, tác phẩm không đơn thuần chỉ là một bức tranh chào mừng ngày lễ lớn của dân tộc mà còn mang nhiều ý nghĩa sâu sắc.\n\nTrước hết, tác phẩm nhắc nhở chúng ta về ngày 22/12/1944 – ngày thành lập Đội Việt Nam Tuyên truyền Giải phóng quân, tiền thân của Quân đội nhân dân Việt Nam ngày nay. Trải qua 82 năm xây dựng, chiến đấu và trưởng thành, quân đội ta đã viết nên những trang sử hào hùng, góp phần quan trọng vào sự nghiệp giải phóng dân tộc, thống nhất đất nước và bảo vệ Tổ quốc.\n\nBức tranh còn là lời tri ân sâu sắc gửi đến các anh hùng liệt sĩ, các thương binh, bệnh binh và những người lính đã cống hiến tuổi trẻ, sức lực, thậm chí cả tính mạng để đất nước có được hòa bình như ngày hôm nay.\n\nKhông chỉ vậy, tác phẩm còn nhắc nhở thế hệ trẻ chúng em phải biết trân trọng giá trị của hòa bình, độc lập và tự do. Chúng em được sống trong một đất nước yên bình, được học tập, vui chơi và theo đuổi ước mơ là nhờ sự hy sinh và bảo vệ của biết bao thế hệ đi trước.\n\n5. Thông điệp của tác phẩm Thông qua tác phẩm, em muốn gửi gắm thông điệp: “Hãy luôn ghi nhớ công ơn thế hệ cha anh, trân trọng hòa bình hôm nay và sống có trách nhiệm để xây dựng, bảo vệ Tổ quốc ngày mai.”\n\nLà một học sinh, em hiểu rằng lòng yêu nước không nhất thiết phải thể hiện bằng những việc làm lớn lao. Lòng yêu nước có thể bắt đầu từ những hành động giản dị trong cuộc sống hằng ngày như chăm chỉ học tập, lễ phép với thầy cô, kính trọng ông bà, cha mẹ, đoàn kết với bạn bè, chấp hành tốt nội quy và tích cực tham gia các hoạt động có ích cho cộng đồng.\n\n6. Chất liệu và hình thức thể hiện\n\n- Thể loại: Tranh vẽ tay.\n\n- Kích thước: Khổ A1 (594 × 841 mm).\n\n- Chất liệu: Vẽ tranh giấy A1,màu nước, bút dạ, chì\n\n- Hình thức thể hiện: Kết hợp hình tượng người lính Bộ đội cụ hồ (hình ảnh Bác Hồ) gắn với hình ảnh chữ S, với quốc hoa (hoa sen) của Việt Nam thể hiện sức mạnh, đoàn kết và phát triển cùng với một “Trái tim màu xanh”\n\n7. Thông tin thực hiện\n\n- Đơn vị: Tập thể lớp 10D5\n\n- Trường: Cao đẳng nghề số\n\n1\n\n- Danh sách học sinh thực hiện: Tập thể lớp 10D5\n\n-\n\nGiáo viên chủ nhiệm: Hoàng Thị Tú Anh Kính thư quý thầy cô và các bạn! 82 năm là một chặng đường lịch sử đáng tự hào của Quân đội nhân dân Việt Nam. Dù thời giam có trôi qua những chiến công, hi sinh và tinh thần bất khuất vẫn luôn được các thế hệ hôm nay ghi nhớ và trân trọng. Với tác phẩm “ 22/12- Vang mãi bản hùng ca người lính Việt Nam”. Tập thể lớp 10D5 chúng em mong muốn góp một phần nhỏ bé để lan tỏa tình yêu quê hương, đất nước, lòng biết ơn đối với những người chiến sĩ và niềm tự hào về truyền thống vẻ vang của dân tộc Việt Nam Cuối cùng, chúng em xin kính chúc quý thầy cô thật nhiều sức khỏe, chúc các bạn học sinh trường Cao đẳng nghề số 1- luôn chăm ngoan, học giỏi, nuôi dưỡng trong mình tình yêu quê hương, đất nước.\n\nChúng em xin chân thành cảm ơn !", link: "https://drive.google.com/file/d/10FgKs9_TW4H1xLw-Omf-6K9qNhzNMPvG/view" },
  "10D6": { text: "BÀI THUYẾT TRÌNH VỀ TÁC PHẨM TRANH VẼ\n\nChủ đề: QUÊ HƯƠNG – TỔ QUỐC – NGƯỜI CHIẾN SĨ\n\nLớp: 10D6\n\nGVCN: Vương Thị Thái Hà\n\nHS thực hiện: Tập thể HS 10D6\n\n1. Tên tác phẩm: “TỔ QUỐC TRONG TRÁI TIM NGƯỜI LÍNH\n\n2. Chủ đề của tác phẩm:\n\nTác phẩm thể hiện tình yêu quê hương, đất nước, niềm tự hào dân tộc và hình ảnh cao đẹp của người chiến sĩ Quân đội nhân dân Việt Nam trong sự nghiệp xây dựng, bảo vệ Tổ quốc. Qua những hình ảnh gần gũi, giàu ý nghĩa, bức tranh gửi gắm tình cảm trân trọng, biết ơn của thế hệ trẻ đối với những người đang ngày đêm cống hiến, bảo vệ sự bình yên cho đất nước.\n\n3. Ý tưởng sáng tác:\n\nXuất phát từ tình yêu quê hương, đất nước và lòng biết ơn đối với những người chiến sĩ đang ngày đêm thực hiện nhiệm vụ bảo vệ Tổ quốc, tập thể học sinh chúng em đã cùng nhau lên ý tưởng và thể hiện bức tranh với hình ảnh người lính làm nhân vật trung tâm.\n\nỞ vị trí nổi bật nhất của bức tranh là hình ảnh người chiến sĩ trẻ trong bộ quân phục, đội mũ có ngôi sao vàng, tay nâng niu cây súng. Người chiến sĩ chính là biểu tượng cho thế hệ thanh niên Việt Nam sẵn sàng tiếp bước cha anh, góp sức mình vào sự nghiệp bảo vệ và xây dựng đất nước.\n\nPhía trên người chiến sĩ là hình ảnh ngôi sao vàng năm cánh – biểu tượng thiêng liêng của lá cờ Tổ quốc, tượng trưng cho niềm tự hào dân tộc, tinh thần đoàn kết và khát vọng độc lập, tự do.\n\nBên trái bức tranh là hình ảnh ngọn hải đăng vững chãi, gợi lên hình ảnh những vùng biển, đảo quê hương. Ngọn hải đăng không chỉ có ý nghĩa dẫn đường cho những con tàu mà còn tượng trưng cho niềm tin, ý chí kiên cường và tinh thần bền bỉ trong công cuộc bảo vệ chủ quyền biển đảo Việt Nam.\n\nPhía bên phải là những cánh chim bồ câu đang tung bay trên bầu trời. Đó là biểu tượng của hòa bình, tự do và khát vọng về một cuộc sống tươi đẹp, không có chiến tranh.\n\nĐặc biệt, hình ảnh những bông hoa sen và lá sen ở phía dưới bức tranh tượng trưng cho vẻ đẹp thanh cao, thuần khiết, sức sống bền bỉ và phẩm chất tốt đẹp của con người Việt Nam. Hoa sen còn gợi nhắc đến truyền thống văn hóa lâu đời và tâm hồn trong sáng của dân tộc.\n\nTất cả những hình ảnh ấy được kết nối hài hòa, tạo nên một bức tranh vừa mang vẻ đẹp truyền thống, vừa thể hiện tinh thần yêu nước và khát vọng hòa bình của thế hệ trẻ hôm nay.\n\n4. Ý nghĩa của tác phẩm:\n\nBức tranh không chỉ đơn thuần là một sản phẩm mỹ thuật mà còn chứa đựng những tình cảm và suy nghĩ sâu sắc của chúng em về quê hương, đất nước. Thông qua tác phẩm, chúng em muốn thể hiện lòng biết ơn đối với các thế hệ cha anh đã hy sinh, cống hiến vì độc lập, tự do của dân tộc; đồng thời bày tỏ niềm tự hào về hình ảnh người chiến sĩ Việt Nam trong thời đại mới.\n\n5. Thông điệp gửi gắm qua tác phẩm: Qua bức tranh, chúng em muốn gửi đến mọi người thông điệp:\n\n“YÊU NƯỚC BẮT ĐẦU TỪ NHỮNG ĐIỀU GIẢN DỊ NHẤT – HÃY SỐNG\n\nCÓ TRÁCH NHIỆM, BIẾT ƠN QUÁ KHỨ, TRÂN TRỌNG HIỆN TẠI VÀ\n\nCHUNG TAY XÂY DỰNG TƯƠNG LAI ĐẤT NƯỚC.”\n\n6. Chất liệu thực hiện:\n\nTác phẩm được thực hiện bằng chất liệu giấy vẽ và bút chì. Dù được thể hiện bằng những nét vẽ giản dị, mộc mạc, bức tranh vẫn chứa đựng tình cảm chân thành, sự sáng tạo và tinh thần đoàn kết của các thành viên trong nhóm.\n\nBức tranh mang tên “Tổ quốc trong trái tim người lính” là tình cảm chân thành mà tập thể chúng em muốn gửi gắm đến quê hương, đất nước và những người chiến sĩ đang ngày đêm bảo vệ cuộc sống bình yên cho nhân dân. “Tổ quốc không chỉ ở ngoài kia, mà còn luôn hiện hữu trong trái tim mỗi người Việt Nam.”", link: "https://drive.google.com/file/d/1DW_SM3nqY1c_InShGY44_GpaG_eyhAgL/view" },
  "10D7": { text: "BẢN THUYẾT MINH BÁO TƯỜNG\n\nCHỦ ĐỀ: NGƯỜI THẦY CỦA TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\n\nTÊN TÁC PHẨM: TRI ÂN THẦY CÔ – THẮP SÁNG ƯỚC MƠ\n\nTập thể thực hiện: Lớp 10A7\n\nGiáo viên chủ nhiệm: Trần Thu Hằng\n\n1. CHỦ ĐỀ VÀ BỐ CỤC TÁC PHẨM\n\nHướng tới kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, tập thể lớp 10A7 thực hiện tác phẩm báo tường với chủ đề “Người thầy của Trường Cao đẳng Nghề số 1”. Tác phẩm được kết tinh từ tình cảm yêu quý, lòng biết ơn sâu sắc và sự kính trọng chân thành của học sinh dành cho những người thầy, người cô đang ngày ngày tận tụy giảng dạy, rèn giũa và dìu dắt chúng em trưởng thành dưới mái trường thân yêu.\n\nBố cục và hình ảnh trung tâm: Tờ báo được trình bày cân đối trên khổ giấy A0, nổi bật ở vị trí trung tâm là hình ảnh cô giáo với tà áo hồng dịu dàng, mái tóc dài, tay nâng bó hoa tươi thắm bên vòng tay quây quần của các em học sinh — biểu tượng ấm áp cho sự gắn bó, sẻ chia và lòng tri ân.\n\nTrang trí và nhận diện: Tiêu đề “Người thầy của Trường Cao đẳng Nghề số 1” được đặt trang trọng trên dải băng nổi bật, gắn liền với logo nhà trường đầy tự hào; điểm xuyết xung quanh là sắc vàng hoa hướng dương và những trái tim nhỏ, mang lại tổng thể tươi sáng, gần gũi.\n\nCác khung chuyên mục và hình thức thể hiện: Bao quanh hình ảnh trung tâm là 05 chuyên mục: “Người thầy trong trái tim em”, “Bài giảng không quên”, “Thư gửi thầy cô”, “Ngày này năm xưa” và “Đố vui” — vừa giàu cảm xúc, vừa mang tính giáo dục và tương tác. Tác phẩm được thể hiện hoàn toàn thủ công, kết hợp hài hòa giữa nét chữ viết tay, tranh vẽ minh họa và mảng màu sinh động, phân chia bố cục mạch lạc để người xem dễ dàng theo dõi.\n\n2. NỘI DUNG CÁC CHUYÊN MỤC\n\n2.1. Người thầy trong trái tim em Chuyên mục khắc họa hình ảnh người thầy giản dị mà cao quý trong tâm trí và tình cảm của học sinh. Qua từng bài viết và dòng chia sẻ mộc mạc, chúng em muốn tôn vinh sự tận tụy, tinh thần trách nhiệm cùng sự hy sinh thầm lặng của thầy cô trên bục giảng. Đây cũng là nơi gói trọn lòng kính trọng và biết ơn gửi tới những người luôn kiên nhẫn nâng bước chúng em.\n\n2.2. Bài giảng không quên Chuyên mục lưu giữ những kỷ niệm đẹp đẽ trong suốt hành trình học tập và rèn luyện dưới mái trường. Đó có thể là những tiết học lý thuyết sôi nổi trên lớp, đó là những giờ cô dạy chúng em cách giao tiếp, lễ phép chào hỏi với người lớn, thầy cô và cán bộ trong trường. Cô dạy chúng em nhiều bài học hay trong cuộc sống. Qua đó, chúng em thêm thấm thía rằng tri thức thầy cô trao truyền không chỉ là kiến thức chuyên môn, mà còn là những bài học quý giá về đạo đức, ý chí và cách làm người.\n\n2.3. Thư gửi thầy cô Đây là góc nhỏ lắng đọng để học sinh gửi gắm tâm tư, tình cảm chân thành qua những lá thư tay, vần thơ và lời nhắn nhủ. Mỗi nét chữ đều chất chứa lòng tri ân sâu sắc và lời chúc tốt đẹp nhất dành tặng thầy cô, góp phần lan tỏa truyền thống “Tôn sư trọng đạo” cao đẹp giữa thầy và trò.\n\n2.4. Ngày này năm xưa Chuyên mục ôn lại những dấu mốc lịch sử hào hùng của dân tộc, đặc biệt là ngày 22/12/1944 — Ngày thành lập Quân đội nhân dân Việt Nam. Thông qua những tư liệu cô đọng và hình ảnh minh họa trang trọng, chuyên mục giúp người đọc hiểu sâu sắc hơn về truyền thống vẻ vang của quân đội ta, từ đó bồi đắp lòng yêu nước, niềm tự hào dân tộc và tri ân các thế hệ cha anh đã cống hiến cho Tổ quốc.\n\n2.5. Đố vui Chuyên mục mang đến sắc màu tươi trẻ, sinh động cho tờ báo tường. Hệ thống câu hỏi và câu đố xoay quanh chủ đề thầy cô, mái trường và truyền thống Quân đội nhân dân Việt Nam giúp người đọc vừa thư giãn, vừa mở mang kiến thức, đồng thời tạo sự giao lưu, gắn kết giữa các thành viên trong tập thể lớp.\n\n3. Ý NGHĨA VÀ THÔNG ĐIỆP\n\nTrong môi trường đào tạo nghề và văn hóa, điều đọng lại sâu sắc nhất trong ký ức học sinh không chỉ là những trang giáo án lý thuyết, mà còn là sự kiên nhẫn, bao dung của thầy cô mỗi khi chúng em mắc lỗi hay giải bài tập sai trong giờ học. Tờ báo tường chính là lời cảm ơn mộc mạc, chân thành nhất mà tập thể\n\nlớp 10A7 muốn gửi tới các thầy, các cô.\n\nQua từng trang viết, từng góc vẽ nhỏ trên báo, tập thể lớp cũng tự nhắc nhở bản thân không ngừng nỗ lực học tập, rèn luyện tay nghề và giữ vững nề nếp, kỷ luật để xứng đáng với tâm huyết và sự tận tụy của thầy cô.\n\n4. CHẤT LIỆU VÀ VẬT LIỆU SỬ DỤNG\n\nTác phẩm được thực hiện trên khổ giấy A0 bằng hình thức vẽ và trang trí thủ công hoàn toàn. Các vật liệu chính bao gồm giấy vẽ khổ lớn, bút chì để phác thảo bố cục, bút mực viết nội dung và bút màu để tô điểm hình ảnh minh họa.\n\nNhững gam màu tươi sáng, hài hòa được phối hợp khéo léo nhằm làm nổi bật hình ảnh trung tâm và tiêu đề, kết hợp cùng kiểu chữ viết tay và họa tiết biểu tượng giàu tính thẩm mỹ.\n\nViệc lựa chọn thể hiện thủ công không chỉ tạo nên dấu ấn riêng biệt, gần gũi cho tác phẩm mà còn kết tinh tinh thần đoàn kết, sự sáng tạo và tâm huyết của từng thành viên lớp 10A7 trong suốt quá trình thực hiện.", link: "https://drive.google.com/file/d/1crnj1DJbUOx78n9F_OJJFym3ONLXesn-/view" },
  "10D8": { text: "NGÀY NÀY NĂM XƯA\n\n• 22/12/1944 – 22/12/2026 | 1 TÁC PHẨM BÁO TƯỜNG KỶ NIỆM 82 NĂM NGÀY NÀY NĂM XƯA\n\nQUÂN ĐỘI NHÂN DÂN VIỆT NAM\n\n• 22/12/1944 – 22/12/2026 DẤU MỐC LỊCH SỬ\n\nNgày 22/12/1944, tại khu rừng Trần Hưng Đạo, huyện Nguyên Bình, tỉnh Cao Bằng, Đội Việt Nam Tuyên truyền Giải phóng quân được thành lập theo chỉ thị của Chủ tịch Hồ Chí Minh. Đây là tổ chức tiền thân của Quân đội nhân dân Việt Nam ngày nay.\n\nSự ra đời của đội quân đầu tiên đánh dấu bước trưởng thành quan trọng của lực lượng vũ trang cách mạng, mở đầu truyền thống vẻ vang của Quân đội nhân dân Việt Nam.\n\nKHOẢNH KHẮC KHỞI ĐẦU\n\nHình ảnh tái hiện lễ thành lập Đội Việt Nam Tuyên truyền Giải phóng quân tại khu rừng Trần Hưng Đạo.\n\nTỪ ĐỘI QUÂN ĐẦU TIÊN ĐẾN TRUYỀN THỐNG VẺ VANG\n\nTừ những ngày đầu với lực lượng còn non trẻ, quân đội ta không ngừng trưởng thành, lớn mạnh, cùng toàn dân đấu tranh giành độc lập, bảo vệ Tổ quốc và xây dựng đất nước. Ngày 22/12 hằng năm là dịp để ôn lại truyền thống, tri ân các thế hệ cán bộ, chiến sĩ đã cống hiến cho sự nghiệp cách mạng.\n\nNGÀY NÀY NĂM XƯA\n\n• 22/12/1944 – 22/12/2026 | 2 Ý NGHĨA – THÔNG ĐIỆP\n\nGIỮ VỮNG TRUYỀN THỐNG\n\n• TIẾP BƯỚC CHA ANH Ý NGHĨA NGÀY 22/12\n\nNgày 22/12 là Ngày thành lập Quân đội nhân dân Việt Nam. Từ năm 1989, ngày này đồng thời được tổ chức là Ngày hội Quốc phòng toàn dân, thể hiện sức mạnh đoàn kết và trách nhiệm của toàn dân trong sự nghiệp xây dựng, bảo vệ Tổ quốc.\n\nTHÔNG ĐIỆP CỐT LÕI\n\n“Xây dựng lực lượng vũ trang cách mạng từ nhân dân, do nhân dân, vì nhân dân; lấy chính trị trọng hơn quân sự; gắn đấu tranh vũ trang với tuyên truyền, vận động quần chúng.”\n\nHình ảnh bộ đội trong lịch sử đấu tranh.\n\nHình ảnh Quân đội nhân dân Việt Nam trong thời bình.\n\nLỜI TRI ÂN VÀ TIẾP NỐI\n\nKỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam là dịp để thế hệ trẻ bày tỏ lòng biết ơn đối với các thế hệ cha anh, những người đã hy sinh và cống hiến vì độc lập, tự do của dân tộc. Mỗi học sinh hôm nay hãy chăm ngoan, học tập tốt, rèn luyện bản lĩnh, sống có trách nhiệm để góp phần xây dựng quê hương, đất nước.\n\nTẬP THỂ THỰC HIỆN TẬP THỂ HỌC SINH LỚP 10D8\n\nGiáo viên chủ nhiệm: Vũ Thành Công", link: "https://drive.google.com/file/d/1SzGvgU8leLyPiIbjRT8w4EXGF1WUo1Mj/view" },
  "10D9": { text: "BÀI THUYẾT TRÌNH VỀ TÁC PHẨM BÁO TƯỜNG\n\nChủ đề: QUÊ HƯƠNG – TỔ QUỐC – NGƯỜI CHIẾN SĨ\n\nLớp: 10D9\n\nGVCN: Nguyễn Sơn Tùng\n\nHS thực hiện: Tập thể học sinh lớp 10D9\n\n1. Tên tác phẩm: “ÁO LÍNH VÀ BỤI PHẤN”\n\n2. Chủ đề của tác phẩm:\n\nTác phẩm là lời tri ân sâu sắc của tập thể học sinh lớp 10D9 gửi đến những người thầy, người cô đang công tác và giảng dạy dưới mái trường quân đội – những người vừa mang trên mình trách nhiệm của người chiến sĩ, vừa thực hiện sứ mệnh cao quý của người nhà giáo.\n\nThông qua tác phẩm, chúng em mong muốn khắc họa vẻ đẹp của màu áo lính, sự tận tụy của nghề giáo, đồng thời thể hiện lòng biết ơn, niềm tự hào và tình yêu đối với quê hương, đất nước.\n\n3. Ý tưởng sáng tác:\n\nXuất phát từ lòng kính trọng và biết ơn đối với những người thầy mang màu áo lính, tập thể lớp 10D9 đã lựa chọn hai hình ảnh áo lính và bụi phấn làm biểu tượng xuyên suốt tác phẩm.\n\nMàu áo lính tượng trưng cho bản lĩnh, tinh thần kỷ luật và trách nhiệm với Tổ quốc; bụi phấn tượng trưng cho sự tận tụy, tình yêu thương và những cống hiến thầm lặng của nghề giáo. Sự kết hợp ấy khắc họa vẻ đẹp của người thầy – người chiến sĩ, tuy mang hai sứ mệnh nhưng cùng chung một lý tưởng: phụng sự Tổ quốc và xây dựng tương lai.\n\n4. Chất liệu và hình thức thể hiện:\n\nTác phẩm được thực hiện bằng nghệ thuật vẽ tranh kết hợp với kỹ thuật gấp hoa thủ công từ giấy báo, tạo nên sự hài hòa giữa hội họa và nghệ thuật trang trí. Sự kết hợp này giúp tác phẩm trở nên sinh động, giàu tính thẩm mỹ và mang dấu ấn riêng của tập thể lớp 10D9.\n\nĐiểm nhấn đặc biệt của tác phẩm là những bông hoa được tạo nên từ các trang báo. Qua từng nếp gấp tỉ mỉ, chất liệu giấy báo bình dị được biến hóa thành những đóa hoa mang vẻ đẹp mộc mạc, gợi nhắc về dấu ấn thời gian và những giá trị tốt đẹp được gìn giữ qua các thế hệ.\n\nViệc tận dụng giấy báo còn thể hiện sự sáng tạo, tinh thần tiết kiệm và ý thức bảo vệ môi trường. Mỗi nét vẽ, mỗi cánh hoa đều chứa đựng tâm huyết, sự khéo léo và tình cảm chân thành của các thành viên trong lớp.\n\n5. Ý nghĩa của tác phẩm:\n\n“Áo lính và Bụi phấn” không chỉ đơn thuần là một tác phẩm báo tường mà còn là món quà tinh thần chứa đựng tình cảm chân thành của tập thể lớp 10D9.\n\nTác phẩm thể hiện lòng biết ơn đối với những người chiến sĩ đã và đang cống hiến cho sự nghiệp xây dựng, bảo vệ Tổ quốc; đồng thời tôn vinh những người thầy, người cô đang ngày ngày gieo mầm tri thức dưới mái trường quân đội.\n\nCó những sự hy sinh không được gọi tên, có những cống hiến chẳng cần lời ca ngợi. Đó là những giờ lên lớp tận tụy, những lời nhắc nhở nghiêm khắc nhưng đầy yêu thương, những bài học không chỉ nằm trong sách vở mà còn theo chúng em suốt hành trình trưởng thành.\n\nTác phẩm cũng là lời nhắc nhở mỗi học sinh phải biết trân trọng quá khứ, nỗ lực trong hiện tại và sống có trách nhiệm với tương lai của đất nước.\n\n6. Thông điệp gửi gắm qua tác phẩm:\n\nNhân dịp kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, tập thể\n\nlớp 10D9 xin kính gửi tới các thầy giáo, cô giáo và những người chiến sĩ lời tri ân sâu sắc nhất.\n\nThời gian có thể làm ngả màu những trang báo, bụi phấn có thể tan theo năm tháng, nhưng những bài học, tình yêu thương và hình ảnh người thầy trong màu áo lính sẽ mãi khắc sâu trong trái tim chúng em.\n\nThông qua tác phẩm, tập thể lớp 10D9 xin gửi đến mọi người thông điệp:\n\n“MÀU ÁO LÍNH GÌN GIỮ BÌNH YÊN TỔ QUỐC – BỤI PHẤN GIEO MẦM\n\nTƯƠNG LAI. HAI SỨ MỆNH, MỘT LÝ TƯỞNG, MỘT TRÁI TIM DÀNH TRỌN CHO ĐẤT NƯỚC.”\n\nTập thể lớp 10D9 Trường Cao đẳng nghề số 1 – Bộ Quốc phòng", link: "https://drive.google.com/file/d/1hLjt0GSt26a2F_iMjPV1TqCDm6QccdKn/view" },
  "11B1": { text: "BÀI THUYẾT TRÌNH Ý TƯỞNG TÁC PHẨM\n\n1. Tên tác phẩm: “Tự hào Bộ đội Cụ Hồ – Vững bước dưới cờ Tổ quốc”\n\nKính thưa quý thầy cô cùng toàn thể ban giám khảo!\n\nHôm nay, tập thể lớp 11B1 xin giới thiệu tác phẩm tranh với chủ đề “Người lính Việt Nam – Vững bước dưới lá cờ Tổ quốc”. Đây là tác phẩm được chúng em thực hiện với tất cả tình cảm, lòng biết ơn và niềm tự hào dành cho những người chiến sĩ Quân đội nhân dân Việt Nam.\n\n2. Ý tưởng sáng tạo\n\nHướng tới kỷ niệm 82 năm Ngày thành lập Quân đội Nhân dân Việt nam (22/12/1944 – 22/12/2026) Tập thể lớp 11B1 đã lên ý tưởng thực hiện bức tranh với mong muốn tái hiện hình ảnh người chiến sĩ Quân đội Nhân dân Việt Nam một cách chân thực, gần gũi và đầy tự hào. Bố cục tranh được xây dựng hài hòa giữa hai mảng không gian: một bên là vẻ đẹp oai phong, kiên cường của người lính trẻ trên tuyến đầu bảo vệ Tổ quốc; một bên là sự ấm áp, nghĩa tình quân dân thắm thiết nơi hậu phương yên bình.\n\n3. Ý nghĩa của tác phẩm Từng đường nét và màu sắc trong bức tranh đều mang những tầng ý nghĩa sâu sắc:\n\nChân dung anh Bộ đội Cụ Hồ với ánh mắt kiên định, ngước nhìn lên lá cờ đỏ sao vàng tung bay phấp phới thể hiện ý chí sắt đá, lòng trung thành tuyệt đối với Đảng, với Tổ quốc và Nhân dân.\n\nKhung cảnh thiên nhiên và chim bồ câu: Những dãy núi trùng điệp, con đường uốn lượn cùng đàn chim bồ câu trắng chao liệng trên bầu trời xanh là biểu tượng cho khát vọng hòa bình, độc lập và sự bình yên của non sông đất nước hôm nay.\n\nGóc phải phía dưới: Khoảnh khắc người chiến sĩ ân cần trao món quà nghĩa tình cho bà cụ tóc bạc phơ bên mái nhà tranh giản dị khắc họa rõ nét phẩm chất cao đẹp của quân đội ta: \"Từ nhân dân mà ra, vì nhân dân phục vụ\".\n\nĐóa hoa sen hồng: Nở rộ rực rỡ ở góc trái như lời tôn vinh vẻ đẹp thanh cao, tâm hồn trong sáng và bản lĩnh kiên cường của người lính Việt Nam qua bao thế hệ.\n\n4. Thông điệp gửi gắm Qua tác phẩm, tập thể lớp 11B1 muốn gửi gắm thông điệp tri ân sâu sắc đến các thế hệ cha anh đã cống hiến, hy sinh vì nền độc lập, tự do của dân tộc.\n\nHòa bình hôm nay được đánh đổi bằng biết bao mồ hôi, công sức và sự hy sinh.Đồng thời bức tranh cũng khẳng định sức mạnh của tình đoàn kết quân – dân bền chặt và nhắc nhở thế hệ trẻ hôm nay luôn ghi nhớ truyền thống hào hùng : “Một hành trình – Một niềm tin - Một đất nước Vì vậy, lớp trẻ chúng em cần biết trân trọng lịch sử, biết ơn những người lính và có trách nhiệm xây dựng, bảo vệ quê hương, đất nước.”\n\nChúng em hiểu rằng, lòng yêu nước không chỉ thể hiện qua những lời nói lớn lao mà còn bắt đầu từ những hành động nhỏ bé hằng ngày: chăm chỉ học tập, sống có trách nhiệm, đoàn kết, yêu thương mọi người và không ngừng nỗ lực để trở thành những công dân có ích cho xã hội.\n\n5. Chất liệu thực hiện Tác phẩm được thực hiện trên nền giấy vẽ A1, sử dụng các chất liệu: màu sáp, màu nước và bút màu để tạo nên những hình ảnh sinh động, tươi sáng.\n\nChúng em lựa chọn gam màu chủ đạo là xanh lá cây, xanh da trời và đỏ. Màu xanh tượng trưng cho sức sống, thiên nhiên và màu áo người lính; màu đỏ thể hiện nhiệt huyết, lòng yêu nước và niềm tự hào dân tộc; màu trắng của cánh chim bồ câu tượng trưng cho khát vọng hòa bình.\n\nMỗi nét vẽ, mỗi mảng màu đều chứa đựng tình cảm và sự trân trọng mà chúng em muốn dành cho những người chiến sĩ Quân đội nhân dân Việt Nam.\n\n6. Tập thể thực hiện Tác phẩm là thành quả sáng tạo và sự chung tay đóng góp của tập thể lớp 11B1.\n\nGiáo viên chủ nhiệm: Cô Trần Kim Thi Mỗi thành viên đều mang đến những ý tưởng, sự nhiệt tình và tinh thần đoàn kết để cùng nhau hoàn thiện bức tranh. Đối với chúng em, đây không chỉ là một hoạt động nghệ thuật mà còn là dịp để tìm hiểu lịch sử, bày tỏ lòng biết ơn và nuôi dưỡng tình yêu quê hương, đất nước.\n\n7. Lời kết\n\nLà những học sinh đang học tập và rèn luyện dưới mái trường mang màu áo lính – Trường Cao đẳng nghề số\n\n1 - Bộ Quốc phòng, tập thể lớp 11B1 luôn ý thức được niềm vinh dự và trách nhiệm của bản thân. Bức tranh không chỉ là món quà tinh thần chào mừng ngày lễ lớn 22/12, mà còn là lời hứa của tuổi trẻ 11B1: quyết tâm ra sức học tập, rèn luyện tay nghề và đạo đức để xứng đáng với truyền thống vẻ vang của Quân đội Nhân dân Việt Nam anh hùng.\n\nChúng em xin trân trọng cảm ơn!", link: "https://drive.google.com/file/d/1ejJVMUsem38m2kPLkuDa0BDdtaIqyiF0/view" },
  "11B10": { text: "BẢN THUYẾT MINH TÁC PHẨM LỚP 11B10\n\nTên tác phẩm: Ngọn cờ Cụ Hồ, ngàn năm rực sáng.\n\nChủ đề: Hình tượng người lính Bộ đội cụ Hồ qua các thời kỳ, từ Đội Việt Nam Tuyên truyền Giải phóng quân đến Quân đội nhân dân Việt Nam hôm nay.\n\nHình thức: Tranh vẽ khổ lớn\n\nChất liệu: bút marker, sáp dầu, bút line trên giấy.\n\nLớp: 11B10\n\n1. Ý tưởng\n\nTrong cuộc sống, có những hình ảnh không cần lời giải thích vẫn khiến lòng ta xúc động. Lá cờ đỏ sao vàng tung bay là một hình ảnh như thế. Từ suy nghĩ ấy, chúng em chọn lá cờ Tổ quốc làm sợi dây kết nối các thế hệ, từ ông bà, cha mẹ đến những người học sinh như chúng em.\n\nỞ trung tâm bức tranh là một bạn học sinh đeo khăn quàng đỏ, đôi mắt cong lên, miệng cười tươi rạng rỡ, hai tay giơ cao lá cờ Tổ quốc. Bên cạnh là một cụ ông tóc bạc, gương mặt phúc hậu, cùng nâng lá cờ bằng đôi tay đã đi qua bao năm tháng. Hai nhân vật cùng giữ một lá cờ như một lời nhắn gửi: thế hệ đi trước đã gìn giữ, thế hệ hôm nay sẽ tiếp bước.\n\nPhía sau là hình ảnh người bà ôm cháu nhỏ, em bé đội nón lá và những mái nhà quen thuộc, gợi lên một cuộc sống bình yên, ấm áp. Trên nền cờ có cả cờ Đảng với búa liềm, nhắc nhở về sự lãnh đạo đã đưa dân tộc đi qua gian khó để có ngày hôm nay. Phần dưới bức tranh là một dải ngân hà màu tím hồng lấp lánh những vì sao, như con đường rộng mở phía trước đang chờ thế hệ trẻ bước tới.\n\n2. Ý nghĩa và thông điệp\n\nSự tiếp nối giữa các thế hệ. Cụ ông và em học sinh ở hai đầu cuộc đời nhưng cùng chung một niềm tin và một lá cờ. Điều đó cho thấy tình yêu nước không phải điều gì xa vời, mà được truyền từ ông bà sang cháu con qua những việc giản dị hằng ngày.\n\nLòng biết ơn và niềm tự hào dân tộc. Cuộc sống hòa bình hôm nay được đánh đổi bằng mồ hôi, công sức và cả sự hy sinh của nhiều thế hệ. Nụ cười của em học sinh trong tranh chính là nụ cười của những người được thừa hưởng thành quả ấy và biết trân trọng nó.\n\nNiềm tin vào tương lai. Dải ngân hà rực rỡ cùng những ngôi sao bay về phía trước thể hiện khát vọng vươn mình của đất nước, và cũng là ước mơ của tuổi trẻ Việt Nam.\n\nThông điệp: Mỗi học sinh hôm nay hãy học tập thật tốt, sống có ước mơ và trách nhiệm, để góp phần viết tiếp những trang sử vẻ vang của dân tộc.\n\n3. Bố cục và màu sắc\n\nBức tranh được xây dựng theo bố cục hướng lên: nhân vật chính đặt ở phía trước, lá cờ nằm ở tầm cao nhất để thu hút ánh nhìn, các hình ảnh về gia đình và quê hương lùi dần ra phía sau, tạo chiều sâu cho tác phẩm.\n\nMàu đỏ và vàng của quốc kỳ, cùng màu đỏ của khăn quàng, được dùng làm điểm nhấn chính, tạo cảm giác trang trọng và tự hào. Màu cam của chiếc áo sọc đem lại sự tươi vui, gần gũi với lứa tuổi học sinh. Phần nền sử dụng gam tím hồng và vàng nhẹ, mang đến cảm giác mơ mộng, hy vọng, đối lập với các nét vẽ giản dị của nhân vật. Các nhân vật được vẽ theo phong cách hoạt hình vui tươi, giúp tác phẩm dễ gần với người xem ở mọi lứa tuổi.\n\n4. Quá trình thực hiện\n\nNhóm bắt đầu từ việc thảo luận ý tưởng và phác thảo bố cục bằng bút chì. Sau đó, các thành viên phân công vẽ nhân vật, tô màu cờ, phối màu nền và hoàn thiện chi tiết. Trong quá trình làm, chúng em hiểu thêm rằng một tác phẩm chung chỉ đẹp khi mỗi người cùng góp sức, giống như một dân tộc chỉ mạnh khi mọi người cùng chung lòng.\n\n5. Danh sách học sinh thực hiện\n\n1. Dương Lâm Dũng\n\n2. Nguyễn Đăng Chỉnh\n\n3. Trần Mai Ninh\n\nGiáo viên chủ nhiệm: Phạm Mỹ Chinh\n\nNgoài ra còn có sự ủng hộ và động viên tinh thần của toàn bộ các bạn còn lại trong lớp.", link: "https://drive.google.com/file/d/1IK7tn_U7k6SMwuckPXLIMhwuyrWsO-QK/view" },
  "11B11": { text: "Trường Cao đẳng nghề số 1\n\nTRUNG TÂM GD VÀ ĐT VĂN HÓA\n\nTập thể lớp: 11B11\n\nBẢN THUYẾT MINH TÁC PHẨM\n\nHình thức dự thi: vẽ tranh\n\n1. Tên tác phẩm: “TỪ KHÓI LỬA ĐẾN HÒA BÌNH”\n\n2. Chủ đề: Chào mừng kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944) và ngày hội Quốc phòng toàn dân (22/12/1989) bức tranh thể hiện hình tượng “Người lính Việt Nam – Từ truyền thống đấu tranh anh hùng đến khát vọng hòa bình và xây dựng đất nước”.\n\n3. Ý tưởng sáng tác Lấy cảm hứng từ lịch sử đấu tranh hào hùng của dân tộc, bức tranh khắc họa hình ảnh người lính Việt Nam với sự kết hợp giữa hai thế hệ: người chiến sĩ trong những năm tháng kháng chiến và người lính trong thời đại hôm nay.\n\nHình ảnh người lính đứng ở vị trí trung tâm, trên nền bản đồ Việt Nam màu đỏ cùng ngôi sao vàng năm cánh, tượng trưng cho tình yêu quê hương, đất nước và tinh thần kiên cường bảo vệ chủ quyền dân tộc.\n\nHai mảng màu đối lập trong tranh thể hiện hai thời kỳ lịch sử: một bên là khói lửa chiến tranh, những mất mát, hy sinh; một bên là bầu trời xanh, thành phố hiện đại và cuộc sống thanh bình.\n\nSự đối lập ấy đã tái hiện hành trình đầy gian nan của dân tộc, từ những năm tháng chiến đấu gian khổ đến ngày hôm nay – khi đất nước được sống trong độc lập, tự do và phát triển.\n\nHình ảnh cây súng, bộ quân phục cùng những tấm huân chương trên ngực áo người chiến sĩ là biểu tượng cho lòng dũng cảm, tinh thần trách nhiệm và những cống hiến cao cả của các thế hệ quân nhân Việt Nam.\n\n4. Ý nghĩa tác phẩm\n\nTác phẩm không chỉ tái hiện hình ảnh người lính mà còn gửi gắm niềm tự hào về truyền thống vẻ vang của Quân đội nhân dân Việt Nam. Mà là biểu tượng của lòng yêu nước, ý chí kiên cường, tinh thần bất khuất và sự hy sinh thầm lặng vì độc lập, tự do của dân tộc. Những gam màu nóng của chiến tranh và sắc xanh của hòa bình tạo nên sự tương phản sâu sắc, nhắc nhở mỗi chúng ta rằng cuộc sống bình yên hôm nay được đánh đổi bằng biết bao mồ hôi, xương máu.\n\n5. Thông điệp gửi gắm “Từ khói lửa chiến tranh đến bầu trời hòa bình là cả một hành trình được viết nên bằng lòng yêu nước và sự hy sinh của các thế hệ cha anh. Thế hệ trẻ hôm nay hãy biết trân trọng quá khứ, sống có lý tưởng, trách nhiệm và không ngừng học tập, rèn luyện để tiếp bước cha anh, dựng xây và bảo vệ Tổ quốc Việt Nam thân yêu.”\n\n6. Chất liệu a. Chất liệu: Màu nước, màu bột được vẽ trên nền giấy vẽ chuyên dụng. b. Dụng cụ: Bút chì phác thảo, cọ vẽ, màu sắc và các dụng cụ hỗ trợ hoàn thiện tác phẩm.\n\nLỜI KẾT\n\n“Từ khói lửa đến hòa bình” không chỉ là tên gọi của một bức tranh mà còn là câu chuyện về lịch sử, lòng yêu nước và sự tiếp nối giữa các thế hệ người Việt Nam.\n\nThông qua tác phẩm, tập thể lớp 11B11 – Trường Cao đẳng nghề số 1 xin bày tỏ lòng biết ơn sâu sắc đến các thế hệ cán bộ, chiến sĩ Quân đội nhân dân Việt Nam. Chúng em xin hứa sẽ không ngừng học tập, rèn luyện, phát huy tinh thần trách nhiệm của tuổi trẻ, góp phần xây dựng và bảo vệ Tổ quốc.\n\nXin trân trọng cảm ơn!\n\nGIÁO VIÊN CHỦ NHIỆM\n\nHòa Tạ Thị Hòa Thái Nguyên, ngày 10 tháng 12 năm 2026\n\nHỌC SINH THỰC HIỆN\n\nDuy Phùng Đức Duy", link: "https://drive.google.com/file/d/1YhtxERtRMvHSJIiCQMinht0pgf_fd7AN/view" },
  "11B12": { text: "BẢN THUYẾT MINH TÁC PHẨM · TRANH VẼ · LỚP 11B12\n\nTRÁI TIM MÀU XANH\n\nKẾT NỐI QUÁ KHỨ – VỮNG BƯỚC TƯƠNG LAI\n\n82 năm\n\nQUÂN ĐỘI NHÂN DÂN VIỆT NAM\n\n22.12.2026\n\nTRI ÂN BIẾT ƠN\n\nTên tác phẩm: “TRÁI TIM MÀU XANH” – KẾT NỐI QUÁ KHỨ, VỮNG BƯỚC TƯƠNG LAI\n\nChủ đề: Kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026); tri ân người thầy – cán bộ quân nhân, công nhân viên chức quốc phòng của Trường Cao đẳng nghề số 1\n\nThông điệp: Thầy trò Trường Cao đẳng nghề số 1 tri ân, biết ơn, tự hào về bậc cha anh đã ngã xuống vì độc lập, tự do của Tổ quốc; nguyện học tập, sáng tạo để VỮNG TAY NGHỀ –\n\nKIẾN TẠO TƯƠNG LAI\n\nHình thức: Tranh vẽ khổ giấy A1 – Lớp 11B12\n\nKÍNH GỬI BAN TỔ CHỨC VÀ CÁC THẦY CÔ KÍNH MẾN!\n\nÝ tưởng. Chúng em, tập thể lớp 11B12 – Trường Cao đẳng nghề số 1, xin gửi đến các thầy cô bức tranh “TRÁI TIM MÀU XANH” như một lá thư tri ân. Ý tưởng bắt nguồn từ hình ảnh rất đỗi thân thương ở ngôi trường nghề của mình: người thầy đứng lớp cũng chính là người lính – cán bộ quân nhân, công nhân viên chức quốc phòng – vừa làm nhiệm vụ của Tổ quốc, vừa lặng lẽ dạy nghề, dạy người cho thế hệ trẻ. Giữa tranh, trong khung trái tim màu xanh – màu của quân phục và của niềm tin – người thầy áo lính cùng hai học sinh chụm đầu bên một cuốn sách mở, nơi tri thức, tay nghề và lòng yêu nước được trao truyền từ thế hệ này sang thế hệ khác.\n\nBố cục và hình ảnh. Tranh đi từ quá khứ đến tương lai. Bên trái, khung giấy “82 năm Ngày thành lập Quân đội nhân dân Việt Nam” cùng đoàn quân cắm cờ trên đỉnh đồi gợi lại truyền thống hào hùng.\n\nBên phải, khung giấy “Người thầy của Trường Cao đẳng nghề số 1” dành cho lời tri ân của học trò. Lá cờ đỏ sao vàng và đôi chim bồ câu tượng trưng cho độc lập, hòa bình; những đóa hướng dương luôn hướng về ánh sáng tượng trưng cho niềm tin, lòng biết ơn và khát vọng vươn lên.\n\nÝ nghĩa và thông điệp. Hòa bình hôm nay được đổi bằng máu xương của bao thế hệ cha anh đã ngã xuống vì độc lập, tự do của Tổ quốc. Thầy trò Trường Cao đẳng nghề số 1 xin được “Tri ân – Biết ơn – Tự hào” về những người đi trước, và nguyện biến lòng biết ơn ấy thành hành động: chăm chỉ học tập, rèn luyện kỷ luật, không ngừng sáng tạo để “Vững tay nghề – Kiến tạo tương lai”, xứng đáng với truyền thống “Bộ đội Cụ Hồ”. Có những trái tim đã ngừng đập để đất nước mãi bình yên; và có những trái tim màu xanh vẫn ngày ngày thắp lửa nghề cho học trò. Mỗi đôi bàn tay vững nghề hôm nay chính là viên gạch dựng xây đất nước ngày mai.\n\nChất liệu và bố cục. Tranh vẽ tay, tô màu thủ công trên giấy khổ A1. Bố cục gồm: (1) Tiêu đề “TRÁI TIM MÀU XANH”; (2) Khung “82 năm Ngày thành lập Quân đội nhân dân Việt Nam”; (3) Khung “Người thầy của Trường Cao đẳng nghề số 1”; (4) Khung trái tim “Thầy – Trò – Sách – Nghề”; (5)\n\nKhẩu hiệu “Vững tay nghề – Kiến tạo tương lai”.\n\nChúng em xin chân thành cảm ơn các thầy cô! Tri ân – Biết ơn – Tự hào!\n\nTẬP THỂ LỚP 11B12 TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\n\nCùng gửi lời tri ân đến các thầy cô.\n\nGIÁO VIÊN CHỦ NHIỆM CÔ CHUNG THỊ YẾN\n\n(Giáo viên chủ nhiệm lớp 11B12)\n\nVững tay nghề – Kiến tạo tương lai", link: "https://drive.google.com/file/d/13pipJxZussQhd49Xfg6GiGnT82tVLsFp/view" },
  "11B2": { text: "BÀI THUYẾT TRÌNH Ý TƯỞNG TÁC PHẨM\n\n• LỚP 11B2\n\nTỔ QUỐC TRONG TIM – TỰ HÀO BIÊN CƯƠNG, HẢI\n\nĐẢO Chào mừng kỷ niệm Ngày thành lập Quân đội Nhân dân Việt Nam 22/12\n\n1. TÊN Ý TƯỞNG\n\n“Tổ quốc trong tim – Tự hào biên cương, hải đảo”.\n\n2. Ý TƯỞNG SÁNG TẠO\n\nTác phẩm được xây dựng với bố cục hài hòa, lấy hình ảnh trung tâm là người chiến sĩ Quân đội nhân dân Việt Nam trong tư thế giơ tay chào điều lệnh đầy trang nghiêm, tự hào và rạng rỡ.\n\nPhía sau lưng người chiến sĩ là lá cờ đỏ sao vàng tung bay phấp phới trên nền trời trong xanh, tượng trưng cho độc lập, chủ quyền thiêng liêng và sức mạnh bất diệt của dân tộc Việt Nam.\n\nBên cạnh hình tượng người lính là bản đồ hình chữ S của đất nước Việt Nam trọn vẹn, nối liền dải đất liền thân yêu với hai quần đảo Hoàng Sa và Trường Sa thân thuộc giữa biển khơi. Các chi tiết đường nét đứt kết hợp mảng màu tươi sáng tạo nên cảm giác vừa gần gũi, sinh động, vừa khẳng định sự gắn kết máu thịt không thể tách rời giữa đất liền và biển đảo.\n\nTổng thể bức tranh hướng đến một chủ đề xuyên suốt: Hình ảnh Tổ quốc vẹn toàn luôn nằm trong trái tim mỗi người con đất Việt, và người chiến sĩ chính là lá chắn vững chắc bảo vệ từng tấc đất, vùng trời, vùng biển thiêng liêng của quê hương.\n\n3. Ý NGHĨA CỦA TÁC PHẨM\n\nTác phẩm không chỉ tôn vinh vẻ đẹp kiên trung, lạc quan của người lính Cụ Hồ mà còn khẳng định mạnh mẽ chủ quyền biên cương, hải đảo của Việt Nam.\n\nHình ảnh người chiến sĩ giơ tay chào bên lá cờ Tổ quốc thể hiện lòng trung thành tuyệt đối, sự sẵn sàng cống hiến tuổi xuân để giữ gìn sự bình yên cho nhân dân.\n\nHình ảnh bản đồ Việt Nam cùng quần đảo Hoàng Sa, Trường Sa nhắc nhở mỗi chúng ta về sự toàn vẹn lãnh thổ mà bao thế hệ cha ông đã đổ xương máu để gìn giữ và trao truyền lại cho hôm nay.\n\nQua đó, tác phẩm khơi dậy niềm tự hào dân tộc, tình yêu quê hương đất nước sâu sắc và ý thức trách nhiệm của thế hệ trẻ đối với sự nghiệp xây dựng, bảo vệ chủ quyền biển đảo Tổ quốc.\n\nBài thuyết trình ý tưởng tác phẩm\n\n• Lớp 11B2 Page 1 of 2\n\n4. THÔNG ĐIỆP GỬI GẮM\n\n“Tổ quốc không chỉ là dải đất liền hình chữ S, mà còn là từng ngọn sóng, từng hòn đảo nơi đầu sóng ngọn gió. Hoàng Sa, Trường Sa mãi mãi là máu thịt của Việt Nam”.\n\nTác phẩm muốn nhắn gửi đến thế hệ trẻ hãy luôn khắc ghi trong tim hình bóng quê hương, biết ơn sự hy sinh thầm lặng của những người lính đang ngày đêm canh giữ biên cương, hải đảo.\n\nMỗi học sinh hôm nay cần biến tình yêu Tổ quốc thành hành động thiết thực: chăm chỉ học tập, rèn luyện đạo đức, tìm hiểu lịch sử - địa lý nước nhà và tích cực tham gia các hoạt động hướng về biển đảo quê hương.\n\n5. CHẤT LIỆU THỰC HIỆN\n\nGiấy vẽ khổ A1 (hoặc khổ giấy theo quy định).\n\nMàu vẽ (màu nước/màu sáp/màu dạ) để thể hiện các mảng màu tươi sáng, nổi bật sắc đỏ cờ Tổ quốc và màu xanh áo lính, biển trời.\n\nBút chì dùng để phác thảo hình tượng nhân vật, bản đồ và các chi tiết.\n\nBút đi nét, cọ vẽ và các dụng cụ hỗ trợ hoàn thiện tác phẩm.\n\n6. DANH SÁCH HỌC SINH THỰC HIỆN\n\nSTT Họ và tên Vai trò Nguyễn Phương Thảo\n\nHọc sinh thực hiện – Lớp 11B2 Nông Huyền Trang\n\nHọc sinh thực hiện – Lớp 11B2\n\nGiáo viên chủ nhiệm: Nguyễn Thị Thu Hà\n\nGiáo viên hướng dẫn\n\n7. LỜI KẾT\n\nThông qua tác phẩm, chúng em muốn bày tỏ lòng biết ơn sâu sắc và niềm tự hào vô bờ bến đối với các chiến sĩ Quân đội nhân dân Việt Nam – những người đang ngày đêm chắc tay súng bảo vệ bình yên cho Tổ quốc từ đất liền đến hải đảo xa xôi.\n\nChúng em hiểu rằng, được sống, học tập dưới bầu trời hòa bình hôm nay là nhờ công lao to lớn của các thế hệ cha anh và sự hy sinh thầm lặng của người lính. Vì vậy, thế hệ trẻ chúng em xin hứa sẽ không ngừng nỗ lực học tập, rèn luyện để xứng đáng là những chủ nhân tương lai của đất nước, góp phần xây dựng Việt Nam ngày càng giàu mạnh, văn minh.\n\nDù ở bất cứ nơi đâu, trong tim mỗi người Việt Nam luôn trọn vẹn hai tiếng “Tổ quốc” thiêng liêng!\n\nChúng em xin trân trọng cảm ơn!\n\nBài thuyết trình ý tưởng tác phẩm\n\n• Lớp 11B2 Page 2 of 2", link: "https://drive.google.com/file/d/1fFG8NY6ZYV6Bp8vMAanwPJVyMITPNo9T/view" },
  "11B3": { text: "BÀI THUYẾT MINH BÁO TƯỜNG\n\nChủ đề: “Sắc xanh trên bục giảng”\n\nChào mừng kỷ niệm 82 năm Ngày thành lập Quân đội Nhân dân Việt Nam\n\n(22/12/1944 – 22/12/2026)\n\nHòa chung không khí thi đua sôi nổi của tuổi trẻ cả nước hướng tới kỷ niệm 82 năm Ngày thành lập Quân đội Nhân dân Việt Nam (22/12/1944 – 22/12/2026), tập thể Chi đoàn lớp 11B3 thuộc Liên chi đoàn Trung tâm Giáo dục & Đào tạo Văn hóa – Trường Cao đẳng Nghề số 1 (Bộ Quốc phòng) trân trọng giới thiệu ấn phẩm báo tường mang tên “Sắc xanh trên bục giảng”, gắn với chủ đề “Người thầy của Trường Cao đẳng Nghề số 1”. Đây là món quà tinh thần đầy ý nghĩa mà tập thể lớp gửi gắm tình cảm kính trọng, lòng biết ơn sâu sắc tới các thầy giáo, cô giáo đang ngày đêm miệt mài cống hiến dưới mái trường mang màu áo lính.\n\n1. Ý nghĩa nhan đề và bố cục nghệ thuật\n\nVề nhan đề: Tựa đề “Sắc xanh trên bục giảng” được đặt trang trọng ở vị trí trung tâm với đường nét mềm mại, ấm áp nhưng vẫn toát lên khí chất trang nghiêm. “Sắc xanh” không chỉ gợi lên màu xanh áo lính đặc trưng của Trường Cao đẳng Nghề số 1 – Bộ Quốc phòng, mà còn là biểu tượng của niềm tin, sức trẻ, sự tận tụy và lý tưởng giáo dục cao đẹp của những người thầy quân nhân.\n\nVề bố cục tổng thể: Tờ báo được trình bày hài hòa trên nền giấy sáng trang nhã, kết hợp tinh tế giữa nghệ thuật tạo hình và nội dung tuyên truyền. Phần đầu báo nổi bật với hình ảnh lá cờ Tổ quốc tung bay, cành hoa đào nở rộ, đàn chim bồ câu hòa bình cùng khung cảnh ngôi trường khang trang. Đặc biệt, hình ảnh người thầy giáo mặc quân phục chỉ tay lên tấm bảng xanh bên cạnh cô giáo trong tà áo dài trắng tinh khôi, cùng các biểu tượng đặc trưng của đào tạo nghề và kỹ thuật (bánh răng, thước ê-ke, compa, trang sách) đã khắc họa sinh động sự giao thoa giữa kỷ luật quân đội, tri thức văn hóa và tay nghề thực tiễn.\n\n2. Nội dung các chuyên mục tiêu biểu\n\nXã luận – “Thầy cô trong trái tim em”: Mở đầu mạch cảm xúc của tờ báo, chuyên mục xã luận là những dòng tâm sự chân thành, mộc mạc về vai trò dìu dắt, truyền lửa của thầy cô trong hành trình học tập và trưởng thành của học sinh lớp 11B3.\n\nKý sự – “Người thầy mặc áo lính”: Khắc họa chân thực và xúc động hình ảnh những người thầy giáo mang quân hàm trên bục giảng và trong xưởng thực hành. Qua đó tôn vinh tinh thần trách nhiệm, sự chuẩn mực, tận tâm rèn giũa cả tri thức lẫn tác phong kỷ luật cho các thế hệ học viên.\n\nChuyên mục “Bài giảng không quên”: Được thiết kế sáng tạo trên khung hình chiếc bảng xanh quen thuộc với phấn trắng và các dụng cụ học tập, chuyên mục lưu giữ những bài học sâu sắc, những giờ thực hành đáng nhớ và lời dạy tâm huyết của thầy cô làm hành trang vững chắc cho tương lai.\n\nThơ – “Thư gửi thầy cô”: Trình bày trên nền cuộn giấy cổ điển điểm xuyết bút lông, nghiên mực, hoa sen và khóm tre xanh, những vần thơ lắng đọng thể hiện tình cảm tri ân sâu nặng, lời chúc sức khỏe và niềm tự hào của học trò dành cho những người lái đò thầm lặng.\n\nChuyên mục “Ngày này năm xưa & Đố vui”: Thiết kế dưới dạng cuốn sổ mở sinh động, giúp người đọc cùng ôn lại dấu mốc lịch sử hào hùng ngày 22/12/1944 – Ngày thành lập Đội Việt Nam Tuyên truyền Giải phóng quân, kết nối với chặng đường 82 năm xây dựng và trưởng thành của Quân đội Nhân dân Việt Nam hôm nay qua các câu hỏi đố vui bổ ích.\n\n3. Thông điệp gửi gắm\n\nTờ báo tường “Sắc xanh trên bục giảng” là kết tinh từ tinh thần đoàn kết, sự sáng tạo và tấm lòng tri ân của toàn thể đoàn viên, thanh niên Chi đoàn lớp 11B3. Thông qua từng nét vẽ, từng trang viết, tập thể lớp xin gửi lời chúc mừng tốt đẹp nhất tới các thầy giáo, cô giáo nhân dịp kỷ niệm 82 năm Ngày thành lập Quân đội Nhân dân Việt Nam; đồng thời bày tỏ quyết tâm ra sức học tập, rèn luyện đạo đức và tay nghề để xứng đáng với sự dạy dỗ của thầy cô và truyền thống vẻ vang của Trường Cao đẳng Nghề số 1 – Bộ Quốc phòng.\n\nTRƯỜNG CAO ĐẲNG NGHỀ SỐ 1 - BQP LIÊN CHI ĐOÀN TT GD&ĐT VĂN HÓA CHI ĐOÀN LỚP 11B3 | CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM Độc lập - Tự do - Hạnh phúc Thái Nguyên, ngày 12 tháng 12 năm 2026\n\nTM. CHI ĐOÀN LỚP 11B3 BÍ THƯ", link: "https://drive.google.com/file/d/1aacerSjrNEfKeehYF-3Ws1R_6fGSsZNm/view" },
  "11B4": { text: "THUYẾT MINH TÁC PHẨM DỰ THI\n\nSắc màu áo lính – Sáng mãi niềm tin\n\n1. Chủ đề\n\nTác phẩm hướng đến chủ đề ca ngợi hình ảnh người chiến sĩ Quân đội nhân dân Việt Nam, thể hiện lòng biết ơn, niềm tự hào đối với các thế hệ cán bộ, chiến sĩ đã hy sinh, cống hiến vì độc lập, tự do và bình yên của Tổ quốc. Qua đó, chào mừng kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026).\n\n2. Ý tưởng\n\nBức tranh lấy hình ảnh ba người chiến sĩ thuộc các lực lượng khác nhau của Quân đội nhân dân Việt Nam làm trung tâm, tượng trưng cho tinh thần đoàn kết, thống nhất và sức mạnh của quân đội. Phía sau là lá cờ đỏ sao vàng tung bay kiêu hãnh, cùng hình ảnh chim bồ câu trắng tượng trưng cho khát vọng hòa bình. Hình ảnh xe tăng và cột mốc chủ quyền thể hiện nhiệm vụ bảo vệ vững chắc lãnh thổ đất nước. Phía dưới, những bông hoa hướng dương vàng rực rỡ tượng trưng cho niềm tin, hy vọng và lòng biết ơn của thế hệ trẻ đối với các thế hệ cha anh.\n\n3. Ý nghĩa\n\nTác phẩm khắc họa vẻ đẹp của người lính Việt Nam trong sự nghiệp xây dựng và bảo vệ Tổ quốc. Mỗi màu áo mang một nhiệm vụ riêng nhưng đều chung một lý tưởng, một tình yêu quê hương và tinh thần sẵn sàng cống hiến. Bức tranh đồng thời thể hiện khát vọng về một đất nước hòa bình, độc lập, phát triển và nhắc nhở thế hệ trẻ luôn trân trọng những giá trị mà cha ông đã gìn giữ, vun đắp.\n\n4. Thông điệp\n\n“Dù trong bất cứ màu áo nào, người chiến sĩ Quân đội nhân dân Việt Nam vẫn luôn mang trong mình một trái tim yêu nước, một ý chí kiên cường và niềm tin son sắt với Tổ quốc. Thế hệ trẻ hôm nay quyết tâm học tập, rèn luyện, tiếp bước cha anh, góp phần xây dựng và bảo vệ Tổ quốc Việt Nam thân yêu.”\n\n5. Chất liệu thực hiện Giấy vẽ A1, bút chì, bút viền, màu vẽ nước và các dụng cụ phục vụ quá trình phác họa, tô màu, hoàn thiện tác phẩm.\n\n6. Danh sách học sinh thực hiện\n\n- Hoàng Bảo Yến Nhi\n\n- Lê Bình Nguyên Ánh\n\n- Nguyễn Ngọc Bích\n\n- Lý Như Ý\n\n- Phan Khánh Linh\n\n7. Giáo viên chủ nhiệm lớp : Bế Tuấn Anh", link: "https://drive.google.com/file/d/17m9Rk-9nUCpiKZnbRAap4Dq03SVvfr1V/view" },
  "11B5": { text: "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1\n\nLớp 11B5\n\nBẢN THUYẾT MINH TÁC PHẨM BÁO TƯỜNG “MỘT ĐỜI ÁO LÍNH – MỘT ĐỜI GIEO CHỮ”\n\nTên tác phẩm Một đời áo lính – Một đời gieo chữ\n\nChủ đề Người thầy của Trường Cao đẳng nghề số 1\n\nHình thức Báo tường, khổ giấy A0\n\nGiáo viên chủ nhiệm Cô Ngô Thanh Huyền\n\nHọc sinh thực hiện Hồ Thảo Nhi; Nguyễn Thị Thanh Hà; Nguyễn Mỹ Uyên; Nông Thị Tiên cùng tập thể lớp 11B5\n\nNgười thầy là người mở lối cho học trò đi vào tri thức; người lính là người giữ cho đất nước bình yên để tri thức ấy được đơm hoa. Khi hai hình ảnh gặp nhau ở một con người, đó là những người thầy mặc áo lính của Trường Cao đẳng nghề số 1 – nguồn cảm hứng để tập thể lớp 11B5 thực hiện tác phẩm này.\n\nI. Ý TƯỞNG VÀ Ý NGHĨA TÊN GỌI\n\nDưới mái trường quân đội, người thầy mang một vẻ đẹp rất riêng. Thầy cô không chỉ truyền đạt kiến thức, hướng dẫn học tập và rèn luyện nghề nghiệp mà còn lặng lẽ hun đúc trong mỗi học trò ý chí, bản lĩnh, tác phong và tinh thần kỷ luật của người lính. Với chúng em, mỗi bài giảng là một bài học về nghề, và mỗi tấm gương trên bục giảng là một bài học về cách làm người.\n\n“Một đời áo lính” là lòng yêu nước, tinh thần trách nhiệm và sự cống hiến cho Tổ quốc – những phẩm chất không nằm ở lời nói mà thể hiện trong từng nếp sống, từng việc làm. “Một đời gieo chữ” là sự tận tụy, kiên trì và tâm huyết với sự nghiệp giáo dục; mỗi con chữ được gieo xuống hôm nay là một hạt mầm của tri thức và nhân cách, nảy nở thành hành trang cho cả một đời học trò.\n\nChữ “một đời” đặt ở cả hai vế để nói rằng áo lính và con chữ ở người thầy không phải hai cuộc đời, mà là một: cùng một lý tưởng sống vì đất nước, vì thế hệ mai sau. Đó cũng là lời tri ân mà tập thể lớp gửi đến những người thầy, người cô đang âm thầm cống hiến dưới mái trường thân yêu.\n\nII. CHẤT LIỆU VÀ BIỂU TƯỢNG\n\nTác phẩm thực hiện trên giấy A0, sử dụng bút dạ và màu nước để viết, vẽ và trang trí, với màu sắc gần gũi, nét vẽ sinh động. Hai biểu tượng làm điểm nhấn là bản đồ Việt Nam hình chữ S và người lái đò. Bản đồ hình chữ S là quê hương, đất nước và niềm tự hào dân tộc – nơi người lính cầm súng và người thầy cầm phấn cùng chung một sứ mệnh giữ gìn, xây đắp. Người lái đò lặng lẽ chèo lái, đưa hết chuyến này đến chuyến khác cập bến bờ tri thức rồi lại quay về đón những lứa học trò kế tiếp, không đòi hỏi được nhớ tên. Đặt hai hình ảnh bên nhau, chúng em muốn nói rằng tình yêu Tổ quốc và lòng biết ơn thầy cô vốn chung một nguồn cội.\n\nIII. CÁC CHUYÊN MỤC\n\n• Lời ngỏ – Nét chữ tri ân: mở đầu hành trình, gửi gắm tình cảm, lòng biết ơn và giới thiệu ý nghĩa chung của tờ báo.\n\n• Thầy cô trong trái tim em: những tâm tình của học trò dành cho người đã tận tâm dạy dỗ, dìu dắt mình trên hành trình trưởng thành.\n\n• Người thầy mặc áo lính: chân dung những người thầy mang màu xanh quân phục, nghiêm túc trong tác phong, tận tụy trên bục giảng; dạy kiến thức, đồng thời dạy kỷ luật, trách nhiệm và ý chí vươn lên.\n\n• Bài giảng không quên: lưu giữ dấu ấn từ các giờ lý thuyết, buổi thực hành và những lời chỉ bảo của thầy cô – bởi mỗi bài học hôm nay chính là hành trang cho con đường ngày mai.\n\n• Thư gửi thầy cô: lời tri ân đến toàn thể thầy cô; kính trọng cô giáo chủ nhiệm Ngô Thanh Huyền, người luôn quan tâm, đồng hành cùng tập thể lớp, và thầy hiệu trưởng Trung tá Nguyễn Hữu Tiệp, người góp phần xây dựng và phát triển mái trường.\n\n• Ngày này năm xưa: hướng tới kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026). Từ Đội Việt Nam Tuyên truyền Giải phóng quân với 34 chiến sĩ ngày ấy, qua 82 năm xây dựng, chiến đấu và trưởng thành, Quân đội nhân dân Việt Nam đã viết nên những trang sử vẻ vang, bảo vệ độc lập, chủ quyền và toàn vẹn lãnh thổ. Với học sinh đang học dưới mái trường quân đội, đây là niềm tự hào và cũng là lời nhắc: học tập, rèn luyện, sống có kỷ luật và trách nhiệm chính là cách nối tiếp truyền thống ấy.\n\n• Đố vui – Góc thơ: tạo sự sinh động, gần gũi, giúp người đọc vừa mở rộng hiểu biết vừa cảm nhận sâu hơn tình cảm của tập thể lớp.\n\nIV. THÔNG ĐIỆP\n\nNgười xưa dạy “Không thầy đố mày làm nên”; Bác Hồ cũng căn dặn: “Vì lợi ích mười năm thì phải trồng cây, vì lợi ích trăm năm thì phải trồng người.” Người thầy khoác áo lính chính là người trồng người bằng cả hai điều quý giá: tri thức và nhân cách. Qua tác phẩm, tập thể lớp muốn nhắn gửi ba điều:\n\n• Biết ơn: mỗi thành quả của học trò hôm nay đều có dấu chân thầm lặng của thầy cô; biết ơn không chỉ nói trong ngày lễ mà phải thể hiện bằng việc học tập chăm chỉ mỗi ngày.\n\n• Kỷ luật: kỷ luật không phải là sự gò bó, mà là nền tảng của bản lĩnh và là điều kiện để mỗi người trưởng thành, vững vàng trong nghề nghiệp và cuộc sống.\n\n• Tự hào và trách nhiệm: học tập dưới mái trường quân đội là vinh dự, và vinh dự ấy đi kèm trách nhiệm nối tiếp truyền thống vẻ vang của dân tộc, của Quân đội và của nhà trường.\n\nTập thể lớp 11B5 xin gói những điều ấy trong thông điệp của tờ báo:\n\n“Người thầy mang màu áo lính không chỉ gieo những con chữ trên trang giấy, mà còn gieo vào tâm hồn học trò lòng yêu nước, ý chí, kỷ luật và khát vọng cống hiến. Một đời tận tụy với màu áo lính, một đời bền bỉ với sự nghiệp trồng người – đó là vẻ đẹp đáng trân trọng và mãi được khắc ghi.”\n\nTờ báo tuy chỉ là một sản phẩm nhỏ, nhưng chất chứa tình cảm, sự cố gắng và lòng biết ơn chân thành của tất cả thành viên lớp 11B5. Chúng em xin hứa sẽ không ngừng học tập, rèn luyện, xứng đáng với sự dạy dỗ và kỳ vọng của thầy cô.", link: "https://drive.google.com/file/d/1i-qNaVMqmUyl7OwTGtDQJMfMTEeYwiuf/view" },
  "11B6": { text: "BẢN THUYẾT MINH TÁC PHẨM\n\nBẢN THUYẾT MINH TÁC PHẨM\n\nSẮC XANH NGƯỜI LÍNH – NIỀM TỰ HÀO VIỆT NAM\n\n1. Chủ đề\n\nTác phẩm hướng đến chủ đề ca ngợi hình ảnh Bộ đội Cụ Hồ, thể hiện lòng biết ơn đối với Bác Hồ và các thế hệ chiến sĩ đã hy sinh, cống hiến vì độc lập, tự do và bình yên của Tổ quốc.\n\n2. Ý tưởng\n\nBức tranh lấy hình ảnh Bác Hồ và hai chú bộ đội làm trung tâm. Phía sau là lá cờ đỏ sao vàng tượng trưng cho Tổ quốc; chim bồ câu thể hiện khát vọng hòa bình; hoa sen tượng trưng cho vẻ đẹp thanh cao của dân tộc Việt Nam. Hình ảnh núi non và đài tưởng niệm góp phần tạo nên không gian quê hương giàu truyền thống.\n\n3. Ý nghĩa\n\nTác phẩm thể hiện tình yêu quê hương, đất nước và sự trân trọng đối với những người lính đang ngày đêm bảo vệ chủ quyền, bình yên cho nhân dân. Qua đó, nhắc nhở thế hệ trẻ biết ơn quá khứ, tự hào về truyền thống dân tộc và tiếp nối những phẩm chất tốt đẹp của người lính Cụ Hồ.\n\n4. Thông điệp\n\n“Tuổi trẻ hôm nay tự hào truyền thống Bộ đội Cụ Hồ, quyết tâm học tập, rèn luyện và cống hiến để xây dựng, bảo vệ Tổ quốc Việt Nam ngày càng giàu đẹp, hòa bình.”\n\n5. Chất liệu thực hiện Giấy vẽ khổ A1, bút chì, bút viền, sáp màu và các dụng cụ tô màu.\n\n6. Danh sách học sinh thực hiện\n\n1. Hoàng Công Quảng\n\n2. Nguyễn Ngọc An\n\n3. Toàn Lê Nhật Huy\n\n4. Lê Mạnh Cường\n\n5. Phùng Phi Hoàng\n\n6. Nguyễn Văn Sang\n\n7.\n\nGiáo viên chủ nhiệm: Lê Trần Thảo Nguyên", link: "https://drive.google.com/file/d/1cA64oev5zxBGucKf6n9oDnm5tB6wdJ-x/view" },
  "11B7": { text: "PHIẾU GIỚI THIỆU TÁC PHẨM\n\nChào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026)\n\n★ Tên tác phẩm: Tranh vẽ “DẤU CHÂN QUÂN HÀNH” (Chủ đề: Hình tượng người lính Bộ đội Cụ Hồ qua các thời kì)\n\n★\n\nĐơn vị thực hiện: Chi đoàn 11B7 – Trung tâm GD & ĐT Văn hóa (GVCN: Nguyễn Vũ Thùy Linh)\n\n★ Ý tưởng sáng tác & Ý nghĩa tác phẩm:\n\nBức tranh “Dấu chân quân hành” là một tác phẩm hội họa đầy tâm huyết, khắc họa sinh động, thiêng liêng hành trình vĩ đại của hình tượng người lính Bộ đội Cụ Hồ suốt các thời kỳ lịch sử.\n\nXuyên suốt tác phẩm là dòng chảy thời gian của những “dấu chân quân hành” không mỏi:\n\n- Trong các cuộc kháng chiến cứu nước: Hình ảnh những người chiến sĩ kiên cường, quả cảm từ người lính mũ nan, nón cối xông pha lửa đạn, sẵn sàng hy sinh xương máu, tuổi thanh xuân để giữ vững từng tấc đất thiêng liêng hình chữ S, giành lại độc lập, tự do cho dân tộc.\n\n- Giữa thời bình hôm nay: Tiếp nối truyền thống hào hùng, người lính can trường hiện diện trên mọi mặt trận: từ người chiến sĩ hải quân kiên trung nơi đầu sóng ngọn gió bảo vệ vùng biển đảo Hoàng Sa, Trường Sa, đến người lính trên thao trường nắng gió, người lính thợ trong nhà xưởng quốc phòng, và đặc biệt là hình ảnh “màu xanh áo lính” trong học đường – những người bộ đội làm giáo viên, cùng màu áo xanh đặc trưng của học sinh, học viên Trường Cao đẳng nghề số 1 vừa học văn hóa vừa rèn luyện tay nghề, kỷ luật quân đội. Dù ở thời kỳ nào, tinh thần thép, ý chí sắt đá và lòng trung thành vì nhân dân phục vụ vẫn luôn vẹn nguyên, kiên định.\n\nBố cục bức tranh kết hợp hài hòa chân dung các thế hệ chiến sĩ, dải đất hình chữ S, cánh chim hòa bình và huy hiệu Quân đội nhân dân Việt Nam quang vinh, thể hiện hành trình tiếp nối bền bỉ qua các thế hệ.\n\n★ Thông điệp gửi gắm:\n\nTác phẩm là tiếng lòng tri ân sâu sắc gửi tới các thế hệ cha anh, đồng thời gửi gắm thông điệp ý nghĩa đến học sinh, học viên Trường Cao đẳng nghề số 1 – Bộ Quốc phòng và thế hệ trẻ ngày nay:\n\nHãy trân quý nền hòa bình hôm nay, ra sức thi đua học tập, rèn đức luyện tài theo phương châm “Thực học – Thực hành – Kỷ luật – Hiệu quả – Phụng sự Tổ quốc”. Nuôi dưỡng lý tưởng cách mạng, vững vàng tay nghề, sẵn sàng cống hiến sức trẻ và tiếp bước những “dấu chân quân hành” để xây dựng và bảo vệ vững chắc Tổ quốc Việt Nam xã hội chủ nghĩa.\n\nThiết thực lập thành tích chào mừng kỷ niệm 82 năm Ngày thành lập QĐNDVN và 37 năm Ngày hội Quốc phòng toàn dân (22/12/1944 – 22/12/2026).", link: "https://drive.google.com/file/d/13dwo5V6ZB5lOI2kI_ZZPwXcyWkyyS5Hy/view" },
  "11B8": { text: "BÀI THUYẾT MINH Ý TƯỞNG TÁC PHẨM:\n\nNƠI ĐẦU SÓNG – GIỮ TRỌN BÌNH YÊN TỔ QUỐC\n\nChủ đề chào mừng kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12\n\nTác giả: Tập thể lớp 11B8Bức tranh “Nơi đầu sóng – Giữ trọn bình yên Tổ quốc” là lời tri ân sâu sắc mà tập thể lớp 11B8 muốn gửi tới các thế hệ cán bộ, chiến sĩ Quân đội nhân dân Việt Nam – những người đã và đang ngày đêm cống hiến, hy sinh để bảo vệ độc lập, chủ quyền và sự bình yên của đất nước.\n\nNổi bật trong bức tranh là hình ảnh những người lính khoác trên mình màu áo xanh thân thương, hiên ngang đứng trên những ghềnh đá ven biển. Mỗi người một nhiệm vụ, một tư thế khác nhau nhưng tất cả đều toát lên vẻ đẹp của người chiến sĩ cách mạng: dũng cảm, kiên cường, trách nhiệm và luôn sẵn sàng chiến đấu vì Tổ quốc. Người lính cầm ống nhòm quan sát biển xa, người đưa tay chỉ hướng về phía chân trời, người chắc tay súng trong tư thế cảnh giác. Những hình ảnh ấy khắc họa tinh thần cảnh giác, ý chí quyết tâm và trách nhiệm cao cả của người lính nơi tuyến đầu Tổ quốc.\n\nPhía xa là biển xanh bao la, những cánh chim hải âu tung bay trên nền trời rộng mở và con tàu mang lá cờ đỏ sao vàng đang vững vàng rẽ sóng vươn khơi. Tất cả tạo nên khung cảnh vừa hùng vĩ, vừa thanh bình, thể hiện tình yêu biển đảo quê hương và khát vọng về một đất nước hòa bình, phát triển. Những bông hoa nhỏ bên ghềnh đá càng tô điểm thêm sức sống, tượng trưng cho niềm tin, hy vọng và vẻ đẹp bất diệt của quê hương Việt Nam.\n\nQua tác phẩm, tập thể lớp 11B8 muốn gửi gắm thông điệp: Bình yên của Tổ quốc hôm nay được đánh đổi bằng biết bao mồ hôi, công sức và cả sự hy sinh thầm lặng của những người lính. Dù nơi biên cương xa xôi hay giữa biển khơi đầy sóng gió, các anh vẫn ngày đêm vững vàng tay súng, chắc lòng tin, bảo vệ từng tấc đất, vùng trời, vùng biển thiêng liêng của Tổ quốc.\n\nNhân dịp kỷ niệm Ngày thành lập Quân đội nhân dân Việt Nam 22/12, tập thể lớp 11B8 xin gửi lời tri ân sâu sắc và lời chúc tốt đẹp nhất tới các thế hệ cán bộ, chiến sĩ. Chúng em xin hứa sẽ không ngừng học tập, rèn luyện đạo đức, nuôi dưỡng lòng yêu nước và tinh thần trách nhiệm, góp phần xây dựng quê hương, đất nước ngày càng giàu đẹp. “Màu áo xanh – Niềm tin của nhân dân.Nơi đầu sóng – Vững vàng giữ bình yên Tổ quốc!”", link: "https://drive.google.com/file/d/15Mctpa4S7hHW_6E_XnaAUd3FHAb5BWKL/view" },
  "11B9": { text: "TRÁI TIM MÀU XANH CỦA NGÀY 22/12\n\nTháng Mười Hai lại về, mang theo những cơn gió heo may se lạnh của những ngày cuối năm và cả sắc nắng vàng hanh hao trải dài trên khắp nẻo đường đất nước. Trong dòng chảy hối hả của thời gian, có một ngày mà mỗi khi nhắc tới, lòng người Việt Nam lại trào dâng niềm xúc động, tự hào và biết ơn sâu sắc – ngày 22 tháng 12, Ngày thành lập Quân đội Nhân dân Việt Nam. Nếu phải chọn một biểu tượng để gói trọn vẻ đẹp của ngày lễ thiêng liêng ấy, đó chắc chắn là hình ảnh \"Trái tim màu xanh\" – trái tim của những người lính Bộ đội Cụ Hồ.\n\nMàu xanh ấy trước hết là màu xanh của bộ quân phục đã đi vào ký ức của bao thế hệ. Từ những ngày đầu thành lập Đội Việt Nam Tuyên truyền Giải phóng quân tại khu rừng Trần Hưng Đạo năm 1944 với 34 chiến sĩ cùng vũ khí thô sơ, màu xanh áo lính đã trở thành điểm tựa niềm tin cho cả dân tộc. Trải qua hai cuộc kháng chiến trường kỳ chống thực dân Pháp và đế quốc Mỹ, màu xanh ấy hòa lẫn với màu xanh của núi rừng Trường Sơn, của đồng bằng sông Cửu Long, nhuộm thắm mồ hôi, nước mắt và cả máu đào của biết bao anh hùng liệt sĩ. Trong khói lửa đạn bom, trái tim người lính đập chung một nhịp với nhịp thở của Tổ quốc, sẵn sàng gác lại tuổi thanh xuân, gác lại tình riêng để \"quyết tử cho Tổ quốc quyết sinh\".\n\nBước ra khỏi chiến tranh, khi đất nước đã sạch bóng quân thù, màu xanh áo lính không hề phai nhạt mà tiếp tục tỏa sáng theo một cách rất riêng giữa thời bình. \"Trái tim màu xanh\" hôm nay là trái tim của những chiến sĩ hải quân ngày đêm bám trụ nơi đầu sóng ngọn gió Trường Sa, Hoàng Sa, lấy thân mình làm cột mốc sống khẳng định chủ quyền biển đảo thiêng liêng. Đó là trái tim của những người lính biên phòng lặng lẽ tuần tra nơi biên cương heo hút, sương giá phủ đầy vai áo, vừa giữ vững từng tấc đất biên thùy, vừa làm thầy giáo mang con chữ đến với trẻ em vùng cao, làm người thầy thuốc chăm lo sức khỏe cho đồng bào dân tộc.\n\nVà có lẽ, chưa bao giờ người dân cảm nhận rõ hơi ấm từ \"trái tim màu xanh\" bằng những lúc thiên tai, dịch bệnh ập đến. Mỗi khi bão lũ tràn qua miền Trung ruột thịt, sạt lở đất vùi lấp bản làng miền núi phía Bắc, hay những ngày cả nước gồng mình chống đại dịch, ở đâu khó khăn nhất, hiểm nguy nhất, ở đó có màu xanh áo lính. Các anh không quản ngại hiểm nguy, lao mình vào dòng nước lũ dữ để cứu dân, nhường cơm sẻ áo, dựng lại từng mái nhà cho bà con sau bão. Những bàn tay chai sạn cầm súng nay lại dịu dàng bế từng em nhỏ, cõng từng cụ già vượt qua vùng nguy hiểm. Giữa gian nan, màu xanh ấy hiện lên như một điểm tựa bình yên, làm ấm lòng biết bao phận người.\n\nMàu xanh của người lính không chỉ là màu của quân phục, mà còn là màu xanh của sự sống, của hy vọng và hòa bình. Trái tim người lính mang sắc xanh của sự thủy chung son sắt với Đảng, với Nhân dân; mang sự bao dung, nhân hậu và ý chí kiên cường không bao giờ khuất phục trước khó khăn. Đằng sau vẻ ngoài rắn rỏi, kỷ luật thép trên thao trường là một tâm hồn giàu tình cảm, luôn hướng về gia đình, quê hương và đồng bào bằng tất cả sự chân thành.\n\nKỷ niệm ngày 22/12 không chỉ là dịp để chúng ta ôn lại những trang sử vàng chói lọi của quân đội ta, mà còn là khoảng lặng để mỗi người tự soi chiếu lại mình. Là thế hệ trẻ được sinh ra và lớn lên trong hòa bình, được cắp sách đến trường dưới bầu trời tự do, chúng em hiểu rằng sự bình yên hôm nay không tự nhiên mà có. Đó là thành quả được đánh đổi bằng sự hy sinh thầm lặng của bao thế hệ cha anh đi trước và cả những cống hiến không ngừng nghỉ của các chú bộ đội hôm nay. \"Trái tim màu xanh\" của ngày 22/12 sẽ mãi là ngọn lửa thắp sáng niềm tin và lòng yêu nước trong mỗi người dân Việt Nam. Xin gửi lời tri ân sâu sắc nhất tới những người chiến sĩ Quân đội Nhân dân Việt Nam – những người đang ngày đêm canh giữ bình yên cho Tổ quốc, để mùa xuân mãi nở hoa trên dải đất hình chữ S thân yêu.", link: "https://drive.google.com/file/d/1SvDa703OfO9egttLhM0O44spDwqrXQvZ/view" },
  "12B1": { text: "BÀI THUYẾT TRÌNH Ý TƯỞNG TÁC PHẨM\n\nNGƯỜI LÍNH VIỆT NAM – TỪ KHÓI LỬA CHIẾN TRANH ĐẾN BẦU TRỜI HÒA BÌNH\n\n1. Tên ý tưởng\n\n“Người lính Việt Nam – Từ khói lửa chiến tranh đến bầu trời hòa bình”.\n\n2. Ý tưởng sáng tạo\n\nTác phẩm được xây dựng với hình ảnh trung tâm là hai người lính, đại diện cho hai thời kỳ lịch sử của dân tộc Việt Nam: thời chiến và thời bình.\n\nBức tranh được chia thành hai mảng nội dung có sự đối lập về màu sắc và hình ảnh nhưng cùng hướng đến một chủ đề chung là tình yêu quê hương, đất nước và hình tượng cao đẹp của người lính Việt Nam.\n\nỞ nửa bên trái là hình ảnh chú bộ đội thời chiến. Phía sau người chiến sĩ là bầu trời đỏ rực, khói lửa chiến tranh, máy bay và chiến trường khốc liệt. Hình ảnh người lính cầm súng thể hiện tinh thần chiến đấu kiên cường, bất khuất, sẵn sàng hy sinh tuổi trẻ và xương máu để bảo vệ độc lập, tự do cho dân tộc.\n\nỞ nửa bên phải là hình ảnh chú bộ đội thời bình trong bộ quân phục chỉnh tề, bên cạnh là chim bồ câu trắng tung cánh giữa bầu trời xanh cùng những sắc màu tươi vui.\n\nĐây là hình ảnh tượng trưng cho cuộc sống hòa bình, hạnh phúc, sự đoàn kết và niềm tin vào tương lai. Người lính thời bình không còn phải đối mặt với bom đạn nhưng vẫn luôn mang trên vai trọng trách bảo vệ Tổ quốc, giữ gìn bình yên cho nhân dân, góp phần xây dựng đất nước ngày càng phát triển.\n\nHai hình ảnh được đặt cạnh nhau nhằm khẳng định rằng: Dù ở bất kỳ thời đại nào, người lính Việt Nam vẫn luôn giữ vững phẩm chất cao đẹp, lòng trung thành, tinh thần trách nhiệm và tình yêu Tổ quốc.\n\n3. Ý nghĩa của tác phẩm Tác phẩm không chỉ khắc họa hình ảnh người lính qua hai thời kỳ mà còn thể hiện sự biết ơn sâu sắc của thế hệ trẻ đối với những người đã hy sinh vì nền độc lập, tự do của dân tộc.\n\nHình ảnh người lính thời chiến nhắc nhở chúng ta nhớ về những năm tháng đấu tranh gian khổ, những hy sinh, mất mát mà các thế hệ cha anh đã trải qua để đất nước có được hòa bình hôm nay.\n\nHình ảnh người lính thời bình thể hiện trách nhiệm cao cả của Quân đội nhân dân Việt Nam trong công cuộc bảo vệ chủ quyền, giữ gìn an ninh, trật tự và cuộc sống bình yên cho nhân dân.\n\nQua đó, tác phẩm muốn gửi gắm thông điệp về sự tiếp nối giữa các thế hệ: Thế hệ cha anh đã chiến đấu để giành độc lập, thế hệ hôm nay có trách nhiệm gìn giữ hòa bình, xây dựng và bảo vệ Tổ quốc.\n\n4. Thông điệp gửi gắm “Không có hòa bình nào tự nhiên mà có. Hòa bình hôm nay được đánh đổi bằng biết bao mồ hôi, xương máu và sự hy sinh của các thế hệ cha anh”.\n\nTác phẩm muốn nhắn gửi đến thế hệ trẻ hãy luôn biết trân trọng giá trị của hòa bình, ghi nhớ công lao của những người đi trước, nuôi dưỡng lòng yêu nước và ý thức trách nhiệm với quê hương, đất nước.\n\nMỗi học sinh cần bắt đầu từ những việc làm thiết thực như chăm chỉ học tập, rèn luyện đạo đức, sống có trách nhiệm, đoàn kết và tích cực tham gia các hoạt động xây dựng quê hương.\n\n5. Chất liệu thực hiện Giấy vẽ khổ A1.\n\nMàu vẽ để thể hiện các mảng màu và hình ảnh.\n\nBút chì dùng để phác thảo hình tượng nhân vật và các chi tiết.\n\nCọ vẽ, bút vẽ và các dụng cụ hỗ trợ hoàn thiện tác phẩm.\n\n6. Danh sách học sinh thực hiện Dương Tuấn Anh.\n\nNguyễn Mai Thảo.\n\nCao Thị Thảo Nguyên.\n\nNguyễn Văn Thanh.\n\nGiáo viên chủ nhiệm: Cô Trần Thị Duyên.\n\n7. Lời kết\n\nThông qua tác phẩm, chúng em muốn bày tỏ lòng biết ơn và sự kính trọng đối với các thế hệ cha anh đã chiến đấu, hy sinh vì độc lập, tự do của Tổ quốc; đồng thời thể hiện niềm tự hào về hình ảnh người chiến sĩ Quân đội nhân dân Việt Nam trong thời bình.\n\nChúng em hiểu rằng mình được sinh ra và lớn lên trong hòa bình là một niềm hạnh phúc lớn lao. Vì vậy, thế hệ trẻ cần biết trân trọng quá khứ, sống có lý tưởng, có ước mơ và không ngừng nỗ lực học tập, rèn luyện để góp phần xây dựng đất nước Việt Nam ngày càng giàu đẹp, văn minh.\n\nMột nửa là ký ức về những năm tháng hào hùng, một nửa là khát vọng về tương lai tươi sáng. Nhưng cả hai đều chung một trái tim – trái tim của người lính Việt Nam, luôn dành trọn tình yêu cho Tổ quốc.\n\nChúng em xin trân trọng cảm ơn!", link: "https://drive.google.com/file/d/1yHj5zTEzwl2Go-KjUzr3plAp67kGt5XC/view" },
  "12B2": { text: "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1 LIÊN CHI ĐOÀN TRUNG TÂM GIÁO DỤC VÀ ĐÀO TẠO VĂN HOÁ\n\nBẢN THUYẾT MINH TÁC PHẨM TRANH VẼ\n\nCHỦ ĐỀ: “TRÁI TIM MÀU XANH” Chào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam\n\n(22/12/1944 – 22/12/2026)\n\n1. THÔNG TIN CHUNG\n\n• Tên tác phẩm: Ánh xanh truyền lửa, vững bước tương lai\n\n• Chủ đề: Trái tim màu xanh – Tri ân Người thầy mặc áo lính\n\n• Giáo viên chủ nhiệm: Phạm Thị Thu Trang\n\n• Chất liệu: Màu sáp, chì màu và bút màu trên giấy vẽ chuyên dụng (Khổ A1)\n\n• Danh sách học sinh thực hiện: Sằm Công Vinh, Đàm Quang Vũ, Hoàng Việt Hoàn\n\n2. Ý TƯỞNG SÁNG TÁC\n\nTác phẩm bắt nguồn từ lòng biết ơn sâu sắc và niềm tự hào của học sinh Lớp 12B2 dành cho những người thầy giáo mang quân hàm xanh đang giảng dạy tại Trường Cao đẳng nghề số 1. Ý tưởng cốt lõi của bức tranh là khắc họa khoảnh khắc ấm áp, gần gũi giữa người thầy quân nhân và học trò ngay dưới mái trường nghề, được bao bọc bởi biểu tượng “Trái tim màu xanh” rạng rỡ. Sự hòa quyện giữa hình ảnh người thầy tận tụy truyền lửa, nụ cười hồn nhiên của tuổi học trò cùng lá cờ Tổ quốc, đàn chim bồ câu trắng và những đóa sen hồng tạo nên một tổng thể hài hòa, giàu cảm xúc, tôn vinh tình thầy trò gắn bó và truyền thống vẻ vang 82 năm của Quân đội nhân dân Việt Nam.\n\n3. Ý NGHĨA VÀ NỘI DUNG TÁC PHẨM\n\n• Hình ảnh trung tâm (Trái tim màu xanh): Khung trái tim xanh tươi ôm trọn hình ảnh thầy và trò – biểu trưng cho tình yêu thương, sự gắn kết bền chặt giữa thế hệ đi trước và thế hệ trẻ, đồng thời thể hiện lòng tri ân sâu sắc hướng về màu xanh áo lính “Bộ đội Cụ Hồ”.\n\n• Hình tượng Người thầy mặc áo lính: Thầy giáo trong bộ quân phục xanh trang nghiêm với gương mặt hiền hậu, ánh mắt ấm áp, nắm chặt tay học sinh. Cái bắt tay thân tình ấy thể hiện sự dìu dắt tận tâm, truyền ngọn lửa tri thức, kỷ luật quân đội và lý tưởng sống cao đẹp cho học trò vững bước vào đời.\n\n• Hình ảnh học sinh Lớp 12B2: Hai bạn học sinh trong bộ đồng phục xanh của nhà trường với nụ cười rạng rỡ, trên tay nâng niu cuốn sổ mang biểu tượng trái tim và bó hoa tươi thắm gửi tặng thầy, thể hiện lòng kính trọng, biết ơn và tinh thần sẵn sàng tiếp nối truyền thống cha anh.\n\n• Cảnh sắc và biểu tượng xung quanh: Lá cờ đỏ sao vàng tung bay kiêu hãnh gợi nhắc mốc son lịch sử 82 năm anh hùng của Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026); đàn chim bồ câu trắng, ánh mặt trời tỏa nắng và những đóa sen thanh khiết biểu trưng cho nền hòa bình ấm no và tương lai tươi sáng của đất nước.\n\n4. THÔNG ĐIỆP GỬI GẮM\n\n“Ánh xanh áo lính thắp sáng ngọn lửa tri thức và niềm tin. Tập thể Lớp 12B2 xin gửi trọn lòng tri ân tới những người thầy quân nhân, nguyện ra sức rèn đức, luyện tài, tiếp bước truyền thống vẻ vang của Quân đội nhân dân Việt Nam!”\n\nTập thể học sinh Lớp 12B2 xin trân trọng cảm ơn!", link: "https://drive.google.com/file/d/11pCbwvVcONrU7IMqWN_IbKsQpsnZviiv/view" },
  "12B3": { text: "BẢN THUYẾT MINH TÁC PHẨM DỰ THI VỮNG BƯỚC DƯỚI LÁ CỜ QUÂN ĐỘI NHÂN DÂN VIỆT NAM\n\nĐơn vị thực hiện: Chi đoàn lớp 12B3\n\n1. Tên tác phẩm Vững bước dưới lá cờ Quân đội nhân dân Việt Nam.\n\n2. Chủ đề\n\nChào mừng kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026), ca ngợi truyền thống vẻ vang, phẩm chất cao đẹp của Bộ đội Cụ Hồ; thể hiện lòng biết ơn, niềm tự hào và trách nhiệm của thế hệ trẻ đối với sự nghiệp xây dựng và bảo vệ Tổ quốc.\n\n3. Ý tưởng sáng tạo\n\nLấy hình ảnh người chiến sĩ Quân đội nhân dân Việt Nam làm trung tâm, tác phẩm được xây dựng với bố cục nổi bật, màu sắc tươi sáng, khỏe khoắn và giàu tính biểu tượng. Hình ảnh người chiến sĩ trong bộ quân phục xanh, chiếc mũ cối mang ngôi sao vàng và tư thế hiên ngang hướng về phía trước tượng trưng cho bản lĩnh, ý chí kiên cường, tinh thần sẵn sàng chiến đấu, hy sinh vì độc lập, tự do của Tổ quốc. Phía sau người chiến sĩ là lá cờ đỏ sao vàng tung bay rực rỡ, biểu tượng thiêng liêng của Tổ quốc và niềm tin son sắt vào Đảng, vào con đường cách mạng mà dân tộc đã lựa chọn. Hình ảnh những người lính đang hành quân trên nền núi non hùng vĩ thể hiện tinh thần đoàn kết, ý chí vượt qua mọi khó khăn, gian khổ, tiếp nối truyền thống anh hùng của các thế hệ cha anh. Những bông hoa hướng dương ở phía dưới tác phẩm mang ý nghĩa tượng trưng cho niềm tin, khát vọng, lý tưởng sống đẹp và tương lai tươi sáng của thế hệ trẻ. Dòng chữ kỷ niệm 22/12/2026 được đặt ở vị trí nổi bật, kết hợp với khẩu hiệu: “Vinh quang người chiến sĩ Quân đội nhân dân Việt Nam!”, tạo điểm nhấn và khẳng định tình cảm trân trọng, tự hào đối với những người đang ngày đêm bảo vệ bình yên cho Tổ quốc.\n\n4. Ý nghĩa và thông điệp của tác phẩm Tác phẩm không chỉ là một sản phẩm mỹ thuật chào mừng ngày truyền thống của Quân đội nhân dân Việt Nam mà còn là lời tri ân sâu sắc của thế hệ học sinh hôm nay đối với những hy sinh, cống hiến to lớn của các thế hệ cán bộ, chiến sĩ trong sự nghiệp đấu tranh giải phóng dân tộc, xây dựng và bảo vệ đất nước. Qua hình ảnh người chiến sĩ hiên ngang, tác phẩm muốn nhắc nhở mỗi học sinh về giá trị của hòa bình, độc lập, tự do; từ đó biết trân trọng lịch sử, tự hào về truyền thống dân tộc và ý thức rõ hơn trách nhiệm của bản thân.\n\nĐặc biệt, đối với học sinh đang học tập trong môi trường giáo dục nghề nghiệp mang đậm truyền thống quân đội, lòng yêu nước không chỉ được thể hiện qua lời nói mà cần được cụ thể hóa bằng những hành động thiết thực: học tập nghiêm túc, rèn luyện kỷ luật, sống có trách nhiệm, đoàn kết, chủ động vượt khó và không ngừng hoàn thiện bản thân. Thông điệp mà Chi đoàn 12B3 muốn gửi gắm: “Tự hào truyền thống – Vững bước tương lai. Thế hệ trẻ hôm nay nguyện tiếp bước cha anh, phát huy phẩm chất Bộ đội Cụ Hồ, sống có lý tưởng, có trách nhiệm, quyết tâm học tập và rèn luyện để góp sức xây dựng và bảo vệ Tổ quốc Việt Nam thân yêu.”\n\n5. Chất liệu và hình thức thể hiện Tác phẩm được thể hiện dưới hình thức tranh minh họa, thiết kế đồ họa với các hình ảnh, biểu tượng mang đậm màu sắc lịch sử và truyền thống quân đội. Màu đỏ, vàng, xanh được sử dụng làm gam màu chủ đạo, tạo sự hài hòa, nổi bật, trang trọng và giàu cảm xúc.\n\n6. Danh sách học sinh thực hiện Chi đoàn lớp 12B3 – Trường Cao đẳng nghề số\n\n1-BQP.\n\n7. Giáo viên chủ nhiệm và tập thể Chi đoàn 12B3 xin gửi tới các thế hệ cán bộ, chiến sĩ Quân đội nhân dân Việt Nam lời tri ân sâu sắc và những tình cảm tốt đẹp nhất. Kính chúc các đồng chí luôn vững vàng tay súng, hoàn thành xuất sắc mọi nhiệm vụ, xứng đáng với niềm tin yêu của Đảng, Nhà nước và Nhân dân.\n\nTỰ HÀO NGƯỜI LÍNH CỤ HỒ – TỰ HÀO QUÂN ĐỘI NHÂN DÂN VIỆT NAM!", link: "https://drive.google.com/file/d/1qdWmNYEfUspBkVzcZCaC967EFn9k1TRF/view" },
  "12B4": { text: "TRƯỜNG CAO ĐẲNG NGHỀ SỐ 1 – BỘ QUỐC PHÒNG\n\nTRUNG TÂM GIÁO DỤC VÀ ĐÀO TẠO VĂN HÓA – CHI ĐOÀN LỚP 12B4\n\nBÀI THUYẾT MINH Ý TƯỞNG TÁC PHẨM\n\nNGƯỜI GIEO MẦM XANH\n\n1. Tên tác phẩm và chủ đề “Người gieo mầm xanh” – Tập thể Chi đoàn lớp 12B4 (Ngành Công nghệ ô tô), chủ đề “Trái tim màu xanh” chào mừng kỷ niệm 82 năm ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026).\n\n2. Ý tưởng sáng tạo\n\nTác phẩm được xây dựng như một dòng chảy lịch sử liền mạch, kết nối truyền thống anh hùng 82 năm của “Bộ đội Cụ Hồ” với sự nghiệp trồng người tại Trường Cao đẳng nghề số 1 – Bộ Quốc phòng.\n\nBố cục bức tranh chia làm hai tầng không gian gắn kết hài hòa. Phía trên là cội nguồn truyền thống với đoàn quân chiến sĩ hiên ngang tiến bước dưới lá cờ đỏ sao vàng tung bay, ôm trọn trong biểu tượng trái tim kết từ nhành lá xanh và bánh răng cơ khí – biểu trưng cho tình yêu Tổ quốc hòa quyện cùng tinh thần lao động, sáng tạo.\n\nPhía dưới là khung cảnh gần gũi tại xưởng thực hành Công nghệ ô tô: người thầy giáo quân nhân trong bộ quân phục chỉnh tề, ánh mắt hiền từ, ân cần cầm tay chỉ việc hướng dẫn học sinh thao tác bên khối động cơ. Nối liền hai tầng không gian là dải lụa “Trái tim màu xanh” cùng các khẩu hiệu “Dạy tốt – Học tốt – Rèn luyện nghiêm”, “Vững tay nghề – Kiến tạo tương lai”, tôn vinh bản sắc mái trường áo lính hôm nay.\n\n3. Ý nghĩa của tác phẩm Tác phẩm khẳng định người lính thời bình không chỉ giữ vững tay súng bảo vệ Tổ quốc mà còn giữ vững “tay nghề” kiến thiết đất nước, nhắc nhở thế hệ trẻ khắc ghi công lao của các thế hệ cha anh.\n\nĐồng thời, bức tranh gửi gắm lòng tri ân sâu sắc của học sinh lớp 12B4 tới những “người thầy mặc áo lính” tại Trường Cao đẳng nghề số 1 – những người tận tụy truyền đạt tri thức, tay nghề và rèn giũa cho chúng em tác phong kỷ luật, bản lĩnh và tinh thần phụng sự Tổ quốc.\n\n4. Thông điệp gửi gắm “Dạy tốt – Học tốt – Rèn luyện nghiêm; Vững tay nghề – Kiến tạo tương lai.”\n\nTác phẩm nhắn gửi đến mỗi đoàn viên, học sinh hãy trân trọng giá trị hòa bình và tiếp nối truyền thống 82 năm vẻ vang bằng hành động thiết thực: chăm chỉ học tập, rèn kỷ luật thép, luyện tay nghề vàng để xứng đáng với niềm tin yêu của thầy cô.\n\n5. Chất liệu thực hiện Giấy vẽ chuyên dụng khổ A1 (594 x 841 mm) cùng khung giả gỗ và giá đỡ cao 150 cm.\n\nMàu nước để thể hiện các mảng màu, sắc độ và chiều sâu tác phẩm.\n\nBút chì, cọ vẽ và bút đi nét để phác thảo nhân vật và hoàn thiện chi tiết.\n\n6. Danh sách học sinh thực hiện Nguyễn Minh Trí.\n\nKiều Duy Đạt.\n\nPhạm Quốc Bảo.\n\nNguyễn Nam Tùng.\n\nNguyễn Đình Khánh.\n\nGiáo viên chủ nhiệm: Thầy Nguyễn Văn Sang.\n\n7. Lời kết\n\nThông qua tác phẩm “Người gieo mầm xanh”, tập thể lớp 12B4 xin bày tỏ lòng biết ơn sâu sắc tới các thế hệ Bộ đội Cụ Hồ và những người thầy mặc áo lính đang thầm lặng gieo mầm tri thức dưới mái trường Cao đẳng nghề số 1 – Bộ Quốc phòng.\n\nMột nửa là hào khí 82 năm lịch sử vẻ vang, một nửa là khát vọng vững tay nghề, kiến tạo tương lai. Nhưng tất cả đều hòa chung một nhịp đập – nhịp đập của “Trái tim màu xanh” luôn dành trọn tình yêu cho Tổ quốc.\n\nTập thể lớp 12B4 xin trân trọng cảm ơn!", link: "https://drive.google.com/file/d/1_pqRZ-XEt8B4YTkkhcve8YDgVEGMBkWt/view" },
  "12B5": { text: "✦ 22 • 12 • 2026 ✦\n\nTRƯỜNG CAO ĐẲNG NGHỀ SỐ 1 – BQP\n\nBẢN THUYẾT MINH TÁC PHẨM\n\nMẢNH GHÉP TỰ HÀO\n\nTri ân người thầy áo lính Kỷ niệm 82 năm Ngày thành lập Quân đội nhân dân Việt Nam (22/12/1944 – 22/12/2026)\n\nVà 37 năm Ngày hội Quốc phòng toàn dân (1989 – 2026)\n\n◆ Nhân dịp kỷ niệm ngày 22/12, chúng em thực hiện bức tranh “Mảnh ghép tự hào – Tri ân người thầy áo lính”. Qua bức tranh, chúng em muốn bày tỏ niềm tự hào về truyền thống Quân đội nhân dân Việt Nam, về mái trường Cao đẳng nghề số 1 – BQP và gửi lời cảm ơn đến những người thầy đã luôn tận tình dạy dỗ chúng em.\n\nĐiểm đặc biệt của bức tranh là hình ảnh xe tăng và lá cờ Tổ quốc được tạo nên từ những mảnh ghép Domino. Xe tăng gồm chín cặp câu hỏi – câu trả lời về Nhà trường, từ ngày truyền thống 03/7/1965, dấu mốc 61 năm xây dựng và phát triển, Ban Giám hiệu, các cơ sở đào tạo đến ý thức kỷ luật và trách nhiệm của học sinh. Những mảnh ghép trên lá cờ giúp chúng em hiểu thêm về truyền thống quân đội và ý nghĩa ngày 22/12. Chúng em chọn cách thể hiện này để mỗi mảnh ghép vừa làm đẹp cho bức tranh, vừa mang đến một kiến thức bổ ích.\n\nHình ảnh mà chúng em muốn dành nhiều tình cảm nhất là người thầy áo lính, được vẽ dựa trên hình ảnh thầy Hiệu trưởng, Trung tá Nguyễn Hữu Tiệp. Hình ảnh thầy ân cần trò chuyện cùng học sinh, bên bó hoa hướng dương, gợi cho chúng em nhớ đến sự quan tâm, chỉ bảo của các thầy trong những ngày học tập dưới mái trường quân đội. Các thầy không chỉ dạy chúng em kiến thức mà còn rèn cho chúng em tính kỷ luật, sự tự giác và tinh thần trách nhiệm.\n\nĐể bức tranh thêm sinh động, chúng em kết hợp hình ảnh các chiến sĩ, núi rừng, lũy tre, hoa sen, chim bồ câu và bản đồ Tổ quốc. Những trang sách đặt bên mũ và ba lô của người lính gợi lên hình ảnh người quân nhân làm nhiệm vụ trồng người. Ánh bình minh phía xa cũng là niềm hy vọng của chúng em về một tương lai tươi sáng.\n\nQua tác phẩm này, chúng em xin gửi lời tri ân đến các thế hệ cán bộ, chiến sĩ và các thầy cô giáo của Nhà trường. Chúng em hiểu rằng cách thiết thực nhất để thể hiện lòng biết ơn là cố gắng học tập, rèn luyện mỗi ngày, sống có trách nhiệm và trở thành những người có ích cho gia đình, xã hội.\n\nTIẾP NỐI TRUYỀN THỐNG – VỮNG BƯỚC TƯƠNG LAI", link: "https://drive.google.com/file/d/1-eHBQ1_j1MF3kta248zoMadW-mMaD3Iy/view" },
  "12B6": { text: "BẢN THUYẾT MINH TÁC PHẨM DỰ THI – TRIỂN LÃM CHÀO MỪNG NGÀY 22/12\n\nViết tiếp màu xanh hòa bình\n\nĐơn vị thực hiện: Lớp 12B6 – Trường Cao đẳng Nghề số 1 Tác phẩm: Viết tiếp màu xanh hòa bình – Tri ân người lính, lan tỏa yêu thương\n\nTên tác phẩm Viết tiếp màu xanh hòa bình\n\nChủ đề Tri ân người lính – Lan tỏa yêu thương; Tiếp nối truyền thống Bộ đội Cụ Hồ và khát vọng rèn luyện của học sinh Trường Cao đẳng Nghề số 1\n\nChất liệu Tranh vẽ tay bằng màu nước kết hợp bút nét trên giấy vẽ mỹ thuật khổ A1\n\nGiáo viên chủ nhiệm Nguyễn Thị Phương Thảo\n\n1. Ý tưởng sáng tác Tác phẩm “Viết tiếp màu xanh hòa bình” lấy hình tượng trung tâm là trái tim lớn mang sắc xanh thanh bình, tượng trưng cho nhiệt huyết tuổi trẻ và lòng biết ơn hướng về người chiến sĩ Quân đội nhân dân Việt Nam. Bên trong trái tim hiện lên hình ảnh các chiến sĩ thời kháng chiến với gam màu trầm hào hùng, người lính trẻ mũ cối xanh kiên định dưới lá cờ đỏ sao vàng, cùng người chiến sĩ thời đại mới vững vàng bảo vệ bầu trời Tổ quốc bên cánh chim bồ câu trắng hòa bình.\n\nPhía dưới là nhịp cầu nối truyền thống và hiện tại: góc trái khắc họa nghĩa tình quân – dân gắn bó trên dải lụa “Tri ân người lính – Lan tỏa yêu thương”; bên phải là mái trường Trường Cao đẳng Nghề số 1 với cô giáo quân đội tận tâm dìu dắt học sinh áo xanh bên trang sách “Vững tay nghề – Kiến tạo tương lai” cùng những đóa sen hồng thanh cao. Sự tiếp nối giữa hình ảnh các anh hùng liệt sĩ năm xưa cầm súng và thế hệ trẻ hôm nay bình yên cầm bút chính là mạch nguồn cảm xúc chủ đạo của bức tranh.\n\nTrang 2 / 2 Bản thuyết minh tác phẩm dự thi – Lớp 12B6\n\n2. Ý nghĩa và thông điệp Tri ân các anh hùng liệt sĩ và thế hệ người lính: Tôn vinh sự hy sinh cao cả của những người đã cầm súng để thế hệ trẻ ngày nay được cầm bút, đã nằm xuống cho chúng ta được đứng thẳng đầu trong hòa bình, độc lập.\n\nLan tỏa tình quân – dân bền chặt: Thể hiện tinh thần nhân ái, trách nhiệm và sự gắn bó máu thịt giữa quân đội với nhà trường, nhân dân.\n\nKhơi dậy khát vọng rèn nghề: Gửi gắm quyết tâm của học sinh lớp 12B6 biến lòng biết ơn thành động lực học tập, vững tay nghề để kiến tạo tương lai.\n\nThông điệp cốt lõi “Tri ân người lính – Lan tỏa yêu thương; thế hệ trẻ lớp 12B6 – Trường Cao đẳng Nghề số 1 nguyện sống xứng đáng với sự hy sinh của cha anh, rèn đức, luyện tài, vững tay nghề để viết tiếp màu xanh hòa bình.”\n\n3. Danh sách học sinh thực hiện STT Họ và tên học sinh Nguyễn Thu Hương Phùng Thị Thu Hiền Trương Bảo Nhi Dương Thị Lan Anh Nông Khánh Ly Đặng Thị Vân Anh Đào Thị Vương Trần Thúy Quỳnh Phạm Hồng Anh", link: "https://drive.google.com/file/d/1NDAueWZEurJ3ybDrDwbLfqhCtBzwQbGp/view" }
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
      saveJudgesList: saveJudgesList,
      adminAddVotes: adminAddVotes,
      adminRemoveDuplicateRows: adminRemoveDuplicateRows,
      adminRotatePin: adminRotatePin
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
    cfgSheet.appendRow(['MAX_VOTES_PER_USER', 5, 'Số tác phẩm tối đa mỗi người được bình chọn']);
    cfgSheet.appendRow(['WEIGHT_BGK', 0.7, 'Tỷ trọng điểm Ban Giám Khảo (0.7 = 70%)']);
    cfgSheet.appendRow(['WEIGHT_VOTE', 0.3, 'Tỷ trọng điểm Bình chọn online (0.3 = 30%)']);
    cfgSheet.appendRow(['ADMIN_PIN', 'SET_STRONG_PIN_IN_SHEET', 'Mã PIN Ban Tổ Chức / Tổ Thư Ký']);
    cfgSheet.appendRow(['VOTE_START_AT', '', 'Ngày giờ mở cổng bình chọn (YYYY-MM-DDTHH:mm, giờ VN)']);
    cfgSheet.appendRow(['VOTE_END_AT', '', 'Ngày giờ đóng cổng bình chọn (YYYY-MM-DDTHH:mm, giờ VN)']);
    cfgSheet.appendRow(['RANKING_TOP_N', 5, 'Số lớp hiển thị trên Bảng xếp hạng công khai']);
    cfgSheet.appendRow(['APP_MODE', 'OFFICIAL', 'Chế độ hệ thống (OFFICIAL = Chính thức / TEST = Thử nghiệm)']);
    cfgSheet.appendRow(['MOBILE_ONLY_VOTE', 'TRUE', 'Chỉ cho phép bình chọn trên điện thoại (TRUE/FALSE)']);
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

function normalizeVnPhone_(raw) {
  let s = String(raw || '').trim().replace(/[\s.\-()]+/g, '');
  if (!s || s.indexOf('dev_') === 0) return '';
  if (s.indexOf('+84') === 0) s = '0' + s.slice(3);
  else if (s.indexOf('84') === 0 && s.length === 11) s = '0' + s.slice(2);
  else if (/^[35789]\d{8}$/.test(s)) s = '0' + s;
  if (!/^(03[2-9]|05[25689]|07[06-9]|08[1-9]|09[0-46-9])\d{7}$/.test(s)) return '';
  if (/(\d)\1{5,}/.test(s) || /(012345|123456|234567|345678|456789|987654|876543|765432|654321|543210)/.test(s)) return '';
  return s;
}

function validateVoterName_(raw, lop) {
  const s = String(raw || '').trim().replace(/\s+/g, ' ');
  if (!s || s.length < 4) return '';
  const up = s.toUpperCase();
  if (up === String(lop || '').trim().toUpperCase()) return '';
  if (/^[.\-_!?,0-9\s]+$/.test(s)) return '';
  if (/(.)\1{3,}/i.test(s)) return '';
  const words = s.split(' ').filter(Boolean);
  if (words.length < 2 && s.length < 5) return '';
  return s;
}

function isValidMobileClient_(meta) {
  if (!meta || typeof meta !== 'object') return false;
  const ua = String(meta.ua || '');
  const platform = String(meta.platform || '');
  const touchPoints = Number(meta.touchPoints || 0);
  const hasTouch = Boolean(meta.hasTouch) || touchPoints > 0 || Boolean(meta.coarsePointer);
  const sw = Number(meta.sw || 0);
  const sh = Number(meta.sh || 0);
  const minScreen = (sw > 0 && sh > 0) ? Math.min(sw, sh) : 0;

  if (/^Win/i.test(platform) || /Windows NT/i.test(ua) || /CrOS|X11|Linux x86_64|Linux i686/i.test(platform)) {
    return false;
  }
  if (/MacIntel/i.test(platform) && /iPhone|Android/i.test(ua)) {
    return false;
  }
  const isMobileUa = /Android|webOS|iPhone|iPad|iPod|BlackBerry|IEMobile|Opera Mini|Mobile|Zalo/i.test(ua)
    || (/Macintosh/i.test(ua) && touchPoints > 1)
    || Boolean(meta.uaMobile);
  if (!isMobileUa) return false;
  if (!hasTouch) return false;
  if (minScreen > 1024) return false;
  return true;
}

function verifyAdminPin_(adminPin) {
  const props = PropertiesService.getScriptProperties();
  const lockUntil = Number(props.getProperty('ADMIN_LOCK_UNTIL') || 0);
  const now = Date.now();
  if (lockUntil && now < lockUntil) {
    const mins = Math.ceil((lockUntil - now) / 60000);
    return { ok: false, message: 'Nhập sai mã PIN BTC quá nhiều lần. Vui lòng thử lại sau ' + mins + ' phút!' };
  }
  const cfg = getConfig_();
  const input = String(adminPin || '').trim();
  if (!cfg.adminPin || !input || input !== cfg.adminPin) {
    let fails = Number(props.getProperty('ADMIN_FAIL_COUNT') || 0) + 1;
    if (fails >= 5) {
      props.setProperty('ADMIN_LOCK_UNTIL', String(now + 15 * 60 * 1000));
      props.setProperty('ADMIN_FAIL_COUNT', '0');
      return { ok: false, message: 'Sai mã PIN Ban Tổ Chức 5 lần liên tiếp! Hệ thống quản trị tạm khóa 15 phút.' };
    }
    props.setProperty('ADMIN_FAIL_COUNT', String(fails));
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức (' + fails + '/5).' };
  }
  if (props.getProperty('ADMIN_FAIL_COUNT')) props.deleteProperty('ADMIN_FAIL_COUNT');
  if (props.getProperty('ADMIN_LOCK_UNTIL')) props.deleteProperty('ADMIN_LOCK_UNTIL');
  return null;
}

function ensureInitializedFast_() {
  try {
    const cache = CacheService.getScriptCache();
    if (cache.get('TTMX_INIT_OK') === '1') return;
    ensureInitialized_();
    cache.put('TTMX_INIT_OK', '1', 21600);
  } catch (e) {
    ensureInitialized_();
  }
}

function invalidateConfigCache_() {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove('TTMX_CFG_V1');
    cache.remove('TTMX_PUBLIC_DASH_V1');
  } catch (e) {}
}

function invalidatePublicCache_() {
  try {
    CacheService.getScriptCache().remove('TTMX_PUBLIC_DASH_V1');
  } catch (e) {}
}

function updateArtworkVoteTotalsFast_(ss, cfg, voteCounts) {
  const artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
  const artLastRow = artSheet.getLastRow();
  if (artLastRow < 2) return;
  const n = artLastRow - 1;
  const lops = artSheet.getRange(2, 2, n, 1).getValues();
  const bgkAvgs = artSheet.getRange(2, 10, n, 1).getValues();

  let maxVotes = 0;
  Object.keys(voteCounts).forEach(k => {
    if (voteCounts[k] > maxVotes) maxVotes = voteCounts[k];
  });

  const updates = [];
  for (let i = 0; i < n; i++) {
    const lop = String(lops[i][0] || '').trim().toUpperCase();
    const vCount = voteCounts[lop] || 0;
    const bgkAvg = Number(bgkAvgs[i][0]) || 0;
    const bgkScaled = bgkAvg > 0 ? Math.min(100, (bgkAvg / 90) * 100) : 0;
    const voteScaled = maxVotes > 0 ? (vCount / maxVotes) * 100 : 0;
    const finalScore = Math.round((bgkScaled * cfg.weightBgk + voteScaled * cfg.weightVote) * 100) / 100;
    updates.push([vCount, bgkAvg, finalScore]);
  }

  if (updates.length > 0) {
    artSheet.getRange(2, 9, updates.length, 3).setValues(updates);
  }
  invalidatePublicCache_();
}

function adminRotatePin(currentPin, newPin) {
  ensureInitialized_();
  const err = verifyAdminPin_(currentPin);
  if (err) return err;
  const nextPin = String(newPin || '').trim();
  if (nextPin.length < 8 || nextPin === '686868' || nextPin === '123456') {
    return { ok: false, message: 'Mã PIN mới phải dài tối thiểu 8 ký tự và không dùng mã mặc định dễ đoán!' };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
  const rows = cfgSheet.getDataRange().getValues();
  let updated = false;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === 'ADMIN_PIN') {
      cfgSheet.getRange(i + 1, 2).setNumberFormat('@').setValue(nextPin);
      updated = true;
      break;
    }
  }
  if (!updated) {
    cfgSheet.appendRow(['ADMIN_PIN', nextPin, 'Mã PIN Ban Tổ Chức']);
    cfgSheet.getRange(cfgSheet.getLastRow(), 2).setNumberFormat('@');
  }
  invalidateConfigCache_();
  return { ok: true, message: 'Đã đổi mã PIN Ban Tổ Chức thành công!' };
}

function getConfig_() {
  const cache = CacheService.getScriptCache();
  let cfg = null;
  try {
    const cachedStr = cache.get('TTMX_CFG_V1');
    if (cachedStr) cfg = JSON.parse(cachedStr);
  } catch (e) {}

  if (!cfg) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cfgSheet = ss.getSheetByName(SHEET_NAMES.CONFIG);
    const values = cfgSheet.getDataRange().getValues();
    cfg = {};
    for (let i = 1; i < values.length; i++) {
      const k = String(values[i][0]).trim();
      const v = values[i][1];
      if (k) cfg[k] = v;
    }
    try {
      cache.put('TTMX_CFG_V1', JSON.stringify(cfg), 60);
    } catch (e) {}
  }

  const result = {
    voteOpen: String(cfg.VOTE_OPEN).toUpperCase() !== 'FALSE',
    showLiveVotes: String(cfg.SHOW_LIVE_VOTES).toUpperCase() !== 'FALSE',
    maxVotesPerUser: Number(cfg.MAX_VOTES_PER_USER) || 5,
    weightBgk: Number(cfg.WEIGHT_BGK) || 0.7,
    weightVote: Number(cfg.WEIGHT_VOTE) || 0.3,
    adminPin: String(cfg.ADMIN_PIN || '').trim(),
    voteStartAt: formatDateTimeLocal_(cfg.VOTE_START_AT),
    voteEndAt: formatDateTimeLocal_(cfg.VOTE_END_AT),
    rankingTopN: Math.min(35, Math.max(1, Math.round(Number(cfg.RANKING_TOP_N) || 5))),
    appMode: String(cfg.APP_MODE || 'OFFICIAL').trim().toUpperCase() === 'TEST' ? 'TEST' : 'OFFICIAL',
    requireUniquePhone: String(cfg.REQUIRE_UNIQUE_PHONE).toUpperCase() !== 'FALSE',
    mobileOnlyVote: String(cfg.MOBILE_ONLY_VOTE).toUpperCase() !== 'FALSE'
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
  ensureInitializedFast_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const cfg = getConfig_();
  const cache = CacheService.getScriptCache();

  let baseData = null;
  try {
    const cachedDash = cache.get('TTMX_PUBLIC_DASH_V1');
    if (cachedDash) baseData = JSON.parse(cachedDash);
  } catch (e) {}

  if (!baseData) {
    const artRows = ss.getSheetByName(SHEET_NAMES.ARTWORKS).getDataRange().getValues();
    const artworksRaw = [];
    for (let i = 1; i < artRows.length; i++) {
      const r = artRows[i];
      if (!r[1]) continue;
      artworksRaw.push({
        stt: Number(r[0]),
        lop: String(r[1]).trim(),
        khoi: String(r[2]).trim(),
        hinhthuc: String(r[3]).trim(),
        tentacpham: String(r[4] || '').trim(),
        tomtat: String(r[5] || '').trim(),
        linkAnh: normalizeDriveImageUrl_(String(r[6] || '').trim()),
        linkThuyetMinh: String(r[7] || '').trim(),
        votesRaw: Number(r[8]) || 0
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
    baseData = { artworksRaw: artworksRaw, judges: judges };
    try {
      const serialized = JSON.stringify(baseData);
      if (serialized.length < 95000) {
        cache.put('TTMX_PUBLIC_DASH_V1', serialized, 30);
      }
    } catch (e) {}
  }

  const artworks = baseData.artworksRaw.map(a => ({
    stt: a.stt,
    lop: a.lop,
    khoi: a.khoi,
    hinhthuc: a.hinhthuc,
    tentacpham: a.tentacpham,
    tomtat: a.tomtat,
    linkAnh: a.linkAnh,
    linkThuyetMinh: a.linkThuyetMinh,
    votes: cfg.showLiveVotes ? a.votesRaw : null
  }));

  // Đồng bộ các tác phẩm thiết bị này đã bình chọn từ Sheet Binh_Chon (chỉ đọc cột B..F)
  const myVotedClasses = [];
  const cleanToken = String(deviceToken || '').trim();
  if (cleanToken) {
    const voteSheet = ss.getSheetByName(SHEET_NAMES.VOTES);
    const lastVoteRow = voteSheet.getLastRow();
    if (lastVoteRow >= 2) {
      const voteCols = voteSheet.getRange(2, 2, lastVoteRow - 1, 5).getValues();
      for (let i = 0; i < voteCols.length; i++) {
        if (String(voteCols[i][4] || '').trim() === cleanToken) {
          const vLop = String(voteCols[i][0] || '').trim().toUpperCase();
          if (vLop && myVotedClasses.indexOf(vLop) === -1) {
            myVotedClasses.push(vLop);
          }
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
      appMode: cfg.appMode,
      requireUniquePhone: cfg.requireUniquePhone,
      mobileOnlyVote: cfg.mobileOnlyVote,
      weightBgk: cfg.weightBgk,
      weightVote: cfg.weightVote
    },
    artworks: artworks,
    judges: baseData.judges,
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
    ensureInitializedFast_();
    const cfg = getConfig_();
    if (!cfg.effectiveVoteOpen) {
      return { ok: false, message: cfg.voteStatusMessage || 'Cổng bình chọn hiện đang đóng.' };
    }

    const lop = String(payload.lop || '').trim().toUpperCase();
    const vaiTro = String(payload.vaiTro || 'Khách / Học sinh').trim();
    const rawHoTen = String(payload.hoTen || '').trim();
    const donViSdt = String(payload.donViSdt || '').trim();
    const cleanPhone = normalizeVnPhone_(donViSdt);
    const deviceToken = String(payload.deviceToken || '').trim();
    const fpHash = String(payload.fpHash || '').trim().slice(0, 32);
    const dwellMs = payload.dwellMs !== undefined ? Number(payload.dwellMs) : null;

    if (!lop || !deviceToken) {
      return { ok: false, message: 'Không xác định được mã thiết bị điện thoại. Vui lòng bật Cookie/Bộ nhớ trình duyệt.' };
    }
    if (!/^dev_[0-9a-z]{10,28}$/i.test(deviceToken)) {
      return { ok: false, message: 'Mã thiết bị không hợp lệ. Vui lòng tải lại trang chính thức để bình chọn!' };
    }

    const maxVotes = Math.min(35, Math.max(1, Math.round(Number(cfg.maxVotesPerUser) || 5)));
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const voteSheet = ss.getSheetByName(SHEET_NAMES.VOTES);
    const lastVoteRow = voteSheet.getLastRow();
    const voteRows = lastVoteRow >= 2 ? voteSheet.getRange(2, 1, lastVoteRow - 1, 8).getValues() : [];
    const nowMs = Date.now();
    const window20mMs = 20 * 60 * 1000;

    let votedClassesByToken = [];
    let votedClassesByPhone = [];
    let matchedRowIdx = -1;
    let phoneAlreadyVotedLop = false;
    let totalLopVotes = 0;
    let fpSameLop20m = 0;
    let fpTotal20m = 0;
    const voteCounts = {};

    for (let i = 0; i < voteRows.length; i++) {
      const rLop = String(voteRows[i][1] || '').trim().toUpperCase();
      if (rLop) voteCounts[rLop] = (voteCounts[rLop] || 0) + 1;
      if (rLop === lop) totalLopVotes++;

      const rToken = String(voteRows[i][5] || '').trim();
      if (rToken === deviceToken) {
        if (votedClassesByToken.indexOf(rLop) === -1) {
          votedClassesByToken.push(rLop);
        }
        if (rLop === lop) {
          matchedRowIdx = i + 2; // 1-based sheet row (row 2 = index 0)
        }
      }

      if (cleanPhone) {
        const rPhone = normalizeVnPhone_(voteRows[i][4]);
        if (rPhone && rPhone === cleanPhone) {
          if (votedClassesByPhone.indexOf(rLop) === -1) {
            votedClassesByPhone.push(rLop);
          }
          if (rLop === lop) {
            phoneAlreadyVotedLop = true;
          }
        }
      }

      if (fpHash && rToken !== deviceToken) {
        const rFp = String(voteRows[i][7] || '').trim();
        if (rFp && rFp === fpHash) {
          const rTime = voteRows[i][0] instanceof Date ? voteRows[i][0].getTime() : 0;
          if (rTime && (nowMs - rTime) <= window20mMs) {
            fpTotal20m++;
            if (rLop === lop) fpSameLop20m++;
          }
        }
      }
    }

    // Ấn lần 2 trên chính thiết bị đã vote: Bỏ bình chọn
    if (matchedRowIdx > 0) {
      voteSheet.deleteRow(matchedRowIdx);
      voteCounts[lop] = Math.max(0, (voteCounts[lop] || 1) - 1);
      updateArtworkVoteTotalsFast_(ss, cfg, voteCounts);
      const remaining = votedClassesByToken.filter(c => c !== lop);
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

    if (cfg.mobileOnlyVote && !isValidMobileClient_(payload.clientMeta)) {
      return {
        ok: false,
        message: 'Hệ thống chỉ cho phép bình chọn trên điện thoại (Mobile). Vui lòng dùng điện thoại quét mã QR để bình chọn!'
      };
    }

    if (dwellMs !== null && !isNaN(dwellMs) && dwellMs < 2500) {
      return {
        ok: false,
        message: 'Thao tác quá nhanh! Vui lòng xem kỹ tác phẩm và thuyết minh trước khi bấm bình chọn.'
      };
    }

    let validName = rawHoTen;
    if (cfg.requireUniquePhone) {
      if (!cleanPhone) {
        return {
          ok: false,
          message: 'Vui lòng nhập đúng SĐT di động Việt Nam 10 số hợp lệ (VD: 0987654321)!'
        };
      }
      validName = validateVoterName_(rawHoTen, lop);
      if (!validName) {
        return {
          ok: false,
          message: 'Vui lòng nhập đầy đủ Họ và tên thật (ít nhất 2 từ, không điền tên lớp hoặc ký tự rác)!'
        };
      }
      if (phoneAlreadyVotedLop) {
        return {
          ok: false,
          message: 'Số điện thoại ' + cleanPhone + ' đã bình chọn cho lớp ' + lop + ' trước đó rồi! Mỗi SĐT chỉ được bình chọn 1 lần cho mỗi tác phẩm.'
        };
      }
    }

    if (fpHash && fpSameLop20m >= 3) {
      return {
        ok: false,
        message: 'Phát hiện thiết bị này mở quá nhiều phiên bình chọn liên tiếp cho lớp ' + lop + ' trong 20 phút. Vui lòng dùng thiết bị cá nhân riêng!'
      };
    }
    if (fpHash && fpTotal20m >= 8) {
      return {
        ok: false,
        message: 'Thiết bị này đã thực hiện quá nhiều phiên bình chọn khác nhau trong 20 phút!'
      };
    }

    const combinedSet = votedClassesByToken.slice();
    if (cfg.requireUniquePhone && cleanPhone) {
      votedClassesByPhone.forEach(c => {
        if (combinedSet.indexOf(c) === -1) combinedSet.push(c);
      });
    }

    // Ấn lần 1: Mỗi SĐT / điện thoại tối đa N (mặc định 5) phiếu cho N tác phẩm
    if (combinedSet.length >= maxVotes) {
      return {
        ok: false,
        message: (cfg.requireUniquePhone && cleanPhone
          ? ('SĐT ' + cleanPhone + ' hoặc thiết bị này đã dùng hết ')
          : 'Mỗi điện thoại chỉ được bình chọn tối đa ') +
          maxVotes + ' phiếu cho ' + maxVotes + ' tác phẩm (' + combinedSet.join(', ') + ').'
      };
    }

    const storedContact = (cfg.requireUniquePhone && cleanPhone) ? ("'" + cleanPhone) : (donViSdt || deviceToken);
    voteSheet.getRange(lastVoteRow + 1, 1, 1, 8).setValues([[
      new Date(),
      lop,
      vaiTro,
      validName || 'Bình chọn trực tiếp',
      storedContact,
      deviceToken,
      String(payload.ghiChu || '').trim(),
      fpHash
    ]]);

    voteCounts[lop] = (voteCounts[lop] || 0) + 1;
    updateArtworkVoteTotalsFast_(ss, cfg, voteCounts);
    const updatedTokenList = votedClassesByToken.concat([lop]);
    const updatedTotalUsed = combinedSet.concat([lop]);

    return {
      ok: true,
      action: 'added',
      lop: lop,
      message: 'Đã bình chọn cho tác phẩm lớp ' + lop + ' (' + updatedTotalUsed.length + '/' + maxVotes + ' phiếu)!',
      usedVotes: updatedTotalUsed.length,
      maxVotes: maxVotes,
      votedClasses: updatedTokenList,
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
  const props = PropertiesService.getScriptProperties();
  const lockUntil = Number(props.getProperty('JUDGE_LOCK_UNTIL') || 0);
  const now = Date.now();
  if (lockUntil && now < lockUntil) {
    const mins = Math.ceil((lockUntil - now) / 60000);
    return { ok: false, message: 'Nhập sai mã PIN giám khảo quá nhiều lần. Thử lại sau ' + mins + ' phút!' };
  }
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
    let fails = Number(props.getProperty('JUDGE_FAIL_COUNT') || 0) + 1;
    if (fails >= 8) {
      props.setProperty('JUDGE_LOCK_UNTIL', String(now + 10 * 60 * 1000));
      props.setProperty('JUDGE_FAIL_COUNT', '0');
      return { ok: false, message: 'Sai PIN giám khảo 8 lần liên tiếp! Tạm khóa 10 phút.' };
    }
    props.setProperty('JUDGE_FAIL_COUNT', String(fails));
    return { ok: false, message: 'Sai mã PIN giám khảo. Vui lòng kiểm tra lại với Tổ Thư ký.' };
  }
  if (props.getProperty('JUDGE_FAIL_COUNT')) props.deleteProperty('JUDGE_FAIL_COUNT');
  if (props.getProperty('JUDGE_LOCK_UNTIL')) props.deleteProperty('JUDGE_LOCK_UNTIL');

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
    const tc5 = 0; // Đã bỏ tiêu chí Tính tập thể & Tiến độ (chấm trên 4 tiêu chí / 90đ)
    const tong = tc1 + tc2 + tc3 + tc4;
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
      message: 'Đã lưu điểm lớp ' + lop + ' (' + tong + '/90 điểm).',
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
    const bgkScaled = bgkAvg > 0 ? Math.min(100, (bgkAvg / 90) * 100) : 0;
    const voteScaled = maxVotes > 0 ? (vCount / maxVotes) * 100 : 0;
    const finalScore = Math.round((bgkScaled * cfg.weightBgk + voteScaled * cfg.weightVote) * 100) / 100;
    updates.push([vCount, bgkAvg, finalScore]);
  }

  if (updates.length > 0) {
    artSheet.getRange(2, 9, updates.length, 3).setValues(updates);
  }
  invalidatePublicCache_();
}

/**
 * Lấy bảng tổng hợp kết quả đầy đủ (Yêu cầu PIN BTC / Thư ký)
 */
function getAdminSummary(adminPin) {
  ensureInitialized_();
  const pinErr = verifyAdminPin_(adminPin);
  if (pinErr) return pinErr;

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
  const pinErr = verifyAdminPin_(adminPin);
  if (pinErr) return pinErr;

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
  invalidatePublicCache_();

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
  const pinErr = verifyAdminPin_(adminPin);
  if (pinErr) return pinErr;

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
      invalidatePublicCache_();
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
  const pinErr = verifyAdminPin_(adminPin);
  if (pinErr) return pinErr;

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
      invalidatePublicCache_();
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
  const pinErr = verifyAdminPin_(adminPin);
  if (pinErr) return pinErr;

  const maxVotes = Math.min(35, Math.max(1, Math.round(Number(settings.maxVotesPerUser) || 5)));
  const rankingTopN = Math.min(35, Math.max(1, Math.round(Number(settings.rankingTopN) || 5)));
  const appMode = String(settings.appMode || cfg.appMode || 'OFFICIAL').trim().toUpperCase() === 'TEST' ? 'TEST' : 'OFFICIAL';
  const voteOpenStr = settings.voteOpen === false || String(settings.voteOpen).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE';
  const showLiveStr = settings.showLiveVotes === false || String(settings.showLiveVotes).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE';
  const reqPhoneStr = settings.requireUniquePhone === false || String(settings.requireUniquePhone).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE';
  const mobileOnlyStr = settings.mobileOnlyVote === false || String(settings.mobileOnlyVote).toUpperCase() === 'FALSE' ? 'FALSE' : 'TRUE';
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
    APP_MODE: appMode,
    VOTE_OPEN: voteOpenStr,
    SHOW_LIVE_VOTES: showLiveStr,
    REQUIRE_UNIQUE_PHONE: reqPhoneStr,
    MOBILE_ONLY_VOTE: mobileOnlyStr,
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

  invalidateConfigCache_();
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
      appMode: newCfg.appMode,
      requireUniquePhone: newCfg.requireUniquePhone,
      mobileOnlyVote: newCfg.mobileOnlyVote,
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
  const pinErr = verifyAdminPin_(adminPin);
  if (pinErr) return pinErr;
  const cfg = getConfig_();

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
      rowIndex: i + 1,
      thoiGian: dt,
      lop: String(r[1]).trim().toUpperCase(),
      vaiTro: String(r[2] || '').trim(),
      hoTen: String(r[3] || '').trim(),
      donViSdt: String(r[4] || '').trim(),
      deviceToken: String(r[5] || '').trim(),
      ghiChu: String(r[6] || '').trim(),
      fpHash: String(r[7] || '').trim()
    });
  }

  return {
    ok: true,
    config: {
      maxVotesPerUser: cfg.maxVotesPerUser,
      rankingTopN: cfg.rankingTopN,
      appMode: cfg.appMode,
      requireUniquePhone: cfg.requireUniquePhone,
      mobileOnlyVote: cfg.mobileOnlyVote,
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
  const pinErr = verifyAdminPin_(adminPin);
  if (pinErr) return pinErr;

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
  invalidatePublicCache_();

  return {
    ok: true,
    judges: cleanList,
    message: 'Đã lưu ' + cleanList.length + ' thành viên Ban Giám Khảo vào Google Sheets!'
  };
}

/**
 * Cho phép BTC cộng / điều chỉnh trực tiếp số phiếu bình chọn cho 1 lớp (hoạt động cả khi cổng đang đóng)
 */
function adminAddVotes(adminPin, lop, deltaCount, note) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureInitialized_();
    const pinErr = verifyAdminPin_(adminPin);
    if (pinErr) return pinErr;
    const cfg = getConfig_();
    if (cfg.effectiveVoteOpen) {
      return { ok: false, message: 'KHÔNG ĐƯỢC PHÉP: Cổng bình chọn đang mở, BTC không được can thiệp sửa/thêm phiếu trực tiếp. Hãy đóng cổng bình chọn trước!' };
    }

    const targetLop = String(lop || '').trim().toUpperCase();
    const delta = Math.round(Number(deltaCount) || 0);
    if (!targetLop || !delta || Math.abs(delta) > 500) {
      return { ok: false, message: 'Vui lòng chọn lớp và nhập số phiếu hợp lệ (±1 đến ±500).' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const artSheet = ss.getSheetByName(SHEET_NAMES.ARTWORKS);
    const artVals = artSheet.getDataRange().getValues();
    let artExists = false;
    for (let i = 1; i < artVals.length; i++) {
      if (String(artVals[i][1] || '').trim().toUpperCase() === targetLop) {
        artExists = true;
        break;
      }
    }
    if (!artExists) {
      return { ok: false, message: 'Không tìm thấy lớp ' + targetLop };
    }

    const voteSheet = ss.getSheetByName(SHEET_NAMES.VOTES);
    const now = new Date();
    const cleanNote = String(note || 'BTC bổ sung phiếu').trim();

    if (delta > 0) {
      const batch = [];
      const baseTs = Date.now();
      for (let k = 0; k < delta; k++) {
        const tk = 'btc_manual_' + baseTs + '_' + k;
        batch.push([now, targetLop, 'Ban Tổ Chức (Bổ sung)', 'BTC', tk, tk, cleanNote]);
      }
      const startRow = voteSheet.getLastRow() + 1;
      voteSheet.getRange(startRow, 1, batch.length, 7).setValues(batch);
    } else {
      let toRemove = Math.abs(delta);
      const voteRows = voteSheet.getDataRange().getValues();
      // Ưu tiên gỡ các phiếu BTC bổ sung gần nhất trước, sau đó mới tới phiếu thường nếu cần
      const btcIndices = [];
      const otherIndices = [];
      for (let i = voteRows.length - 1; i >= 1; i--) {
        if (String(voteRows[i][1] || '').trim().toUpperCase() !== targetLop) continue;
        const tk = String(voteRows[i][5] || '').trim();
        if (tk.indexOf('btc_manual_') === 0) btcIndices.push(i + 1);
        else otherIndices.push(i + 1);
      }
      const removeList = btcIndices.concat(otherIndices).slice(0, toRemove).sort((a, b) => b - a);
      for (let j = 0; j < removeList.length; j++) {
        voteSheet.deleteRow(removeList[j]);
      }
    }

    recalculateTotals_();

    // Đọc lại tổng phiếu mới nhất của lớp
    const refreshedArt = artSheet.getDataRange().getValues();
    let newVotes = 0;
    for (let i = 1; i < refreshedArt.length; i++) {
      if (String(refreshedArt[i][1] || '').trim().toUpperCase() === targetLop) {
        newVotes = Number(refreshedArt[i][8]) || 0;
        break;
      }
    }

    return {
      ok: true,
      lop: targetLop,
      delta: delta,
      newVotes: newVotes,
      message: (delta > 0 ? ('Đã thêm +' + delta) : ('Đã giảm ' + delta)) + ' phiếu cho lớp ' + targetLop + ' (Hiện tại: ' + newVotes + ' phiếu).'
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Lọc và lưu trữ dự phòng các dòng bình chọn trùng lặp theo danh sách đối soát của BTC
 */
function adminRemoveDuplicateRows(adminPin, targets) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureInitialized_();
    const pinErr = verifyAdminPin_(adminPin);
    if (pinErr) return pinErr;
    if (!Array.isArray(targets) || !targets.length) {
      return { ok: false, message: 'Danh sách dòng cần lọc trống.' };
    }

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const voteSheet = ss.getSheetByName(SHEET_NAMES.VOTES);
    const voteRows = voteSheet.getDataRange().getValues();
    const tz = ss.getSpreadsheetTimeZone() || 'Asia/Ho_Chi_Minh';

    let backupSheet = ss.getSheetByName('Binh_Chon_Da_Loc');
    if (!backupSheet) {
      backupSheet = ss.insertSheet('Binh_Chon_Da_Loc');
      backupSheet.appendRow(['Ngay_Loc', 'Dong_Goc', 'Thoi_Gian', 'Lop', 'Vai_Tro', 'Ho_Ten', 'Don_Vi_SDT', 'Device_Token', 'Ghi_Chu', 'Ly_Do_Loc']);
      styleHeader_(backupSheet, 10);
    }

    const toDeleteIndices = [];
    const matchedBackupRows = [];
    const perClassRemoved = {};
    const skipped = [];
    const usedSheetIndices = {};
    const now = new Date();

    for (let k = 0; k < targets.length; k++) {
      const t = targets[k] || {};
      const tLop = String(t.lop || '').trim().toUpperCase();
      const tToken = String(t.deviceToken || '').trim();
      const tRow = Number(t.rowIndex) || 0;
      const tReason = String(t.reason || 'Lọc trùng tên / cày ẩn danh').trim();

      let foundIdx = -1;
      // 1. Ưu tiên khớp đúng rowIndex - 1
      if (tRow >= 2 && tRow <= voteRows.length) {
        const idx = tRow - 1;
        const rLop = String(voteRows[idx][1] || '').trim().toUpperCase();
        const rTok = String(voteRows[idx][5] || '').trim();
        if (!usedSheetIndices[tRow] && rLop === tLop && rTok === tToken) {
          foundIdx = tRow;
        }
      }
      // 2. Fallback tìm theo cặp (Lop, Device_Token)
      if (foundIdx === -1 && tLop && tToken) {
        for (let i = 1; i < voteRows.length; i++) {
          const sheetRow = i + 1;
          if (usedSheetIndices[sheetRow]) continue;
          const rLop = String(voteRows[i][1] || '').trim().toUpperCase();
          const rTok = String(voteRows[i][5] || '').trim();
          if (rLop === tLop && rTok === tToken) {
            foundIdx = sheetRow;
            break;
          }
        }
      }

      if (foundIdx === -1) {
        skipped.push({ rowIndex: tRow, lop: tLop, deviceToken: tToken });
        continue;
      }

      usedSheetIndices[foundIdx] = true;
      toDeleteIndices.push(foundIdx);
      perClassRemoved[tLop] = (perClassRemoved[tLop] || 0) + 1;

      const r = voteRows[foundIdx - 1];
      const dtStr = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'dd/MM/yyyy HH:mm:ss') : String(r[0] || '');
      matchedBackupRows.push([
        now,
        foundIdx,
        dtStr,
        tLop,
        String(r[2] || ''),
        String(r[3] || ''),
        String(r[4] || ''),
        String(r[5] || ''),
        String(r[6] || ''),
        tReason
      ]);
    }

    if (matchedBackupRows.length > 0) {
      const startRow = backupSheet.getLastRow() + 1;
      backupSheet.getRange(startRow, 1, matchedBackupRows.length, 10).setValues(matchedBackupRows);
    }

    toDeleteIndices.sort((a, b) => b - a);
    for (let j = 0; j < toDeleteIndices.length; j++) {
      voteSheet.deleteRow(toDeleteIndices[j]);
    }

    recalculateTotals_();

    return {
      ok: true,
      removedCount: toDeleteIndices.length,
      perClassRemoved: perClassRemoved,
      skipped: skipped,
      message: 'Đã lọc và chuyển lưu ' + toDeleteIndices.length + ' phiếu trùng sang sheet Binh_Chon_Da_Loc.'
    };
  } finally {
    lock.releaseLock();
  }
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
    RANKING_TOP_N: 5,
    MAX_VOTES_PER_USER: 5,
    APP_MODE: 'OFFICIAL'
  };
  Object.keys(targets).forEach(key => {
    let found = false;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === key) {
        const cell = cfgSheet.getRange(i + 1, 2);
        cell.setValue(targets[key]);
        found = true;
        break;
      }
    }
    if (!found) {
      cfgSheet.appendRow([key, targets[key], 'Cấu hình BTC']);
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
    message: 'Đã cập nhật Top 5 BXH, 3 BGK và ' + presRes.updatedCount + ' bài thuyết minh!'
  };
}

function resetAdminPinDefault() {
  return setupOfficialConfig2026();
}
