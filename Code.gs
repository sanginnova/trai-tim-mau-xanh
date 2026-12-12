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
  { stt: 2, lop: '10D2', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: '' },
  { stt: 3, lop: '10D3', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Trái tim màu xanh' },
  { stt: 4, lop: '10D4', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Tiếp bước truyền thống, vững bước tương lai' },
  { stt: 5, lop: '10D5', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: '22/12 - Vang mãi bản hùng ca người lính Việt Nam' },
  { stt: 6, lop: '10D6', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Tổ quốc trong trái tim người lính' },
  { stt: 7, lop: '10D7', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Tri ân thầy cô - Thắp sáng ước mơ' },
  { stt: 8, lop: '10D8', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: '' },
  { stt: 9, lop: '10D9', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Áo lính và bụi phấn' },
  { stt: 10, lop: '10D10', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: 'Tri ân quá khứ - kiến tạo tương lai' },
  { stt: 11, lop: '10D11', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Người thầy lớp nghề' },
  { stt: 12, lop: '10D12', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Vững tay súng - Sáng trang đời' },
  { stt: 13, lop: '10D13', khoi: '10', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Giữ vững chủ quyền biển đảo Việt Nam' },
  { stt: 14, lop: '10D14', khoi: '10', hinhthuc: 'Báo tường A0', tentacpham: '' },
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
  { stt: 26, lop: '11B9', khoi: '11', hinhthuc: 'Báo tường A0', tentacpham: '' },
  { stt: 27, lop: '11B10', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Ngọn cờ Cụ Hồ, ngàn năm rực sáng' },
  { stt: 28, lop: '11B11', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: 'TỪ KHÓI LỬA ĐẾN HÒA BÌNH' },
  { stt: 29, lop: '11B12', khoi: '11', hinhthuc: 'Tranh vẽ A1', tentacpham: '' },
  { stt: 30, lop: '12B1', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Người lính Việt Nam – Từ khói lửa chiến tranh đến bầu trời hòa bình' },
  { stt: 31, lop: '12B2', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Ánh xanh truyền lửa, vững bước tương lai' },
  { stt: 32, lop: '12B3', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'VỮNG BƯỚC DƯỚI LÁ CỜ QUÂN ĐỘI NHÂN DÂN VIỆT NAM' },
  { stt: 33, lop: '12B4', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Người gieo mầm xanh' },
  { stt: 34, lop: '12B5', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Mảnh ghép tự hào' },
  { stt: 35, lop: '12B6', khoi: '12', hinhthuc: 'Tranh vẽ A1', tentacpham: 'Viết tiếp màu xanh hòa bình' }
];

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
    const rows = INITIAL_ARTWORKS.map(item => [
      item.stt, item.lop, item.khoi, item.hinhthuc, item.tentacpham,
      '', '', '', 0, 0, 0
    ]);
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
function syncDrivePresentations(adminPin) {
  ensureInitialized_();
  const cfg = getConfig_();
  if (String(adminPin).trim() !== cfg.adminPin) {
    return { ok: false, message: 'Sai mã PIN Ban Tổ Chức.' };
  }

  const folder = DriveApp.getFolderById(DRIVE_FOLDER_ID);
  const files = folder.getFiles();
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

  while (files.hasNext()) {
    const file = files.next();
    const fname = file.getName().toUpperCase();
    const mime = file.getMimeType();
    const url = file.getUrl();

    // Đảm bảo ai có link cũng xem được khi quét QR
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {}

    for (let c = 0; c < classList.length; c++) {
      const target = classList[c];
      const regex = new RegExp('(^|[^A-Z0-9])' + target.lop + '([^0-9]|$)');
      if (regex.test(fname)) {
        if (mime.indexOf('image/') === 0) {
          artSheet.getRange(target.rowIdx, 7).setValue(url);
          matchedImgs++;
        } else {
          artSheet.getRange(target.rowIdx, 8).setValue(url);
          matchedDocs++;
        }
        break;
      }
    }
  }

  return {
    ok: true,
    message: 'Đồng bộ hoàn tất: gắn ' + matchedDocs + ' bài thuyết minh và ' + matchedImgs + ' ảnh tác phẩm từ Drive.'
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

  return { ok: true, message: 'Đã cập nhật PIN BTC 686868, Top 5 BXH và 3 BGK chính thức (PIN 2026).' };
}

function resetAdminPinDefault() {
  return setupOfficialConfig2026();
}
