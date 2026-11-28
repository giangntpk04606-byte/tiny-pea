const CONFIG = {
  SHOP_EMAIL: "",
  SPREADSHEET_ID: "",
  BRAND: "Tiny Pea",
  MAX_BEHAVIOR_SCORE: 60
};

const PROFILE_POINTS = { gender: 10, age: 10, budget: 10, need: 10 };
const BEHAVIOR_POINTS = {
  follow_social: 3, post_interaction: 2, livestream_interaction: 3,
  ask_product_info: 10, provide_contact: 10, specific_consult: 12,
  visit_store: 5, hold_item: 15, purchase_intent: 15
};

function doPost(e) {
  try {
    const data = e && e.postData && e.postData.contents
      ? JSON.parse(e.postData.contents) : (e && e.parameter ? e.parameter : {});
    if (String(data.website || "").trim()) return output({ ok: true }); // honeypot
    const result = processLead(data);
    return output({ ok: true, leadId: result.leadId, mqlScore: result.total, category: result.category });
  } catch (err) {
    console.error(err);
    return output({ ok: false, message: "Không thể xử lý yêu cầu." });
  }
}

function doGet() {
  return output({ service: "Tiny Pea lead automation", status: "ready" });
}

function output(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function processLead(d) {
  const email = clean(d.email, 150).toLowerCase();
  const name = clean(d.name, 100);
  if (!name || !email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    throw new Error("Invalid name/email");
  }
  if (d.consent !== "Đồng ý được liên hệ tư vấn") throw new Error("Missing consultation consent");

  const profile = {
    gender: clean(d.gender, 30),
    age: Number(d.age) || "",
    budget: clean(d.budget, 80),
    need: clean(d.need, 100)
  };
  let profileScore = 0;
  if (profile.gender === "Nữ" || profile.gender === "Nam - mua làm quà") profileScore += 10;
  if (profile.age !== "" && profile.age >= 18 && profile.age <= 30) profileScore += 10;
  if (profile.budget === "Phù hợp ngân sách Tiny Pea") profileScore += 10;
  if (profile.need) profileScore += 10;

  const events = [];
  const topic = clean(d.topic, 100);
  const product = clean(d.product, 150);
  const message = clean(d.message, 1000);
  // Only score behavior directly evidenced by this submitted form.
  if (topic || product || message) events.push({ type: "ask_product_info", points: 10 });
  events.push({ type: "provide_contact", points: 10 });
  if (product || message || topic === "Phối đồ" || topic === "Tư vấn size") {
    events.push({ type: "specific_consult", points: 12 });
  }

  const props = PropertiesService.getScriptProperties();
  const spreadsheetId = CONFIG.SPREADSHEET_ID || props.getProperty("SPREADSHEET_ID");
  if (!spreadsheetId) throw new Error("Run setupTinyPea() before receiving leads.");
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const leadsSheet = ss.getSheetByName("Khách hàng");
  const eventsSheet = ss.getSheetByName("Lịch sử hành vi");
  const leadId = "TP-" + Utilities.getUuid().slice(0, 8).toUpperCase();
  const now = new Date();

  // A new form submission is a new scoring cycle for this implementation.
  // Keep each behavior type once in this cycle; cap behavior total at 60.
  const unique = {};
  events.forEach(ev => unique[ev.type] = ev.points);
  const rawBehavior = Object.keys(unique).reduce((sum, key) => sum + unique[key], 0);
  const behaviorScore = Math.min(CONFIG.MAX_BEHAVIOR_SCORE, rawBehavior);
  const total = Math.min(100, profileScore + behaviorScore);
  const category = total >= 80 ? "MQL nóng" : total >= 60 ? "MQL ấm" : total >= 40 ? "Lead tiềm năng" : "Lead chưa đủ điều kiện";
  const marketingConsent = String(d.marketing_consent) === "true" || String(d.marketing_consent) === "on";

  leadsSheet.appendRow([
    now, leadId, name, email, clean(d.phone_domestic, 20), clean(d.phone_international, 20),
    profile.gender, profile.age, profile.budget, profile.need, topic, product, message,
    profileScore, rawBehavior, behaviorScore, total, category,
    "Đã gửi yêu cầu tư vấn", "Có", marketingConsent ? "Có" : "Không"
  ]);
  events.forEach(ev => eventsSheet.appendRow([now, leadId, ev.type, ev.points, "Website - biểu mẫu tư vấn"]));

  sendCustomerEmail({ name, email, topic, product });
  sendShopEmail({ now, leadId, name, email, phone: clean(d.phone_domestic, 20), topic, product, message, profileScore, rawBehavior, behaviorScore, total, category, marketingConsent });
  return { leadId, total, category };
}

function sendCustomerEmail(d) {
  const subject = "Tiny Pea đã nhận được thông tin tư vấn của nàng 💗";
  const body = "Chào " + d.name + ",\n\nTiny Pea đã nhận được yêu cầu tư vấn của nàng."
    + "\nNội dung: " + (d.topic || "Tư vấn sản phẩm")
    + (d.product ? "\nSản phẩm quan tâm: " + d.product : "")
    + "\n\nĐội ngũ Tiny Pea sẽ liên hệ hỗ trợ nàng trong thời gian sớm nhất."
    + "\nFacebook: https://www.facebook.com/tinypea.233"
    + "\nInstagram: https://www.instagram.com/tinypea.2303/"
    + "\n\nCảm ơn nàng đã quan tâm Tiny Pea! 💗";
  GmailApp.sendEmail(d.email, subject, body, { name: CONFIG.BRAND });
}

function sendShopEmail(d) {
  const shopEmail = PropertiesService.getScriptProperties().getProperty("SHOP_EMAIL");
  if (!shopEmail) return;
  const subject = "[Tiny Pea] Khách hàng mới - " + d.category + " (" + d.total + "/100)";
  const body = [
    "Có khách hàng mới gửi biểu mẫu trên website Tiny Pea.",
    "Mã khách hàng: " + d.leadId, "Thời gian: " + d.now,
    "Họ và tên: " + d.name, "Email: " + d.email, "Số điện thoại: " + d.phone,
    "Nhu cầu: " + d.topic, "Sản phẩm quan tâm: " + d.product, "Nội dung tư vấn: " + d.message,
    "", "Điểm hồ sơ: " + d.profileScore + "/40",
    "Điểm hành vi thô: " + d.rawBehavior,
    "Điểm hành vi sau giới hạn: " + d.behaviorScore + "/60",
    "Tổng MQL: " + d.total + "/100", "Phân loại: " + d.category,
    "Đồng ý nhận email tiếp thị: " + (d.marketingConsent ? "Có" : "Không"),
    "", "Lưu ý: Các hành vi mạng xã hội, livestream, ghé cửa hàng, giữ hàng và ý định mua cần được shop xác minh/ghi nhận riêng; không tự động cộng điểm từ biểu mẫu."
  ].join("\n");
  GmailApp.sendEmail(shopEmail, subject, body, { name: CONFIG.BRAND });
}

function clean(value, max) {
  return String(value == null ? "" : value).trim().replace(/[<>]/g, "").slice(0, max);
}

function setupTinyPea() {
  const props = PropertiesService.getScriptProperties();
  let id = CONFIG.SPREADSHEET_ID || props.getProperty("SPREADSHEET_ID");
  let ss;
  if (id) {
    ss = SpreadsheetApp.openById(id);
  } else {
    ss = SpreadsheetApp.create("Tiny Pea - Customer & MQL Database");
    props.setProperty("SPREADSHEET_ID", ss.getId());
  }
  let leads = ss.getSheetByName("Leads");
  if (!leads) leads = ss.insertSheet("Khách hàng");
  if (leads.getLastRow() === 0) leads.appendRow([
    "Created At", "Lead ID", "Name", "Email", "Phone", "Phone +84",
    "Gender", "Age", "Budget", "Shopping Need", "Topic", "Product", "Message",
    "Profile Score", "Behavior Raw", "Behavior Capped", "MQL Total", "MQL Category",
    "Lead Status", "Consultation Consent", "Marketing Consent"
  ]);
  let log = ss.getSheetByName("BehaviorLog");
  if (!log) log = ss.insertSheet("Lịch sử hành vi");
  if (log.getLastRow() === 0) log.appendRow(["Thời gian ghi nhận", "Mã khách hàng", "Hành vi", "Điểm", "Bằng chứng ghi nhận"]);
  [leads, log].forEach(sh => {
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight("bold");
    sh.autoResizeColumns(1, sh.getLastColumn());
  });
  Logger.log("Spreadsheet URL: " + ss.getUrl());
}

function testEmailPermission() {
  const email = Session.getEffectiveUser().getEmail();
  GmailApp.sendEmail(email, "Tiny Pea - Kiểm tra email tự động", "Kết nối Gmail của Tiny Pea đã hoạt động.");
}


/**
 * Chạy một lần để chuyển bảng tính hiện tại sang tiếng Việt.
 * Giữ nguyên dữ liệu khách hàng đã thu thập.
 */
function chuyenSangTiengViet() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty("SPREADSHEET_ID");
  if (!id) throw new Error("Chưa tìm thấy SPREADSHEET_ID. Hãy chạy setupTinyPea trước.");
  const ss = SpreadsheetApp.openById(id);

  let leads = ss.getSheetByName("Khách hàng") || ss.getSheetByName("Leads");
  if (!leads) throw new Error("Không tìm thấy trang tính Leads/Khách hàng.");
  if (leads.getName() === "Leads") leads.setName("Khách hàng");

  let log = ss.getSheetByName("Lịch sử hành vi") || ss.getSheetByName("BehaviorLog");
  if (!log) {
    log = ss.insertSheet("Lịch sử hành vi");
  } else if (log.getName() === "BehaviorLog") {
    log.setName("Lịch sử hành vi");
  }

  const leadHeaders = [
    "Thời gian tạo", "Mã khách hàng", "Họ và tên", "Email", "Số điện thoại", "Số điện thoại quốc tế",
    "Giới tính", "Độ tuổi", "Ngân sách", "Nhu cầu mua sắm", "Chủ đề tư vấn", "Sản phẩm quan tâm", "Nội dung tư vấn",
    "Điểm hồ sơ", "Điểm hành vi ban đầu", "Điểm hành vi sau giới hạn", "Tổng điểm MQL", "Phân loại khách hàng",
    "Trạng thái chăm sóc", "Đồng ý tư vấn", "Đồng ý nhận email tiếp thị"
  ];
  const logHeaders = ["Thời gian ghi nhận", "Mã khách hàng", "Hành vi", "Điểm", "Bằng chứng ghi nhận"];

  leads.getRange(1, 1, 1, leadHeaders.length).setValues([leadHeaders]);
  log.getRange(1, 1, 1, logHeaders.length).setValues([logHeaders]);

  [leads, log].forEach(sh => {
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight("bold");
    sh.autoResizeColumns(1, sh.getLastColumn());
  });

  Logger.log("Đã chuyển tên trang tính và tiêu đề sang tiếng Việt: " + ss.getUrl());
}


/* =========================================================
 * EMAIL KHUYẾN MÃI THEO LỊCH
 * Cài đặt bằng cách chạy kichHoatTuDongEmailKhuyenMai() một lần.
 * ========================================================= */

const MARKETING_SHEET = "Chiến dịch khuyến mãi";
const MARKETING_LOG_SHEET = "Lịch sử gửi email";
const MARKETING_MAX_ATTEMPTS = 3;

/**
 * Tạo bảng chiến dịch, bảng nhật ký và kích hoạt bộ kiểm tra lịch.
 * Chạy thủ công một lần trong Apps Script, sau khi cấp quyền.
 */
function kichHoatTuDongEmailKhuyenMai() {
  const props = PropertiesService.getScriptProperties();
  const spreadsheetId = CONFIG.SPREADSHEET_ID || props.getProperty("SPREADSHEET_ID");
  if (!spreadsheetId) throw new Error("Chưa có bảng dữ liệu. Hãy chạy setupTinyPea() trước.");

  const ss = SpreadsheetApp.openById(spreadsheetId);
  let campaignSheet = ss.getSheetByName(MARKETING_SHEET);
  if (!campaignSheet) campaignSheet = ss.insertSheet(MARKETING_SHEET);
  if (campaignSheet.getLastRow() === 0) {
    campaignSheet.appendRow([
      "Mã chiến dịch", "Trạng thái", "Thời gian gửi", "Tiêu đề email",
      "Nội dung email", "Số khách đủ điều kiện", "Số email đã gửi",
      "Số email lỗi", "Cập nhật gần nhất"
    ]);
  }

  let logSheet = ss.getSheetByName(MARKETING_LOG_SHEET);
  if (!logSheet) logSheet = ss.insertSheet(MARKETING_LOG_SHEET);
  if (logSheet.getLastRow() === 0) {
    logSheet.appendRow([
      "Mã chiến dịch", "Email khách hàng", "Trạng thái",
      "Số lần thử", "Thời gian gửi gần nhất", "Thông tin lỗi"
    ]);
  }

  [campaignSheet, logSheet].forEach(sh => {
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight("bold");
    sh.autoResizeColumns(1, sh.getLastColumn());
  });

  // Tránh tạo nhiều trigger giống nhau khi người dùng chạy lại hàm.
  const triggers = ScriptApp.getProjectTriggers();
  const exists = triggers.some(t => t.getHandlerFunction() === "guiEmailKhuyenMaiTheoLich");
  if (!exists) {
    ScriptApp.newTrigger("guiEmailKhuyenMaiTheoLich")
      .timeBased()
      .everyMinutes(15)
      .create();
  }

  Logger.log("Đã kích hoạt kiểm tra lịch gửi email mỗi 15 phút. Bảng dữ liệu: " + ss.getUrl());
}

/**
 * Trigger chạy định kỳ, chỉ xử lý chiến dịch đã đến giờ và đang được lên lịch.
 */
function guiEmailKhuyenMaiTheoLich() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;

  try {
    const props = PropertiesService.getScriptProperties();
    const spreadsheetId = CONFIG.SPREADSHEET_ID || props.getProperty("SPREADSHEET_ID");
    if (!spreadsheetId) throw new Error("Không tìm thấy SPREADSHEET_ID.");

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const campaignSheet = ss.getSheetByName(MARKETING_SHEET);
    const logSheet = ss.getSheetByName(MARKETING_LOG_SHEET);
    const leadsSheet = ss.getSheetByName("Khách hàng");
    if (!campaignSheet || !logSheet || !leadsSheet) {
      throw new Error("Thiếu bảng chiến dịch, lịch sử gửi hoặc khách hàng. Hãy chạy kichHoatTuDongEmailKhuyenMai().");
    }

    const campaignRows = campaignSheet.getDataRange().getValues();
    const now = new Date();
    for (let i = 1; i < campaignRows.length; i++) {
      const row = campaignRows[i];
      const campaignId = clean(row[0], 80);
      const status = clean(row[1], 40);
      const sendAt = row[2] instanceof Date ? row[2] : new Date(row[2]);
      const subject = clean(row[3], 200);
      const body = String(row[4] == null ? "" : row[4]).trim();

      if (!campaignId || !subject || !body || isNaN(sendAt.getTime()) || sendAt > now) continue;
      if (status !== "Đã lên lịch" && status !== "Đang gửi") continue;

      campaignSheet.getRange(i + 1, 2).setValue("Đang gửi");
      campaignSheet.getRange(i + 1, 9).setValue(new Date());

      const recipients = getLatestMarketingOptIns_(leadsSheet);
      const history = getCampaignEmailHistory_(logSheet, campaignId);
      const remainingQuota = MailApp.getRemainingDailyQuota();
      let quotaReached = remainingQuota <= 0;
      let newlySent = 0;
      let newlyFailed = 0;

      for (const email of recipients) {
        const record = history[email] || { sent: false, attempts: 0 };
        if (record.sent || record.attempts >= MARKETING_MAX_ATTEMPTS) continue;
        if (MailApp.getRemainingDailyQuota() <= 0) {
          quotaReached = true;
          break;
        }

        const attempt = record.attempts + 1;
        try {
          const message = body +
            "\\n\\n---\\nTiny Pea gửi email này vì nàng đã đồng ý nhận thông tin ưu đãi. " +
            "Nếu không muốn nhận email khuyến mãi trong tương lai, nàng có thể trả lời email này với nội dung TỪ CHỐI.";
          GmailApp.sendEmail(email, subject, message, { name: CONFIG.BRAND });
          logSheet.appendRow([campaignId, email, "Đã gửi", attempt, new Date(), ""]);
          history[email] = { sent: true, attempts: attempt };
          newlySent++;
        } catch (err) {
          const errorMessage = clean(err && err.message ? err.message : String(err), 500);
          logSheet.appendRow([campaignId, email, "Lỗi", attempt, new Date(), errorMessage]);
          history[email] = { sent: false, attempts: attempt };
          newlyFailed++;
        }
      }

      let sentCount = 0;
      let failedCount = 0;
      let pendingCount = 0;
      recipients.forEach(email => {
        const rec = history[email] || { sent: false, attempts: 0 };
        if (rec.sent) sentCount++;
        else if (rec.attempts >= MARKETING_MAX_ATTEMPTS) failedCount++;
        else pendingCount++;
      });

      campaignSheet.getRange(i + 1, 6, 1, 4).setValues([[
        recipients.length, sentCount, failedCount, new Date()
      ]]);

      if (pendingCount > 0 || quotaReached) {
        campaignSheet.getRange(i + 1, 2).setValue("Đã lên lịch");
      } else if (failedCount > 0) {
        campaignSheet.getRange(i + 1, 2).setValue("Gửi một phần");
      } else {
        campaignSheet.getRange(i + 1, 2).setValue("Đã gửi");
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/**
 * Chỉ lấy email hợp lệ và có lựa chọn tiếp thị mới nhất là "Có".
 * Nếu một email xuất hiện nhiều lần, chỉ giữ một địa chỉ.
 */
function getLatestMarketingOptIns_(leadsSheet) {
  const rows = leadsSheet.getDataRange().getValues();
  const latest = {};
  for (let i = 1; i < rows.length; i++) {
    const email = clean(rows[i][3], 150).toLowerCase();
    if (!email || !/^[^\\s@]+@[^\\s@]+\\.[^\\s@]+$/.test(email)) continue;
    latest[email] = clean(rows[i][20], 10) === "Có";
  }
  return Object.keys(latest).filter(email => latest[email]);
}

/**
 * Đọc lịch sử gửi của chiến dịch; chỉ trạng thái "Đã gửi" được xem là hoàn tất.
 * Các lần lỗi được đếm để giới hạn tối đa 3 lần thử mỗi địa chỉ.
 */
function getCampaignEmailHistory_(logSheet, campaignId) {
  const rows = logSheet.getDataRange().getValues();
  const history = {};
  for (let i = 1; i < rows.length; i++) {
    if (clean(rows[i][0], 80) !== campaignId) continue;
    const email = clean(rows[i][1], 150).toLowerCase();
    if (!email) continue;
    if (!history[email]) history[email] = { sent: false, attempts: 0 };
    history[email].attempts = Math.max(history[email].attempts, Number(rows[i][3]) || 0);
    if (clean(rows[i][2], 30) === "Đã gửi") history[email].sent = true;
  }
  return history;
}
