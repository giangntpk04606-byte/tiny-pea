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
