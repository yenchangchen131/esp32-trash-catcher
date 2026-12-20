// 純 LLM 版的簡報：report/finalSlide_trashCan_LLM.pptx
//
// 內容照 report/finalReport_trashCan_LLM.md，改報告時這裡也要跟著改。
// 參考影片的截圖和 GIF 在 report/reference_video/（README.md 有時間點）。
// 需要 npm 套件 pptxgenjs、sharp（SVG 圖轉 PNG）。在任一個資料夾 `npm install pptxgenjs sharp`，再
//   NODE_PATH=<那個資料夾>/node_modules node tools/build_llm_slides.js
const fs = require("fs");
const path = require("path");
const sharp = require("sharp");
const pptxgen = require("pptxgenjs");

const ROOT = path.join(__dirname, "..");
const OUT = process.argv[2] || path.join(ROOT, "report", "finalSlide_trashCan_LLM.pptx");
const FIG = n => path.join(ROOT, "figures", n);

const INK = "1F2933", MUTED = "5B6B82", FAINT = "8A94A6", LINE = "D0D5DD";
const CARD = "F2F4F7", CARD2 = "F7F8FA", NAVY = "1F4E8C", RED = "C8102E", WHITE = "FFFFFF";
const FONT = "Microsoft JhengHei", MONO = "Courier New";
const W = 13.333, X0 = 0.6, CW = W - 2 * X0;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.title = "自動接垃圾桶：純 LLM 生成版";
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };

pres.defineSlideMaster({
  title: "CONTENT",
  background: { color: WHITE },
  objects: [
    { placeholder: { options: { name: "title", type: "title", x: X0, y: 0.3, w: CW, h: 0.75,
      fontFace: FONT, fontSize: 30, bold: true, color: INK, valign: "middle", align: "left", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "sub", type: "body", x: X0, y: 1.02, w: CW, h: 0.42,
      fontFace: FONT, fontSize: 16, color: MUTED, valign: "top", align: "left", margin: 0 }, text: "" } },
  ],
  slideNumber: { x: W - 0.9, y: 7.05, w: 0.5, h: 0.3, fontFace: FONT, fontSize: 10, color: FAINT, align: "right" },
});

// ---------- helpers ----------
const T = (s, text, o) => s.addText(text, { fontFace: FONT, color: INK, margin: 0, isTextBox: true, ...o });

function slide(title, sub) {
  const s = pres.addSlide({ masterName: "CONTENT" });
  s.addText(title, { placeholder: "title" });
  if (sub) s.addText(sub, { placeholder: "sub" });
  return s;
}

function card(s, x, y, w, h, head, body, o = {}) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: o.fill || CARD },
    line: { color: o.border || (o.fill || CARD), width: o.border ? 1.5 : 0.75 } });
  const pad = 0.2;
  if (head) T(s, head, { x: x + pad, y: y + 0.15, w: w - 2 * pad, h: 0.42, fontSize: o.headSize || 17,
                         bold: true, color: o.headColor || NAVY, valign: "top" });
  if (body) T(s, body, { x: x + pad, y: y + (head ? 0.62 : 0.18), w: w - 2 * pad,
                         h: h - (head ? 0.75 : 0.3), fontSize: o.size || 14, color: o.color || INK,
                         valign: "top", paraSpaceAfter: 4 });
}

function stat(s, x, y, w, h, num, label, note, color = NAVY, numSize = 34) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: CARD2 }, line: { color: LINE, width: 0.75 } });
  T(s, num, { x: x + 0.2, y: y + 0.15, w: w - 0.4, h: 0.75, fontSize: numSize, bold: true, color, valign: "middle" });
  T(s, label, { x: x + 0.2, y: y + 0.92, w: w - 0.4, h: 0.38, fontSize: 14, valign: "top" });
  if (note) T(s, note, { x: x + 0.2, y: y + 1.28, w: w - 0.4, h: h - 1.35, fontSize: 12, color: MUTED, valign: "top" });
}

function table(s, rows, x, y, w, colW, o = {}) {
  const size = o.size || 13;
  const data = rows.map((r, i) => r.map(c => {
    const cell = typeof c === "object" ? c : { text: String(c) };
    return { text: cell.text, options: {
      fontFace: FONT, fontSize: size, margin: [3, 6, 3, 6], valign: "middle",
      color: i === 0 ? WHITE : (cell.color || INK), bold: i === 0 || cell.bold,
      fill: { color: i === 0 ? NAVY : (cell.fill || WHITE) },
    } };
  }));
  s.addTable(data, { x, y, w, colW, border: { type: "solid", pt: 0.75, color: LINE },
                     rowH: o.rowH || 0.36, autoPage: false });
}

function code(s, text, x, y, w, h, size = 12) {
  s.addShape(pres.shapes.RECTANGLE, { x, y, w, h, fill: { color: CARD2 }, line: { color: LINE, width: 0.75 } });
  s.addText(text, { x: x + 0.15, y: y + 0.12, w: w - 0.3, h: h - 0.24, fontFace: MONO, fontSize: size,
                    color: INK, valign: "top", margin: 0, isTextBox: true });
}

const pngCache = {};
async function png(file) {
  if (!pngCache[file]) {
    const buf = await sharp(fs.readFileSync(file), { density: 200 }).png().toBuffer();
    const m = await sharp(buf).metadata();
    pngCache[file] = { data: "image/png;base64," + buf.toString("base64"), ar: m.width / m.height };
  }
  return pngCache[file];
}
// fit an image inside the box, centered
async function image(s, file, x, y, w, h) {
  const p = await png(file);
  let iw = w, ih = w / p.ar;
  if (ih > h) { ih = h; iw = h * p.ar; }
  s.addImage({ data: p.data, x: x + (w - iw) / 2, y: y + (h - ih) / 2, w: iw, h: ih });
}
// GIF/JPG kept as is (GIF stays animated); fit inside the box, centered
async function photo(s, file, x, y, w, h) {
  const m = await sharp(file).metadata();
  const ar = m.width / (m.pageHeight || m.height);
  let iw = w, ih = w / ar;
  if (ih > h) { ih = h; iw = h * ar; }
  s.addImage({ path: file, x: x + (w - iw) / 2, y: y + (h - ih) / 2, w: iw, h: ih });
}
const REF = n => path.join(ROOT, "report", "reference_video", n);

// storyline: chapter tag and progress strip at the top right
const CHAPTERS = ["起點", "逆向工程 REA", "純 LLM 的做法", "LLM 產生的設計和程式", "驗證", "比較與結論"];
function tag(s, ch) {
  T(s, "①②③④⑤⑥"[ch - 1] + " " + CHAPTERS[ch - 1], { x: 6.6, y: 0.07, w: 3.75, h: 0.3, fontSize: 11, bold: true,
    color: RED, align: "right", valign: "middle" });
  for (let k = 0; k < 6; k++)
    s.addShape(pres.shapes.RECTANGLE, { x: 10.5 + k * 0.37, y: 0.18, w: 0.3, h: 0.08, line: { type: "none" },
      fill: { color: k + 1 === ch ? RED : (k + 1 < ch ? "9FB3CF" : LINE) } });
}
function chapter(ch, title, sub) { const s = slide(title, sub); tag(s, ch); return s; }

const caption = (s, text, x, y, w) => T(s, text, { x, y, w, h: 0.32, fontSize: 12, color: MUTED });

function steps(s, items, x, y, w, h) {
  const gap = 0.25, cw = (w - gap * (items.length - 1)) / items.length;
  items.forEach(([head, body], k) => {
    const cx = x + k * (cw + gap);
    s.addShape(pres.shapes.RECTANGLE, { x: cx, y, w: cw, h, fill: { color: CARD }, line: { color: CARD, width: 0.75 } });
    s.addShape(pres.shapes.OVAL, { x: cx + 0.2, y: y + 0.2, w: 0.5, h: 0.5, fill: { color: RED }, line: { color: RED } });
    T(s, String(k + 1), { x: cx + 0.2, y: y + 0.2, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: WHITE, align: "center", valign: "middle" });
    T(s, head, { x: cx + 0.82, y: y + 0.2, w: cw - 1.0, h: 0.5, fontSize: 16, bold: true, valign: "middle" });
    T(s, body, { x: cx + 0.2, y: y + 0.9, w: cw - 0.4, h: h - 1.05, fontSize: 13, color: MUTED, valign: "top" });
  });
}

// ---------- slides ----------
async function build() {
  // 1 cover
  {
    const s = pres.addSlide();
    T(s, "嵌入式系統設計　期末專題", { x: X0, y: 0.9, w: 6.2, h: 0.4, fontSize: 16, bold: true, color: RED });
    T(s, "自動接垃圾桶", { x: X0, y: 1.45, w: 6.2, h: 0.95, fontSize: 44, bold: true });
    T(s, "純 LLM 生成版：用 LLM 討論出藍圖，再由 LLM 直接寫程式", { x: X0, y: 2.55, w: 6.0, h: 0.8, fontSize: 18, color: NAVY });
    T(s, "2026 年 11 月 2 日～12 月 7 日：藍圖、IDEF0 和 GRAFCET 草稿、所有程式都由 LLM 產生，做出能動的車；12 月 8 日起改用 MIAT 方法，寫在另一份報告",
      { x: X0, y: 3.4, w: 5.9, h: 1.0, fontSize: 13, color: MUTED });
    T(s, "組員：114522125 陳彥璋\n　　　114527004 譚聲全\n指導教授：陳慶瀚", { x: X0, y: 4.9, w: 5.5, h: 1.3, fontSize: 15 });
    await photo(s, path.join(ROOT, "photos", "2026-12-07_catch_5992_frame_15s.jpg"), 6.9, 1.85, 5.9, 3.32);
    caption(s, "12/7 試接：手機開 LLM 寫的網頁，準備丟罐子（試接影片第 15 秒）",
      6.9, 5.27, 5.9);
  }

  // agenda
  {
    const s = slide("報告的故事線", "從一支影片開始：先拆解別人的作品，再看純 LLM 怎麼把它做出來，最後和 MIAT 版比較");
    const items = [
      ["起點", "何同學（HTX Studio）的自動接垃圾桶影片，訂下要重現的行為"],
      ["逆向工程 REA", "從影片判讀它的鏡頭和輪子，用 LLM 寫的模擬決定怎麼改"],
      ["純 LLM 的做法", "一句話換一份藍圖，36 天、4 版藍圖、247 個 commit"],
      ["LLM 產生的設計和程式", "IDEF0、GRAFCET 草稿和程式各自由 LLM 產生"],
      ["驗證", "四項驗收過關、試接 10 次接到 7 次、11 個問題"],
      ["比較與結論", "和 MIAT 版用同一組評估參數比較，再談分工"],
    ];
    items.forEach(([h, b], k) => {
      const x = X0 + (k % 3) * 4.1, y = 1.75 + Math.floor(k / 3) * 2.55;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 3.85, h: 2.3, fill: { color: CARD }, line: { color: CARD } });
      s.addShape(pres.shapes.OVAL, { x: x + 0.22, y: y + 0.22, w: 0.55, h: 0.55, fill: { color: RED }, line: { color: RED } });
      T(s, String(k + 1), { x: x + 0.22, y: y + 0.22, w: 0.55, h: 0.55, fontSize: 18, bold: true, color: WHITE, align: "center", valign: "middle" });
      T(s, h, { x: x + 0.95, y: y + 0.22, w: 2.75, h: 0.55, fontSize: 19, bold: true, color: NAVY, valign: "middle" });
      T(s, b, { x: x + 0.22, y: y + 0.98, w: 3.4, h: 1.25, fontSize: 15, valign: "top" });
    });
  }

  // origin: the reference video
  {
    const s = chapter(1, "起點：何同學的自動接垃圾桶", "HTX Studio 2025 年 7 月的影片：垃圾丟出去，桶子自己移過去接住");
    await photo(s, REF("ref_catch_low_angle.gif"), X0, 1.6, 6.9, 3.9);
    caption(s, "參考影片 1:13，邊走邊丟橘子皮，桶子移過去接住（截自影片，放慢 1.5 倍）", X0, 5.6, 6.9);
    card(s, 7.8, 1.6, 4.93, 2.2, "影片裡看得到的",
      "• 有人丟垃圾，桶子在垃圾飛行時移動\n• 落地前移到落點下方接住\n• 沒有公開程式碼、電路和接住率", { size: 15 });
    card(s, 7.8, 4.0, 4.93, 2.2, "我們的問題",
      "只有影片可以看，能不能用課堂的 ESP32-S3 和約 NT$4,700 的零件，重現「看到、預測、移過去接」？",
      { size: 15, border: RED, headColor: RED });
    T(s, "兩份報告的起點相同：先做逆向工程（REA），再分成純 LLM 和 MIAT 兩條路。",
      { x: X0, y: 6.3, w: CW, h: 0.5, fontSize: 17, bold: true, color: NAVY });
  }

  // REA: what the video shows
  {
    const s = chapter(2, "REA：從影片判讀它怎麼看、怎麼算、怎麼動", "逐段看影片，只記畫面看得到或旁白有說的；時間是影片的時間點");
    const cols = [
      ["輸入：鏡頭", "ref_upward_camera_mount_46s.jpg", "桶口內壁上緣 1 顆朝上的廣角鏡頭，3D 列印支架固定（0:46）"],
      ["處理：辨識和預測", "ref_detection_tracking.gif", "自己訓練的辨識模型框出瓶子，邊飛邊畫出拋物線（0:47～0:51）"],
      ["輸出：底盤", "ref_swerve_chassis_28s.jpg", "桶底 3 個舵輪、120° 排列；旁白說「加了三個舵輪」（0:28）"],
    ];
    for (let k = 0; k < 3; k++) {
      const [h, f, c] = cols[k], x = X0 + k * 4.1;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.6, w: 3.85, h: 4.15, fill: { color: CARD }, line: { color: CARD } });
      T(s, h, { x: x + 0.2, y: 1.72, w: 3.45, h: 0.45, fontSize: 17, bold: true, color: NAVY, valign: "middle" });
      await photo(s, REF(f), x + 0.2, 2.25, 3.45, 1.95);
      T(s, c, { x: x + 0.2, y: 4.35, w: 3.45, h: 1.3, fontSize: 14, valign: "top" });
    }
    card(s, X0, 5.95, CW, 0.95, null,
      "看不出來的不猜：運算在哪片板子、單顆鏡頭怎麼估高度、接住率多少，影片都沒交代，改請 LLM 寫模擬比較（11/4）。",
      { size: 15, color: MUTED });
  }

  // REA: camera placement
  {
    const s = chapter(2, "REA：鏡頭要朝上 1 顆，還是朝丟的人 2 顆？", "原作的鏡頭只看得到桶子上方：垃圾要飛過桶頂才看得到，看到時已經快落地");
    await photo(s, REF("ref_bucket_fov_48s.jpg"), X0, 1.6, 5.9, 3.32);
    caption(s, "0:48 原片字幕：鏡頭視野外看不到，所以垃圾必須扔過桶頂", X0, 5.0, 5.9);
    table(s, [
      ["鏡頭擺法（模擬，8.6 cm 的球）", "30～40 cm 接住率"],
      ["1 台魚眼朝上（原作的擺法），用球的大小推距離", "62%"],
      ["1 台魚眼朝丟的人，用球的大小推距離", "60%"],
      ["2 台都換 160° 魚眼", "80%"],
      [{ text: "2 台一般鏡頭朝丟的人（採用）", color: RED, bold: true }, { text: "85%", color: RED, bold: true }],
    ], 6.8, 1.6, 5.93, [4.33, 1.6], { size: 14, rowH: 0.55 });
    caption(s, "LLM 寫的 sim/sim_fisheye.py，落點離原位 30～40 cm，每格 600 次", 6.8, 4.45, 5.93);
    card(s, 6.8, 4.95, 5.93, 1.95, "結果",
      "兩片 XIAO ESP32S3 Sense 朝丟的人、上仰 40°，出手後約 0.11 s 就能開始預測。數字是模擬值，不是量測。", { size: 15 });
  }

  // REA: wheels
  {
    const s = chapter(2, "REA：輪子要用舵輪，還是麥克納姆輪？", "原作桶底 3 個舵輪：每個輪子先轉向再出力，任何方向都用得到全部的抓地力");
    await photo(s, REF("ref_swerve_chassis_28s.jpg"), X0, 1.6, 2.9, 1.63);
    await photo(s, REF("ref_swerve_wheel_closeup_29s.jpg"), 3.6, 1.6, 2.9, 1.63);
    caption(s, "0:28 桶底 3 個舵輪；0:29 單顆舵輪是一般滾輪裝在轉向座上", X0, 3.3, 5.9);
    card(s, X0, 3.85, 5.9, 3.05, "結果",
      "舵輪要多 4 顆舵機、降壓模組、軸承和支架，底板要重做，約多 NT$700～2,000。加紙板漏斗後兩者差不多，所以用 4 個 80 mm 麥克納姆輪加 399 轉馬達。",
      { size: 15 });
    table(s, [
      ["底盤（模擬）", "30～40 cm", "40～50 cm"],
      ["舵輪 4 組，270° 舵機", "90%", "67%"],
      [{ text: "麥克納姆輪，399 轉（採用）", color: RED, bold: true }, { text: "88%", color: RED, bold: true }, { text: "59%", color: RED, bold: true }],
      ["舵輪 4 組＋漏斗", "96%", "81%"],
      [{ text: "麥克納姆輪 399 轉＋漏斗", color: RED, bold: true }, { text: "96%", color: RED, bold: true }, { text: "77%", color: RED, bold: true }],
    ], 6.8, 1.6, 5.93, [3.33, 1.3, 1.3], { size: 14, rowH: 0.55 });
    caption(s, "LLM 寫的 sim/sim_swerve.py；模擬比的是 4 組舵輪，原作是 3 組", 6.8, 4.5, 5.93);
    card(s, 6.8, 5.15, 5.93, 1.75, null,
      "REA 的結果：保留「看到飛行中的垃圾、預測落點、移過去接」，看的方式和底盤換成課堂預算做得到的版本。接下來的設計和程式都由 LLM 產生。",
      { size: 15, color: NAVY });
  }

  // 2 two reports
  {
    const s = chapter(3, "兩份報告是同一台車的前後兩段", "純 LLM 這段做出能動的車；圖和程式對不上，12 月 8 日改用 MIAT 方法");
    card(s, X0, 1.75, 5.9, 3.0, "純 LLM 生成（本報告）　11/2～12/7",
      "• 和 LLM 討論產生藍圖和設計文件\n• IDEF0、GRAFCET 是 LLM 畫的草稿，是藍圖的一部分\n• LLM 依設計文件直接寫程式，沒有規定程式怎麼對應 GRAFCET\n• 人提問、選方案、焊接、上機量測、回報結果",
      { fill: CARD, border: RED, headColor: RED, size: 15 });
    card(s, 6.83, 1.75, 5.9, 3.0, "MIAT 方法加 LLM 協作（另一份）　12/8 起",
      "• 依 GRAFCET 用高階合成改寫程式：一步一個旗標、條件和動作是同名函式\n• IDEF0、GRAFCET 照程式重畫，可以逐項對照\n• 控制器先在電腦上模擬 12 個情境再上車\n• 程式也是 LLM 寫的，人逐條對照圖審查",
      { size: 15 });
    T(s, "程式都是 LLM 寫的；差別在程式是不是依規則從 GRAFCET 推出來，能不能和圖逐項對照。",
      { x: X0, y: 5.1, w: CW, h: 0.8, fontSize: 18, bold: true, color: NAVY });
  }

  // 3 method
  {
    const s = chapter(3, "純 LLM 的做法：一句話換一份完整結果", "系統怎麼切、程式怎麼寫，都由 LLM 決定；對不對看上機結果");
    steps(s, [
      ["討論產生藍圖", "「幫我根據這份清單做一份藍圖」→ 硬體、預算、架構、資料流、狀態機、FreeRTOS 任務、腳位、通訊格式、SVG 圖"],
      ["藍圖裡有草稿", "課程要求 IDEF0 和 GRAFCET，設計文件第 6 節就有 LLM 畫的草稿，和其他章節一起產生"],
      ["LLM 直接寫程式", "請 LLM 依設計文件的對應章節寫程式。設計文件只要求 G0 照作業的寫法，其他圖排到第 7 週才改"],
      ["上機結果回報", "人燒錄、上機、存序列埠輸出，交給 LLM 讀；LLM 提出原因和修改"],
    ], X0, 1.75, CW, 2.55);
    card(s, X0, 4.6, CW, 1.5, "工具",
      "Claude 網頁對話（聲全：四版藍圖、SVG 圖、Excel）；Claude Code（彥璋：設計文件、模擬、所有韌體、紀錄整理）；Arduino-ESP32、ArduinoCLI、esp32-camera；Python 模擬；OpenCV 校正鏡頭；Git、GitHub",
      { size: 14 });
  }

  // 4 timeline
  {
    const s = chapter(3, "36 天：從討論到能接罐子的車", "247 個 commit，其中 238 個掛 Co-Authored-By: Claude");
    table(s, [
      ["日期", "誰", "做了什麼", "產出"],
      ["11/2～11/5", "聲全", "網頁版 Claude 對話，34 則提問", "第 1～4 版藍圖、32 張 SVG、2 份 Excel"],
      ["11/2～11/4", "彥璋", "和 Claude 討論設計、寫模擬", "設計文件、接住率模擬、購買清單"],
      ["11/5～11/6", "兩人", "照設計文件重產第 4 版藍圖，併進設計文件；材料下單", "設計文件第 5、6 節、圖 5～8；實付 NT$4,689"],
      ["11/9～11/18", "彥璋", "請 Claude 寫測試程式，上機量測", "7 個測試程式；E01～E11"],
      ["11/18～12/1", "兩人", "焊主控板、驅動板、線束，裝車", "上機紀錄"],
      ["12/2", "彥璋", "請 Claude 寫整合程式，當天上車", "firmware/car/"],
      ["12/2～12/7", "兩人", "上車除錯、調鏡頭位置、量移動時間、試接", "E12、E13"],
    ], X0, 1.75, CW, [1.7, 1.0, 5.0, 4.43], { size: 14, rowH: 0.52 });
  }

  // 5 four blueprints
  {
    const s = chapter(3, "網頁版藍圖改了 4 版，預算從 NT$21,000 降到 4,528", "每一版都是聲全對上一版提出一個問題後，LLM 整份重寫");
    const v = [
      ["第 1 版　11/2", "NT$21,000", "樹莓派 5＋120 fps 相機、24 V 行星馬達、6S 電池、鋁擠車架"],
      ["第 2 版　11/3", "NT$5,500", "「為什麼這要這麼貴？」→ 1 片 XIAO 看球的大小估距離、3 輪全向輪"],
      ["第 3 版　11/4", "NT$5,330", "照彥璋 NT$4,700 的清單：2 片 XIAO 在桶口朝上、4 個麥克納姆輪"],
      ["第 4 版　11/5", "NT$4,528", "照彥璋的設計文件：攝影機朝丟的人、影格脈衝、射線擬合、G0～G4"],
    ];
    const cw = (CW - 3 * 0.25) / 4;
    v.forEach(([h, n, b], k) => {
      const x = X0 + k * (cw + 0.25), last = k === 3;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: cw, h: 3.6, fill: { color: CARD },
        line: { color: last ? RED : CARD, width: last ? 2 : 0.75 } });
      T(s, h, { x: x + 0.2, y: 1.95, w: cw - 0.4, h: 0.4, fontSize: 16, bold: true, color: last ? RED : INK });
      T(s, n, { x: x + 0.2, y: 2.45, w: cw - 0.4, h: 0.7, fontSize: 30, bold: true, color: NAVY });
      T(s, "新買零件", { x: x + 0.2, y: 3.15, w: cw - 0.4, h: 0.3, fontSize: 12, color: FAINT });
      T(s, b, { x: x + 0.2, y: 3.55, w: cw - 0.4, h: 1.7, fontSize: 14, color: MUTED, valign: "top" });
    });
    T(s, "紅框：第 4 版 11/6 併進設計文件，之後的程式照它寫。圖 G0、G2／G3、資料流、FreeRTOS 任務都來自這一版。",
      { x: X0, y: 5.65, w: CW, h: 0.6, fontSize: 15, color: MUTED });
  }

  // 5b soldering with the LLM
  {
    const s = chapter(3, "焊接和組裝：拍照問 LLM，一步一步焊", "11/26～11/29 聲全焊線束 R、兩塊驅動板的馬達跳線、主控的分壓線；LLM 只看得到照片，看不到實物");
    const flow = [
      ["先問進度", "請 LLM 讀實作紀錄網頁，說明焊到哪、下一步做什麼"],
      ["拍照問位置", "「W,c8 是在哪裡？」→ LLM 在人拍的照片上圈出孔位"],
      ["焊完照清單量", "LLM 列出要嗶、不能嗶的點，人用三用電表量完回報"],
      ["寫回紀錄", "LLM 更新網頁進度表，事後用 Claude Code 寫回 repo；11/30 彥璋照紀錄接手"],
    ];
    flow.forEach(([h, b], k) => {
      const y = 1.75 + k * 0.98;
      s.addShape(pres.shapes.RECTANGLE, { x: X0, y, w: 7.3, h: 0.85, fill: { color: CARD }, line: { color: CARD, width: 0.75 } });
      s.addShape(pres.shapes.OVAL, { x: X0 + 0.18, y: y + 0.17, w: 0.5, h: 0.5, fill: { color: RED }, line: { color: RED } });
      T(s, String(k + 1), { x: X0 + 0.18, y: y + 0.17, w: 0.5, h: 0.5, fontSize: 16, bold: true, color: WHITE, align: "center", valign: "middle" });
      T(s, h, { x: X0 + 0.85, y: y + 0.08, w: 2.0, h: 0.7, fontSize: 16, bold: true, valign: "middle" });
      T(s, b, { x: X0 + 2.85, y: y + 0.08, w: 4.3, h: 0.7, fontSize: 13, color: MUTED, valign: "middle" });
    });
    stat(s, X0, 5.7, 2.3, 1.3, "約 140", "則提問", null, NAVY, 26);
    stat(s, X0 + 2.5, 5.7, 2.3, 1.3, "約 40", "張照片", null, NAVY, 26);
    stat(s, X0 + 5.0, 5.7, 2.3, 1.3, "約 20", "張標註圖、接線圖", null, NAVY, 26);
    await photo(s, path.join(ROOT, "photos", "2026-11-28_driver_r_blue_wires.jpg"), 8.2, 1.75, 4.53, 4.55);
    caption(s, "LLM 在驅動板 R 的照片上標出藍線要穿的孔（11/28）", 8.2, 6.35, 4.53);
    caption(s, "左下的數字依對話紀錄估計，不是精確值", 8.2, 6.67, 4.53);
  }

  // 5c LLM mistakes while soldering
  {
    const s = chapter(3, "焊接時 LLM 出的 6 個錯，多半要人看實物才發現", "LLM 看不到實物；它給的量測方法也可能錯，安全提醒沒有變成固定的檢查清單");
    table(s, [
      ["#", "錯誤", "誰發現", "處理"],
      ["1", "教確認 TB6612 有沒有插反：模組插著量，兩個方向都會嗶", "聲全（「都會逼逼叫」）", "改成拔掉模組量"],
      ["2", "說主控 18,P 的分壓線另一端接驅動板 L 的 VM", "LLM 查設計文件", "改成開關後的分線點"],
      ["3", "電源走線圖把電池盒畫在底板中間", "聲全", "照設計文件圖 H 重畫"],
      ["4", "馬達還沒接，主控板就記成「完成」", "聲全", "改成「板上焊完」"],
      ["5", "照自己列的步驟記兩塊驅動板各 2 條黑線，實際各 1 條", "彥璋（11/30 看板子）", "更正紀錄，板外三條併接"],
      [{ text: "6", color: RED, bold: true }, { text: "只在焊 18 AWG 時提醒 VM、VCC 相鄰，量電壓時沒提醒", color: RED },
       { text: "11/30 量 VM 時冒煙，主控 3V3 短路（推測）", color: RED }, { text: "改量 18 AWG 焊點，寫進 CLAUDE.md", color: RED }],
    ], X0, 1.75, CW, [0.5, 5.6, 3.1, 2.93], { size: 13, rowH: 0.6 });
    T(s, "做得到的：在人拍的照片上直接標孔位、每一步都有量測項目、照片看不清楚就請人用電表確認；偏離設計的地方（黑線改焊右排 GND、藍線每塊板一條）當場寫進紀錄。",
      { x: X0, y: 6.1, w: CW, h: 0.8, fontSize: 14, bold: true, color: NAVY });
  }

  // 6 requirements
  {
    const s = chapter(4, "規格和驗收條件：LLM 從物理和模擬推出來", "罐子飛行約 0.75～0.95 s，扣掉延遲，剩下的時間能移多遠；每一關沒過就不往下做");
    table(s, [
      ["測試", "怎麼做", "驗收"],
      ["幀率", "240×176 量實際每秒張數", "≥ 25 fps"],
      ["延遲", "LED 測試：主控點亮 LED，量到收到 XIAO 回報", "拍下到主控收到 ≤ 60 ms"],
      ["單輪速度控制", "一顆馬達下階梯指令", "100 ms 內到目標轉速 90%"],
      ["加速度", "從靜止移動 30 cm，前進、橫移各 10 次", "每次 ≤ 0.55 s"],
      ["運動學", "前後左右、兩個斜向各走 1 m", "終點誤差 ≤ 5 cm，車頭偏 ≤ 5°"],
      ["離線預測", "錄 20 次丟擲，離線擬合", "離手 0.35 s 時誤差 ≤ 10 cm"],
      ["接球", "真的丟，記落點離原位多遠、有沒有接到", "依距離算接住率，和模擬比"],
    ], X0, 1.75, 8.1, [1.8, 3.6, 2.7], { size: 14, rowH: 0.5 });
    card(s, 9.0, 1.75, 3.73, 4.0, "模擬的接住率",
      "落點離原位\n30 cm 內：幾乎 100%\n30～40 cm：99%\n40～50 cm：85%\n\n攝影機在底板前面兩個角、399 轉馬達、紙板漏斗、樂樂棒球。這是模擬值，不是量測。",
      { size: 14 });
  }

  // 7 architecture
  {
    const s = chapter(4, "系統架構：兩片 XIAO 看，主控算落點和控制", "所有東西都在車上，有線 UART；無線偶爾延遲 50～100 ms，不用");
    await image(s, FIG("final_05_dataflow.svg"), X0, 1.6, 7.6, 5.0);
    caption(s, "第 4 版藍圖的軟體資料流", X0, 6.65, 7.6);
    table(s, [
      ["部分", "硬體"],
      ["攝影機 ×2", "XIAO ESP32S3 Sense（OV3660）"],
      ["主控", "ESP32-S3-DevKitM-1（課堂借用）"],
      ["驅動", "TB6612 ×2、JGA25-370 ×4（1:21.3）"],
      ["輪子", "80 mm 麥克納姆輪 ×4"],
      ["電源", "3S 18650 供馬達、行動電源供板子，共地"],
      ["操作", "主控開熱點，手機網頁；BOOT 鍵、RGB LED"],
    ], 8.45, 1.75, 4.28, [1.2, 3.08], { size: 13, rowH: 0.55 });
  }

  // 8 IDEF0 draft
  {
    const s = chapter(4, "IDEF0 草稿：LLM 寫的一張表，沒有畫成圖", "設計文件第 6.1 節（11/6）；只有 A2 再往下分");
    table(s, [
      ["編號", "功能", "主要輸入 → 輸出", "機構", "12/7 程式"],
      ["A1", "偵測球的位置", "影像 → 時間戳與影像座標", "2 片 XIAO", "有"],
      ["A2", "預測落點", "兩台的觀測、車子位移 → 落點與落地時間", "主控", "有"],
      ["A3", "移動到落點", "落點、編碼器 → 4 輪 PWM", "主控、馬達、驅動板", "有"],
      [{ text: "A4", color: RED }, { text: "監測桶子狀態", color: RED }, "距離、電池電壓 → 滿度、電量", "主控、VL53L0X",
       { text: "只有電池；VL53L0X 沒買", color: RED }],
      ["A5", "模式管理與人機介面", "按鍵、各部分狀態 → 模式、狀態燈、序列埠訊息", "主控", "併進 G0，另加手機網頁"],
    ], X0, 1.75, CW, [0.9, 2.2, 4.4, 2.2, 2.43], { size: 14, rowH: 0.62 });
    T(s, "A2 往下分：A21 配對時間、A22 座標轉換、A23 擬合拋物線、A24 判斷能不能出發。IDEF0 的功能沒有對到程式的函式，12/8 才照程式重畫。",
      { x: X0, y: 5.85, w: CW, h: 0.8, fontSize: 15, color: MUTED });
  }

  // 9 GRAFCET draft
  {
    const s = chapter(4, "GRAFCET 草稿：6 張圖，畫出來的有 3 張", "設計文件第 6.2 節（11/6）");
    await image(s, FIG("final_07_g2_g3.svg"), X0, 1.55, 6.3, 4.85);
    caption(s, "第 4 版藍圖的 G2 落點預測和 G3 移動控制", X0, 6.45, 6.3);
    table(s, [
      ["圖", "步驟"],
      ["G0 主控", "初始化 → 等待校正 → 待機 → 接球中 → 判斷 → 回原位；任一步可跳停止"],
      ["G1 影像偵測", "擷取 → 找色塊 → 送出觀測"],
      ["G2 落點預測", "等待觸發 → 收集觀測 → 擬合 → 發出目標 → 結束"],
      ["G3 移動控制", "待命 → 移動到目標 → 停住 → 回原位"],
      ["G4 狀態監測", "量滿度和電池，和 G3 並行"],
      ["G5 介面", "等按鍵 → 短按或長按 → 切換模式"],
    ], 7.15, 1.75, 5.58, [1.65, 3.93], { size: 13, rowH: 0.62 });
    T(s, "草稿沒寫 G2 什麼時候開始追蹤丟擲。", { x: 7.15, y: 6.25, w: 5.58, h: 0.4, fontSize: 14, bold: true, color: RED });
  }

  // 10 firmware architecture
  {
    const s = chapter(4, "韌體架構：藍圖 4 個任務，程式寫成 3 個", "藍圖寫 ESP-IDF；LLM 寫程式時用 Arduino-ESP32");
    await image(s, FIG("final_08_freertos.svg"), X0, 1.55, 7.0, 5.0);
    caption(s, "第 4 版藍圖的主控 FreeRTOS 任務", X0, 6.6, 7.0);
    table(s, [
      ["藍圖", "12/7 程式"],
      ["control_task（Core 1，1 kHz）", "控制任務（Core 1），硬體計時器每 1 ms 喚醒"],
      ["cam_rx_task、fit_task（Core 0）", "影像任務（Core 0）：收 UART、擬合"],
      ["supervisor_task（G0、G4）", "Arduino loop()：G0、手機網頁、指令"],
    ], 7.85, 1.75, 4.88, [2.3, 2.58], { size: 13, rowH: 0.8 });
    T(s, "藍圖先提醒了 FreeRTOS 預設 tick 100 Hz 做不出 1 ms，程式用了硬體計時器。",
      { x: 7.85, y: 5.25, w: 4.88, h: 0.9, fontSize: 14, color: MUTED });
  }

  // 11 programs
  {
    const s = chapter(4, "程式：測試程式一步一步長成整合程式", "全部由 Claude（Claude Code）依設計文件寫；本報告用 12/7 的版本（commit 096d969）");
    table(s, [
      ["程式", "第一次 commit", "量什麼"],
      ["fps_test", "11/10（11/9 量）", "每秒張數（E02）"],
      ["ball_detect → trash_detect", "11/10", "找罐子、送封包"],
      ["latency_test", "11/11", "拍下到主控收到（E06）"],
      ["catcher", "11/11", "落點擬合（E08、E09）"],
      ["motor_test", "11/16", "馬達和編碼器（E10）"],
      ["wheel_pid", "11/17", "單輪速度控制（E11）"],
      ["base_test", "11/18", "4 輪、麥克納姆運動學"],
      ["car", "12/2", "整合：鏡頭、落點、移動、G0、手機網頁"],
    ], X0, 1.75, 7.6, [2.9, 1.9, 2.8], { size: 14, rowH: 0.5 });
    stat(s, 8.55, 1.75, 4.18, 1.95, "1,722 行", "主控（7 個檔案）", "car.ino、drive.h、vision.h、stereo_fit.h、cameras.h、web.h、log.h");
    stat(s, 8.55, 3.95, 4.18, 1.95, "1,047 行", "XIAO（trash_detect.ino）", "拍照、影格脈衝、找罐子、送封包");
  }

  // 12 G0 code
  {
    const s = chapter(4, "G0：照步驟旗標寫，7 步有 6 步對得上", "設計文件要求「G0 照前面作業的寫法」，LLM 就照這個寫");
    code(s, "enum { X0_INIT, X1_IDLE, X2_CATCH,\n       X3_JUDGE, X4_HOME, X5_STOP, NSTEP };\nstatic bool X[NSTEP] = {true};\n\nstatic bool t12() {\n  return X[X1_IDLE] && (btnShort || reqCatch)\n         && startBlock() == \"\"; }\nstatic bool t23() {\n  return X[X2_CATCH] && throwEnded && lastThrow.fitted; }\n\n  } else if (t42()) {      // 轉換的分支裡直接做動作\n    stopDrive();\n    zeroOdometry();\n    armed = true;\n    go(X4_HOME, X2_CATCH);",
      X0, 1.75, 7.3, 4.9, 13);
    caption(s, "car.ino 節錄，中文註解是本報告加的", X0, 6.7, 7.3);
    card(s, 8.2, 1.75, 4.53, 1.45, "對得上的", "INIT、IDLE、CATCHING、JUDGE、HOMING、STOP 都有旗標，轉換寫成 t01()～t51()", { size: 14 });
    card(s, 8.2, 3.4, 4.53, 1.45, "對不上的", "沒有 WAIT_CAL；STOP 解除後回待機或直接接球，不回 INIT", { size: 14, headColor: RED });
    card(s, 8.2, 5.05, 4.53, 1.6, "混在一起的", "部分動作直接寫在轉換的分支裡（stopDrive、zeroOdometry、armed），不在步驟的動作函式", { size: 14, headColor: RED });
  }

  // 13 G2/G3 code
  {
    const s = chapter(4, "落點和移動：沒有照 GRAFCET 寫", "G2、G3 在程式裡沒有步驟，用一個布林值和幾個函式完成");
    code(s, "static void onSeen(int ci, int64_t captureUs,\n                   float u, float v) {\n  if (!inThrow) {\n    ...\n    inThrow = true;          // 一個丟擲開始\n  }\n  ...\n  fit::Result r = pf.solve();\n  if (armed && !lastIgnored) {  // 只有接球中才出發\n    setGoal(gx, gy);\n    goalFresh = true;\n  }\n}",
      X0, 1.75, 7.3, 4.2, 14);
    caption(s, "vision.h 節錄，中文註解是本報告加的", X0, 6.0, 7.3);
    card(s, 8.2, 1.75, 4.53, 2.3, "armed 只管出發，不管追蹤",
      "待機、判斷結果、回原位時，程式也在追蹤丟擲、算落點。12/7 主控記到 68 次「丟擲」，包括撿罐子、人走動。",
      { size: 14, headColor: RED });
    card(s, 8.2, 4.25, 4.53, 2.4, "G3 是移動模式",
      "drive.h 的 M_IDLE、M_MOVE 等模式，由 G0 的轉換直接設定目標和模式，沒有「待命、移動、停住」。XIAO 的 G1 是 loop() 的順序。",
      { size: 14 });
  }

  // 14 chart vs code
  {
    const s = chapter(4, "圖和程式：6 張 GRAFCET 只有 1 張照步驟寫進程式", "圖和程式各自由 LLM 產生，中間沒有規則連起來，只能讀程式判斷");
    table(s, [
      ["草稿", "12/7 程式裡", "對得上"],
      ["G0 的 7 步", "X0～X5 六個旗標，沒有 WAIT_CAL", "6／7 步"],
      ["G1 影像偵測", "loop() 的順序，沒有步驟", "只有順序"],
      ["G2 落點預測", "inThrow 和 onSeen()、endThrow()；待機時也追蹤", { text: "沒有步驟", color: RED }],
      ["G3 移動控制", "drive.h 的移動模式，G0 直接設定", { text: "沒有步驟", color: RED }],
      ["G4 狀態監測", "電池低於 9.9 V 停車；滿度沒做", "一半"],
      ["G5 介面", "BOOT 鍵併進 G0，另加手機網頁", "併進 G0"],
      ["IDEF0 A4", "沒做，VL53L0X 沒買", { text: "沒有", color: RED }],
    ], X0, 1.75, 8.6, [2.0, 4.9, 1.7], { size: 14, rowH: 0.56 });
    stat(s, 9.55, 1.75, 3.18, 2.2, "1／6", "張 GRAFCET 照步驟寫進程式", "只有 G0", RED);
    stat(s, 9.55, 4.2, 3.18, 2.2, "12/8", "才發現圖和程式對不上", "要把程式對到圖、寫報告時");
  }

  // 15 measurements
  {
    const s = chapter(5, "元件和模組：四項驗收都過關", "都是上機量測；沒有在電腦上模擬控制器");
    const st = [
      ["29.6 fps", "拍照速度", "門檻 ≥ 25 fps（E02）"],
      ["28 ms", "拍下到主控收到", "門檻 ≤ 60 ms；Δ 約 19 ms（E06）"],
      ["93 ms", "單輪 0 → 350 rpm 到 90%", "門檻 100 ms（E11）"],
      ["516～532 ms", "整車移動 30 cm", "門檻 0.55 s；前進、左移各只量 3 次（E12）"],
    ];
    const cw = (CW - 3 * 0.25) / 4;
    st.forEach(([n, l, note], k) => stat(s, X0 + k * (cw + 0.25), 1.75, cw, 2.3, n, l, note, NAVY, 28));
    table(s, [
      ["項目", "結果", "實驗"],
      ["鏡頭內參", "A fx 138.9、B fx 134.8 px，RMS 約 0.15 px", "E07"],
      ["落點擬合（模擬）", "離手 0.35 s 時中位數 7.7 cm（角度誤差 0.5°），p90 18 cm", "E08"],
      ["馬達", "每圈 936.5 個計數、空載約 400 rpm、堵轉 2.6 A", "E10"],
      ["運動學 1 m、離線預測 20 次", { text: "沒有做", color: RED }, "—"],
    ], X0, 4.35, CW, [3.2, 7.73, 1.2], { size: 14, rowH: 0.48 });
  }

  // 16 whole car
  {
    const s = chapter(5, "整機：12/7 試接 10 次接到 7 次，只確認流程能跑", "次數是人數的，丟的位置和落點距離都沒記，不當作接住率");
    const ev = [
      ["12/2", "第一次上車", "一輪 CATCHING → JUDGE → HOMING 跑得完，但車子每次往後退 60 cm：程式的鏡頭模型還是平放 0°、相距 30 cm，設計文件 11/16 已經改了"],
      ["12/3", "查鏡像、第一次試接", "兩台畫面左右鏡像，主控翻回來；鏡頭位置改用捲尺量的值。車子會朝罐子動，差一點沒接到，起步打滑"],
      ["12/7", "鎖緊輪子、試接", "前左輪鎖緊，加速度 3.0、電流上限 1.1 A；用三個手拿的罐子算鏡頭角度。丟 10 次接到 7 次（E13）"],
    ];
    ev.forEach(([d, h, b], k) => {
      const y = 1.75 + k * 1.6;
      s.addShape(pres.shapes.RECTANGLE, { x: X0, y, w: 8.4, h: 1.4, fill: { color: CARD }, line: { color: CARD } });
      T(s, d, { x: X0 + 0.2, y: y + 0.15, w: 1.0, h: 0.45, fontSize: 18, bold: true, color: RED });
      T(s, h, { x: X0 + 1.3, y: y + 0.15, w: 6.9, h: 0.45, fontSize: 16, bold: true });
      T(s, b, { x: X0 + 1.3, y: y + 0.6, w: 6.9, h: 0.75, fontSize: 13, color: MUTED, valign: "top" });
    });
    stat(s, 9.3, 1.75, 3.43, 2.1, "7／10", "12/7 晚上接到", "丟法沒固定（E13）");
    stat(s, 9.3, 4.05, 3.43, 2.1, "68 次", "主控記到的「丟擲」", "包括撿罐子、人走動", RED);
  }

  // 17 problems
  {
    const s = chapter(5, "11 個問題，6 個是圖、文件和程式之間的落差", "前 5 個出在網頁版藍圖，後 6 個出在程式和上機");
    stat(s, X0, 1.75, 2.6, 1.6, "5", "藍圖的問題", null);
    stat(s, X0, 3.55, 2.6, 1.6, "6", "圖、文件、程式的落差", null, RED);
    T(s, "藍圖：沒先問預算（第 1 版 NT$21,000）、斜向出力算錯、腳位數判斷過保守、誤判保護板接法、簡體字和錯字",
      { x: X0, y: 5.4, w: 2.6, h: 1.3, fontSize: 11, color: MUTED });
    table(s, [
      ["#", "落差", "怎麼發現"],
      ["6", "程式的鏡頭模型沒跟著設計改，車子每次退 60 cm", "12/2 上機看到"],
      ["7", "兩台畫面左右鏡像，內參也是在鏡像畫面上校正的", "12/3 用 L 指令檢查"],
      ["8", "待機、回原位時也追蹤丟擲，撿罐子被當成丟擲", "看 12/7 的紀錄"],
      ["9", "丟擲一結束就判斷結果，車子可能還在動", "12/8 對照 GRAFCET"],
      ["10", "WAIT_CAL、G4、G5、VL53L0X 都沒做，圖和程式對不上", "12/8 寫報告時"],
      ["11", "藍圖寫 ESP-IDF 和 4 個任務，程式用 Arduino 和 3 個", "寫本報告時"],
    ], 3.5, 1.75, 9.23, [0.6, 5.83, 2.8], { size: 14, rowH: 0.6 });
    T(s, "第 6、7 項上車看到現象才發現；第 8～10 項是 12/8 要把程式對到 GRAFCET 時才發現。",
      { x: 3.5, y: 6.15, w: 9.23, h: 0.5, fontSize: 14, bold: true, color: NAVY });
  }

  // 18 quantitative comparison
  {
    const s = chapter(6, "定量比較：用 AI 訂的評估參數", "請 Claude 依課程要求訂出可以從儲存庫數出來的參數；數字來自 Git 紀錄、程式和實驗紀錄");
    const R = t => ({ text: t, color: RED, bold: true }), G = t => ({ text: t, color: NAVY, bold: true });
    table(s, [
      ["評估參數", "怎麼算", "純 LLM（12/7）", "MIAT＋LLM（12/9）"],
      ["P1 圖和程式對得上", "GRAFCET 照步驟旗標寫進程式的張數", R("1／6 張"), G("4／4 張")],
      ["P2 上車前驗證", "電腦模擬控制器通過的情境數", R("0"), G("12／12")],
      ["P3 誤觸發", "主控記到的「丟擲」裡不是真的丟擲", "12/7 記到 68 次，沒對實際次數", "E14：24 次裡 14 次\nE15：14 次裡 4 次"],
      ["P4 接住", "連續丟 10 次接到幾次", "7（E13，人數的）", "7、9、9（E14～E16）"],
      ["P5 投入", "期間、commit 數", "36 天、247 個", "改寫 2 天、36 個"],
      ["P6 程式規模", "主控＋XIAO 的行數", "1,722＋1,047", "2,107＋1,252（多 21%）"],
    ], X0, 1.6, CW, [2.5, 3.93, 2.75, 2.95], { size: 14, rowH: 0.62 });
    T(s, "P3、P4：12/9 也重拍了內參、加了自動曝光，丟法沒固定，差別不能只歸給方法。P5：MIAT 版是在純 LLM 版的車和程式上改寫，不是從零開始。",
      { x: X0, y: 6.15, w: CW, h: 0.7, fontSize: 13, color: MUTED });
  }

  // 18b qualitative comparison
  {
    const s = chapter(6, "定性比較：差在程式能不能對回圖", "程式在兩種做法裡都是 LLM 寫的；差別是程式從哪裡來、怎麼檢查");
    table(s, [
      ["面向", "純 LLM", "MIAT＋LLM"],
      ["可追溯", "圖和程式各自產生，要讀程式才知道對不對", "步驟編號、條件、函式名稱一致；序列埠印出的步驟可以對回圖"],
      ["可驗證", "停止、逾時、斷線只能上車碰到才測得到", "控制器和 datapath 分開，同一份 g0.h、g2.h 接假車子先模擬"],
      ["修改", "圖沒寫清楚的地方程式自己決定（一直追蹤丟擲）", "12/9 撿罐子被當成丟擲：改 G0 步驟 5 的一條轉換，重新模擬再上車"],
      ["速度", "一句話換一份藍圖；12/2 一天寫出整合程式", "要先畫圖、照規則寫，程式多約 21%"],
      ["人的角色", "提問、選方案、上機回報", "定圖、逐條對照圖審查程式"],
    ], X0, 1.6, CW, [1.6, 5.0, 5.53], { size: 14, rowH: 0.72 });
    T(s, "純 LLM 很快做出第一版；要能檢查、能改，需要 MIAT 把圖和程式綁在一起。這是 12/8 改用 MIAT 方法的原因。",
      { x: X0, y: 6.15, w: CW, h: 0.7, fontSize: 16, bold: true, color: NAVY });
  }

  // 19 conclusion
  {
    const s = chapter(6, "結論", "純 LLM 做出了能動的車；問題是圖和程式沒有連起來，所以 12/8 改用 MIAT 方法");
    card(s, X0, 1.75, 5.9, 3.9, "做得到的地方",
      "• 一句話換一份帶圖的藍圖，改預算時硬體、數字和圖一起更新；12/2 一天寫出整合程式、當天上車\n• 規格從物理和模擬推出來，每一關有數字，上機知道要量什麼\n• 先想到相機不同步、TB6612 電流上限、LED 量曝光延遲、FreeRTOS tick\n• 測試程式一步一步長成整合程式，四項驗收都過關",
      { size: 15, headColor: NAVY });
    card(s, 6.83, 1.75, 5.9, 3.9, "問題",
      "• 圖和程式沒有連起來：6 張 GRAFCET 只有 G0 照步驟寫，落差到 12/8 才發現\n• 設計改了，程式不一定跟著改：鏡頭模型是舊的，車子每次退 60 cm\n• 圖沒寫清楚的地方，程式自己決定：一直追蹤，撿罐子也算丟擲\n• 沒有控制器模擬，停止、逾時、斷線只能上車碰到才測得到\n• 預算、丟的人的位置都是 LLM 先假設再問",
      { size: 15, headColor: RED });
    T(s, "本報告也是 LLM 寫的：內容從 Git 紀錄、設計文件、實驗紀錄和網頁版對話整理，沒有新的量測。",
      { x: X0, y: 5.95, w: CW, h: 0.5, fontSize: 14, color: MUTED });
  }

  // 20 division of work
  {
    const s = chapter(6, "分工：主控和驅動", "兩人共用 GitHub 儲存庫；設計、模擬、程式和紀錄的整理都由 Claude 產生");
    card(s, X0, 1.6, 5.9, 4.4, "主控　陳彥璋　114522125",
      "感測、運算和控制器\n• 題目；和 Claude 討論出設計文件、購買清單、接住率模擬\n• 請 Claude 寫鏡頭、找罐子、延遲、落點的測試程式和整合程式\n• 鏡頭實驗（E01～E09）、主控板焊接、整車測試",
      { size: 15, headColor: NAVY });
    card(s, 6.83, 1.6, 5.9, 4.4, "驅動　譚聲全　114527004",
      "馬達、驅動板和電源\n• 驅動程式 drive.h（跑在主控上）：編碼器測速、1 kHz 輪速 PI、麥克納姆運動學、低電壓停車；馬達和輪速實驗（E10、E11）\n• 網頁版 Claude 產生第 1～4 版藍圖（底盤、驅動、預算），審查設計（11/5）\n• 驅動板 L、R 的馬達跳線和編碼器 3V3 線、線束 R（11/26～11/29）\n• 電池保護板接法、量電池電壓的分壓線\n• 報告和投影片的後續修正：彥璋用 Claude 產生初稿，聲全陸續修正（12/11～12/20）\n• 和彥璋協作：驅動板焊接（11/18 前）、馬達線和電源（11/30）",
      { size: 15, headColor: NAVY });
    T(s, "跨部分的支援：聲全設計攝影機座；12/3 用三用電表查出鏡頭 A 的 D3 排針沒焊並焊好。",
      { x: X0, y: 6.25, w: CW, h: 0.5, fontSize: 15, color: MUTED });
  }

  // 21 attachments
  {
    const s = chapter(6, "附件：程式碼和影片", "本報告的程式是 12/7 的 commit 096d969（git checkout 096d969）");
    card(s, X0, 1.6, 5.9, 3.6, "程式碼",
      "• github.com/yenchangchen131/esp32-trash-catcher\n• 主控 firmware/car，XIAO firmware/trash_detect\n• 測試程式 fps_test、latency_test、catcher、motor_test、wheel_pid、base_test\n• 模擬 sim/",
      { size: 15 });
    card(s, 6.83, 1.6, 5.9, 3.6, "影片",
      "• 參考作品：https://www.youtube.com/watch?v=hFZ1CsQulmw\n• 參考影片截圖：0:28、0:29 舵輪，0:46、0:48 鏡頭，0:47～0:51 辨識，1:13 接住（用 Antigravity CLI 逐段看影片挑選）\n• 12/7 試接：photos/2026-12-07_catch_5989、5991、5992.mp4",
      { size: 15 });
  }

  await pres.writeFile({ fileName: OUT });
  console.log("wrote", OUT);
}

build().catch(e => { console.error(e); process.exit(1); });
