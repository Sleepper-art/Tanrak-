/* The Glass Room — Sales & Distribution Channels
   Generates a 13-slide PowerPoint deck. */

const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const Fa = require("react-icons/fa6");

// ---------------------------------------------------------------- palette
const P = {
  ink: "111820",       // midnight — dominant on dark slides
  ink2: "1B2531",      // raised panel on dark
  ink3: "2A3745",      // hairline / subtle divider on dark
  cream: "F7F4ED",     // light slide ground
  white: "FFFFFF",
  brass: "C9A227",     // the accent — brass / jazz
  brassLt: "E3C46A",
  text: "18212B",      // body on light
  muted: "6B7684",     // caption on light
  mutedD: "97A4B2",    // caption on dark
  hh: "D2662F",        // Hungry Hub
  kl: "247F7C",        // Klook
  ch: "9E3F58",        // Chope
};
const HEAD = "Cambria";
const BODY = "Tahoma";

const sh = (o = {}) =>
  Object.assign({ type: "outer", color: "6E6555", blur: 14, offset: 3, angle: 90, opacity: 0.18 }, o);

// ---------------------------------------------------------------- icons
const ICONS = {};
async function makeIcon(key, name, color, size = 256) {
  const El = Fa[name];
  if (!El) throw new Error("no icon " + name);
  let svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(El, { size, color: "#" + color })
  );
  svg = svg.replace(/currentColor/g, "#" + color);
  const buf = await sharp(Buffer.from(svg)).resize(size, size).png().toBuffer();
  ICONS[key] = "image/png;base64," + buf.toString("base64");
}

async function buildIcons() {
  const set = [
    ["glass_brass", "FaMartiniGlassCitrus", P.brass],
    ["glass_white", "FaMartiniGlassCitrus", P.white],
    ["music_brass", "FaMusic", P.brass],
    ["music_white", "FaMusic", P.white],
    ["users_white", "FaUserPlus", P.white],
    ["globe_white", "FaEarthAsia", P.white],
    ["trend_white", "FaArrowTrendUp", P.white],
    ["trend_brass", "FaArrowTrendUp", P.brass],
    ["box_white", "FaBoxOpen", P.white],
    ["plane_white", "FaPlaneDeparture", P.white],
    ["cal_white", "FaCalendarCheck", P.white],
    ["utensils_white", "FaUtensils", P.white],
    ["utensils_brass", "FaUtensils", P.brass],
    ["check_white", "FaCheck", P.white],
    ["check_ink", "FaCheck", P.ink],
    ["chair_brass", "FaChair", P.brass],
    ["wallet_brass", "FaWallet", P.brass],
    ["userplus_brass", "FaUserPlus", P.brass],
    ["quote_brass", "FaQuoteLeft", P.brass],
    ["pin_brass", "FaLocationDot", P.brass],
    ["percent_brass", "FaPercent", P.brass],
  ];
  for (const [k, n, c] of set) await makeIcon(k, n, c);
}

// ---------------------------------------------------------------- helpers
const W = 13.333, M = 0.7, CW = W - M * 2;

function T(slide, text, opts) {
  slide.addText(text, Object.assign({ isTextBox: true, margin: 0 }, opts));
}

function footer(slide, n, dark) {
  T(slide, "THE GLASS ROOM  ·  KATA BEACH, PHUKET", {
    x: M, y: 6.94, w: 6, h: 0.3, fontFace: BODY, fontSize: 8.5, charSpacing: 1.6,
    color: dark ? "5E6B79" : "9AA3AC", valign: "middle",
  });
  T(slide, String(n), {
    x: W - M - 1, y: 6.94, w: 1, h: 0.3, fontFace: BODY, fontSize: 9,
    color: dark ? "5E6B79" : "9AA3AC", align: "right", valign: "middle",
  });
}

// kicker + title block used on every content slide
function header(slide, kicker, title, opts = {}) {
  const dark = !!opts.dark;
  T(slide, kicker, {
    x: M, y: 0.44, w: CW, h: 0.26, fontFace: BODY, fontSize: 10.5, bold: true,
    charSpacing: 2.6, color: opts.kickerColor || P.brass, valign: "middle",
  });
  T(slide, title, {
    x: M, y: 0.76, w: opts.titleW || CW, h: 0.72, fontFace: HEAD, fontSize: opts.size || 36,
    bold: true, color: dark ? P.cream : P.text, valign: "middle",
  });
}

// small round icon badge
function badge(slide, x, y, dia, fill, iconKey, pad) {
  slide.addShape("ellipse", { x, y, w: dia, h: dia, fill: { color: fill }, line: { color: fill } });
  const p = pad === undefined ? dia * 0.29 : pad;
  slide.addImage({ data: ICONS[iconKey], x: x + p, y: y + p, w: dia - p * 2, h: dia - p * 2 });
}

// bullet row: small diamond marker + text
function bulletRow(slide, x, y, w, text, color, dark, size = 12.5) {
  slide.addShape("ellipse", { x: x, y: y + 0.11, w: 0.14, h: 0.14, fill: { color }, line: { color } });
  T(slide, text, {
    x: x + 0.34, y: y - 0.02, w: w - 0.34, h: 0.48, fontFace: BODY, fontSize: size,
    color: dark ? "D6DDE4" : P.text, valign: "top", lineSpacingMultiple: 1.15,
  });
}

// vertical numbered journey
function vFlow(slide, x, y, w, steps, color, dark) {
  const gap = 0.78, dia = 0.36;
  steps.forEach((s, i) => {
    const cy = y + i * gap;
    if (i < steps.length - 1) {
      slide.addShape("line", {
        x: x + dia / 2, y: cy + dia, w: 0, h: gap - dia,
        line: { color: dark ? P.ink3 : "D8D2C6", width: 1.25, dashType: "sysDot" },
      });
    }
    slide.addShape("ellipse", {
      x, y: cy, w: dia, h: dia,
      fill: { color: i === steps.length - 1 ? color : P.white },
      line: { color, width: 1.5 },
    });
    T(slide, String(i + 1), {
      x, y: cy, w: dia, h: dia, fontFace: BODY, fontSize: 11, bold: true,
      color: i === steps.length - 1 ? P.white : color, align: "center", valign: "middle",
    });
    T(slide, s, {
      x: x + dia + 0.24, y: cy - 0.06, w: w - dia - 0.24, h: 0.5, fontFace: BODY,
      fontSize: 12.5, color: dark ? "D6DDE4" : P.text, valign: "middle",
      lineSpacingMultiple: 1.1,
    });
  });
}

// horizontal chip journey
function hFlow(slide, x, y, w, h, steps, color) {
  const n = steps.length, gap = 0.3;
  const cw = (w - gap * (n - 1)) / n;
  steps.forEach((s, i) => {
    const cx = x + i * (cw + gap);
    slide.addShape("roundRect", {
      x: cx, y, w: cw, h, rectRadius: 0.1,
      fill: { color: P.white }, line: { color: "E4DED1", width: 1 }, shadow: sh({ blur: 10, offset: 2, opacity: 0.14 }),
    });
    slide.addShape("ellipse", {
      x: cx + 0.26, y: y + 0.22, w: 0.3, h: 0.3, fill: { color }, line: { color },
    });
    T(slide, String(i + 1), {
      x: cx + 0.26, y: y + 0.22, w: 0.3, h: 0.3, fontFace: BODY, fontSize: 10, bold: true,
      color: P.white, align: "center", valign: "middle",
    });
    T(slide, s, {
      x: cx + 0.26, y: y + 0.62, w: cw - 0.52, h: h - 0.8, fontFace: BODY, fontSize: 11.5,
      color: P.text, valign: "top", lineSpacingMultiple: 1.12,
    });
    if (i < n - 1) {
      slide.addShape("rightArrow", {
        x: cx + cw + 0.055, y: y + h / 2 - 0.09, w: 0.19, h: 0.18,
        fill: { color: P.brass }, line: { color: P.brass },
      });
    }
  });
}

// compact competitor reference table — one white panel, hairline-separated rows
const CT = {
  channel: [1.02, 1.24], venue: [2.32, 2.92], area: [5.24, 1.00],
  pkg: [6.24, 3.02], listed: [9.26, 1.56], net: [10.82, 1.49],
};
function compTable(slide, y, rows) {
  const rowH = 0.41, headH = 0.58;
  slide.addShape("roundRect", {
    x: M, y, w: CW, h: headH + rows.length * rowH + 0.12, rectRadius: 0.08,
    fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh({ blur: 10, offset: 2, opacity: 0.14 }),
  });
  const head = (lbl, col, align) => T(slide, lbl, {
    x: CT[col][0], y: y + 0.2, w: CT[col][1], h: 0.26, fontFace: BODY, fontSize: 8,
    bold: true, charSpacing: 1.2, color: "A6AEB6", align: align || "left", valign: "middle",
  });
  head("CHANNEL", "channel"); head("HOTEL / RESTAURANT", "venue"); head("AREA", "area");
  head("PACKAGE", "pkg"); head("LISTED PRICE", "listed"); head("PER PERSON NET", "net", "right");
  slide.addShape("line", { x: CT.channel[0], y: y + 0.52, w: 11.29, h: 0, line: { color: "E7E1D5", width: 1 } });

  rows.forEach(([col, channel, venue, area, pkg, listed, net], i) => {
    const ry = y + headH + i * rowH;
    if (i > 0) slide.addShape("line", { x: CT.channel[0], y: ry, w: 11.29, h: 0, line: { color: "F2EDE2", width: 1 } });
    slide.addShape("ellipse", {
      x: CT.channel[0], y: ry + 0.165, w: 0.11, h: 0.11, fill: { color: col }, line: { color: col },
    });
    T(slide, channel, {
      x: CT.channel[0] + 0.19, y: ry, w: CT.channel[1] - 0.19, h: rowH, fontFace: BODY,
      fontSize: 9, bold: true, color: col, valign: "middle",
    });
    T(slide, venue, {
      x: CT.venue[0], y: ry, w: CT.venue[1], h: rowH, fontFace: BODY, fontSize: 10,
      bold: true, color: P.text, valign: "middle",
    });
    T(slide, area, {
      x: CT.area[0], y: ry, w: CT.area[1], h: rowH, fontFace: BODY, fontSize: 9.5,
      color: P.muted, valign: "middle",
    });
    T(slide, pkg, {
      x: CT.pkg[0], y: ry, w: CT.pkg[1], h: rowH, fontFace: BODY, fontSize: 10,
      color: "4A5560", valign: "middle",
    });
    T(slide, listed, {
      x: CT.listed[0], y: ry, w: CT.listed[1], h: rowH, fontFace: BODY, fontSize: 10,
      color: P.muted, valign: "middle",
    });
    T(slide, net, {
      x: CT.net[0], y: ry, w: CT.net[1], h: rowH, fontFace: BODY, fontSize: 12,
      bold: true, color: P.text, align: "right", valign: "middle",
    });
  });
}

// ---------------------------------------------------------------- deck
async function build() {
  await buildIcons();
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "The Glass Room";
  pres.title = "The Glass Room — Sales & Distribution Channels";

  // ============================================================ 1. TITLE
  {
    const s = pres.addSlide();
    s.background = { color: P.ink };
    // bokeh — bar lights
    const bokeh = [
      [9.1, 0.6, 3.6, 82], [10.9, 2.6, 2.5, 88], [8.3, 3.9, 1.7, 90],
      [11.6, 5.0, 1.9, 91], [7.6, 1.9, 1.0, 86],
    ];
    bokeh.forEach(([x, y, d, tr]) =>
      s.addShape("ellipse", { x, y, w: d, h: d, fill: { color: P.brass, transparency: tr }, line: { color: P.brass, transparency: Math.min(96, tr + 6) } })
    );
    s.addImage({ data: ICONS.glass_brass, x: 9.55, y: 2.05, w: 2.5, h: 2.5, transparency: 12 });

    T(s, "KATA BEACH  ·  PHUKET", {
      x: M, y: 1.72, w: 7, h: 0.3, fontFace: BODY, fontSize: 11.5, bold: true,
      charSpacing: 3.4, color: P.brass, valign: "middle",
    });
    T(s, "The Glass Room", {
      x: M, y: 2.14, w: 8.4, h: 1.1, fontFace: HEAD, fontSize: 60, bold: true,
      color: P.cream, valign: "middle",
    });
    T(s, "Sales & Distribution Channels", {
      x: M, y: 3.26, w: 8.4, h: 0.6, fontFace: HEAD, fontSize: 27,
      color: P.brassLt, valign: "middle",
    });
    T(s, "แผนการเป็น Partner กับ Online Dining & Travel Platforms\nเพื่อเพิ่ม Customer Acquisition, Online Visibility และ Restaurant Revenue", {
      x: M, y: 4.02, w: 7.6, h: 0.9, fontFace: BODY, fontSize: 13.5,
      color: P.mutedD, valign: "top", lineSpacingMultiple: 1.35,
    });
    ["Hungry Hub", "Klook", "Chope"].forEach((n, i) => {
      const x = M + i * 1.92;
      s.addShape("roundRect", {
        x, y: 5.28, w: 1.72, h: 0.46, rectRadius: 0.06,
        fill: { color: P.ink2 }, line: { color: P.ink3, width: 1 },
      });
      T(s, n, { x, y: 5.28, w: 1.72, h: 0.46, fontFace: BODY, fontSize: 11.5, bold: true, color: P.brassLt, align: "center", valign: "middle" });
    });
    T(s, "Premium Dining  ·  Cocktail  ·  Live Jazz", {
      x: M, y: 6.6, w: 8, h: 0.32, fontFace: BODY, fontSize: 10.5, charSpacing: 2.2,
      color: "6E7B89", valign: "middle",
    });
    s.addNotes("The Glass Room — Sales & Distribution Channels. แผนการนำร้านเข้าเป็น Partner กับ Hungry Hub, Klook และ Chope เพื่อเพิ่มลูกค้าใหม่ การมองเห็นออนไลน์ และรายได้ของร้าน");
  }

  // ============================================================ 2. OBJECTIVE
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "OBJECTIVE", "Why Partner with Online Platforms");
    T(s, "การนำ The Glass Room เข้าเป็น Partner กับ Online Dining & Travel Platforms มีเป้าหมายเพื่อใช้ฐานลูกค้าของแต่ละแพลตฟอร์ม ในการดึงลูกค้าใหม่เข้ามาที่ร้าน โดยแต่ละช่องทางถูกเลือกใช้ให้เหมาะกับกลุ่มลูกค้าและวัตถุประสงค์ที่ต่างกัน", {
      x: M, y: 1.66, w: 10.6, h: 0.9, fontFace: BODY, fontSize: 13.5, color: P.muted,
      valign: "top", lineSpacingMultiple: 1.35,
    });

    const cards = [
      ["users_white", P.hh, "Customer Acquisition", "ดึงลูกค้าใหม่จากฐานผู้ใช้งานของแต่ละแพลตฟอร์ม โดยไม่ต้องพึ่ง Walk-in เพียงอย่างเดียว"],
      ["globe_white", P.kl, "Online Visibility", "เพิ่มการมองเห็นของร้านทั้งในตลาดในประเทศ และตลาดนักท่องเที่ยวต่างชาติ"],
      ["trend_white", P.ch, "Restaurant Revenue", "เพิ่ม Table Occupancy และ Average Spend ต่อลูกค้าหนึ่งคน"],
    ];
    const cw = (CW - 0.4) / 3;
    cards.forEach(([ic, col, ttl, body], i) => {
      const x = M + i * (cw + 0.2);
      s.addShape("roundRect", {
        x, y: 2.98, w: cw, h: 2.98, rectRadius: 0.08,
        fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh(),
      });
      badge(s, x + 0.45, 3.34, 0.72, col, ic);
      T(s, ttl, {
        x: x + 0.45, y: 4.22, w: cw - 0.9, h: 0.68, fontFace: HEAD, fontSize: 19, bold: true,
        color: P.text, valign: "top", lineSpacingMultiple: 1.0,
      });
      T(s, body, {
        x: x + 0.45, y: 4.94, w: cw - 0.9, h: 0.9, fontFace: BODY, fontSize: 12,
        color: P.muted, valign: "top", lineSpacingMultiple: 1.25,
      });
    });
    footer(s, 2, false);
    s.addNotes("เป้าหมายหลัก 3 ข้อ: ลูกค้าใหม่ การมองเห็นออนไลน์ และรายได้ของร้าน");
  }

  // ============================================================ 3. THREE CHANNELS
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "CHANNEL OVERVIEW", "Three Channels, Three Roles");

    const cards = [
      ["01", "Hungry Hub", P.hh, "box_white", "Package Sales", "ขาย Dining Package ผ่านแพลตฟอร์ม โดยร้านเป็นผู้กำหนดแพ็กเกจและราคา", "Set Menu & Beverage Packages"],
      ["02", "Klook", P.kl, "plane_white", "Tourist Experience", "ขาย Experience ให้นักท่องเที่ยวต่างชาติ ที่กำลังวางแผนเที่ยวภูเก็ต", "FIT Travelers · Gen Z"],
      ["03", "Chope", P.ch, "cal_white", "Reservation & Traffic", "สร้างการจองโต๊ะและ Traffic เข้าร้าน จากลูกค้าที่กำลังหาร้านอาหาร", "Table Reservation · Jazz Night"],
    ];
    const cw = (CW - 0.44) / 3;
    cards.forEach(([num, name, col, ic, role, body, best], i) => {
      const x = M + i * (cw + 0.22);
      s.addShape("roundRect", {
        x, y: 1.72, w: cw, h: 4.16, rectRadius: 0.08,
        fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh(),
      });
      badge(s, x + 0.42, 2.12, 0.66, col, ic);
      T(s, num, {
        x: x + cw - 1.1, y: 2.12, w: 0.7, h: 0.66, fontFace: HEAD, fontSize: 30, bold: true,
        color: "EDE7DA", align: "right", valign: "middle",
      });
      T(s, name, {
        x: x + 0.42, y: 3.02, w: cw - 0.84, h: 0.42, fontFace: HEAD, fontSize: 22, bold: true,
        color: P.text, valign: "middle",
      });
      T(s, role.toUpperCase(), {
        x: x + 0.42, y: 3.46, w: cw - 0.84, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
        charSpacing: 1.6, color: col, valign: "middle",
      });
      T(s, body, {
        x: x + 0.42, y: 3.86, w: cw - 0.84, h: 0.95, fontFace: BODY, fontSize: 12,
        color: P.muted, valign: "top", lineSpacingMultiple: 1.25,
      });
      s.addShape("line", { x: x + 0.42, y: 4.88, w: cw - 0.84, h: 0, line: { color: "EDE7DA", width: 1 } });
      T(s, "BEST FOR", {
        x: x + 0.42, y: 4.98, w: cw - 0.84, h: 0.24, fontFace: BODY, fontSize: 8.5, bold: true,
        charSpacing: 1.4, color: "A6AEB6", valign: "middle",
      });
      T(s, best, {
        x: x + 0.42, y: 5.22, w: cw - 0.84, h: 0.4, fontFace: BODY, fontSize: 11.5, bold: true,
        color: P.text, valign: "top", lineSpacingMultiple: 1.1,
      });
    });
    T(s, "แต่ละแพลตฟอร์มมีจุดแข็งและรูปแบบการขายที่ต่างกัน จึงใช้แต่ละช่องทางให้ตรงกับกลุ่มลูกค้าและวัตถุประสงค์ของร้านได้", {
      x: M, y: 6.12, w: CW, h: 0.4, fontFace: BODY, fontSize: 12, color: P.muted, valign: "middle",
    });
    footer(s, 3, false);
    s.addNotes("ภาพรวม 3 ช่องทาง และบทบาทที่ต่างกันของแต่ละแพลตฟอร์ม");
  }

  // ============================================================ 4. HUNGRY HUB
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "01  ·  HUNGRY HUB", "Package Sales", { kickerColor: P.hh });

    T(s, "หลักการ", {
      x: M, y: 1.62, w: 6.2, h: 0.3, fontFace: BODY, fontSize: 13, bold: true, color: P.hh, valign: "middle",
    });
    T(s, "The Glass Room สร้าง Package พิเศษสำหรับลูกค้า Hungry Hub จากนั้น Hungry Hub จะนำ Package ไปจำหน่ายผ่านแพลตฟอร์มของตนเอง และร้านจ่ายค่าคอมมิชชันตามที่ตกลงกันไว้", {
      x: M, y: 1.98, w: 6.2, h: 1.0, fontFace: BODY, fontSize: 13, color: P.muted,
      valign: "top", lineSpacingMultiple: 1.35,
    });
    T(s, "จุดเด่นสำหรับ The Glass Room", {
      x: M, y: 3.14, w: 6.2, h: 0.3, fontFace: BODY, fontSize: 13, bold: true, color: P.hh, valign: "middle",
    });
    [
      "กำหนด Package และราคาขายได้ด้วยตัวเอง",
      "เหมาะกับการขาย Set Menu และ Beverage Packages",
      "เพิ่ม Average Spend ต่อ Customer หนึ่งคน",
      "ดึงลูกค้าใหม่ โดยไม่ต้องพึ่ง Walk-in เพียงอย่างเดียว",
    ].forEach((t, i) => bulletRow(s, M, 3.58 + i * 0.62, 6.2, t, P.hh, false, 12.5));

    s.addShape("roundRect", {
      x: 7.42, y: 1.55, w: 5.21, h: 4.68, rectRadius: 0.08,
      fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh(),
    });
    T(s, "CUSTOMER JOURNEY", {
      x: 7.82, y: 1.86, w: 4.4, h: 0.3, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.8, color: "A6AEB6", valign: "middle",
    });
    vFlow(s, 7.82, 2.36, 4.4, [
      "Hungry Hub Platform",
      "Customer Booking",
      "Customer visits The Glass Room",
      "Restaurant provides Package",
      "Platform receives agreed commission",
    ], P.hh, false);
    footer(s, 4, false);
    s.addNotes("Hungry Hub = ช่องทางขายแพ็กเกจ ร้านกำหนดแพ็กเกจและราคาเอง");
  }

  // ============================================================ 5. KLOOK
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "02  ·  KLOOK", "Tourist Experience", { kickerColor: P.kl });

    T(s, "Klook เป็นแพลตฟอร์มด้านการท่องเที่ยวและการจอง Activities, Attractions และ Travel Experiences มีฐานผู้ใช้งานจำนวนมากในตลาดเอเชียแปซิฟิก และมีลูกค้าหลักเป็นกลุ่มนักท่องเที่ยวอิสระ", {
      x: M, y: 1.62, w: 6.5, h: 1.1, fontFace: BODY, fontSize: 13, color: P.muted,
      valign: "top", lineSpacingMultiple: 1.35,
    });
    [
      ["APAC User Base", "ฐานผู้ใช้งานขนาดใหญ่ในเอเชีย"],
      ["FIT Travelers", "นักท่องเที่ยวอิสระที่วางแผนเที่ยวเอง"],
      ["Millennials & Gen Z", "ซื้อประสบการณ์มากกว่าซื้ออาหาร"],
    ].forEach(([t, d], i) => {
      const y = 1.6 + i * 0.58;
      s.addShape("roundRect", {
        x: 7.42, y, w: 5.21, h: 0.5, rectRadius: 0.06,
        fill: { color: P.white }, line: { color: "E7E1D5", width: 1 },
      });
      T(s, [
        { text: t + "   ", options: { bold: true, color: P.kl, fontSize: 11.5 } },
        { text: d, options: { color: P.muted, fontSize: 10.5 } },
      ], { x: 7.72, y, w: 4.7, h: 0.5, fontFace: BODY, valign: "middle" });
    });

    s.addShape("roundRect", {
      x: M, y: 3.42, w: CW, h: 0.9, rectRadius: 0.08,
      fill: { color: "E6EFEE" }, line: { color: "CFE0DE", width: 1 },
    });
    s.addImage({ data: ICONS.quote_brass, x: 1.02, y: 3.7, w: 0.3, h: 0.3 });
    T(s, "Klook ไม่ควรถูกมองเป็นเพียงช่องทางขายอาหาร แต่ควรมองว่าเป็นช่องทางในการขาย Tourist Experience", {
      x: 1.62, y: 3.42, w: CW - 1.2, h: 0.9, fontFace: BODY, fontSize: 14.5, bold: true,
      color: "13403F", valign: "middle",
    });

    T(s, "CUSTOMER JOURNEY", {
      x: M, y: 4.58, w: 6, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.8, color: "A6AEB6", valign: "middle",
    });
    hFlow(s, M, 4.9, CW, 1.32, [
      "นักท่องเที่ยววางแผนเดินทาง",
      "เข้า Klook",
      "ค้นหา Experiences ใน Phuket",
      "พบ The Glass Room",
      "ซื้อ Package และเข้ามาใช้บริการ",
    ], P.kl);
    footer(s, 5, false);
    s.addNotes("Klook = ช่องทางขาย Tourist Experience ให้นักท่องเที่ยวต่างชาติ ไม่ใช่แค่ขายอาหาร");
  }

  // ============================================================ 6. KLOOK POSITIONING
  {
    const s = pres.addSlide();
    s.background = { color: P.ink };
    header(s, "02  ·  KLOOK  —  POSITIONING", "From a “Dinner Set” to a Phuket Experience", { dark: true, size: 33 });

    // before
    s.addShape("roundRect", {
      x: M, y: 1.78, w: 5.6, h: 0.92, rectRadius: 0.08,
      fill: { color: P.ink2 }, line: { color: P.ink3, width: 1 },
    });
    T(s, "INSTEAD OF SELLING", {
      x: 1.02, y: 1.9, w: 4.9, h: 0.26, fontFace: BODY, fontSize: 9, bold: true,
      charSpacing: 1.6, color: "6E7B89", valign: "middle",
    });
    T(s, "Dinner Set", {
      x: 1.02, y: 2.16, w: 4.9, h: 0.42, fontFace: HEAD, fontSize: 21, color: "8A97A5", valign: "middle",
    });
    s.addShape("downArrow", {
      x: 3.32, y: 2.84, w: 0.36, h: 0.42, fill: { color: P.brass }, line: { color: P.brass },
    });

    T(s, "SELL AN EXPERIENCE", {
      x: M, y: 3.42, w: 5.6, h: 0.26, fontFace: BODY, fontSize: 9, bold: true,
      charSpacing: 1.6, color: P.brass, valign: "middle",
    });
    [["music_white", "Phuket Jazz Dining Experience"], ["glass_white", "Cocktail & Jazz Experience at Kata Beach"]]
      .forEach(([ic, t], i) => {
        const y = 3.76 + i * 1.06;
        s.addShape("roundRect", {
          x: M, y, w: 5.6, h: 0.9, rectRadius: 0.08,
          fill: { color: P.ink2 }, line: { color: P.brass, width: 1.25 },
        });
        badge(s, M + 0.3, y + 0.21, 0.48, "3A3220", ic, 0.15);
        T(s, t, {
          x: M + 0.96, y, w: 4.4, h: 0.9, fontFace: HEAD, fontSize: 17.5, bold: true,
          color: P.cream, valign: "middle",
        });
      });
    T(s, "ทำให้ The Glass Room กลายเป็นส่วนหนึ่งของ Phuket Travel Experience", {
      x: M, y: 6.02, w: 5.9, h: 0.4, fontFace: BODY, fontSize: 11.5,
      color: P.mutedD, valign: "middle",
    });

    // benefits
    s.addShape("roundRect", {
      x: 7.0, y: 1.78, w: 5.63, h: 4.18, rectRadius: 0.08,
      fill: { color: P.ink2 }, line: { color: P.ink3, width: 1 },
    });
    T(s, "จุดเด่นสำหรับ The Glass Room", {
      x: 7.42, y: 2.02, w: 4.9, h: 0.34, fontFace: BODY, fontSize: 13, bold: true,
      color: P.brass, valign: "middle",
    });
    [
      "เข้าถึง International Tourists โดยตรง",
      "เพิ่ม Online Exposure ในตลาดต่างประเทศ",
      "เหมาะกับการขาย Dining Experience",
      "สร้าง Package ที่มีมูลค่าสูงกว่าการขายอาหารทั่วไป",
      "ใช้ Live Jazz และ Cocktail Culture เป็นจุดขายที่แตกต่าง",
    ].forEach((t, i) => bulletRow(s, 7.42, 2.56 + i * 0.66, 4.8, t, P.brass, true, 12.5));
    footer(s, 6, true);
    s.addNotes("ขายเป็น Experience ไม่ใช่เซ็ตอาหาร — ทำให้ราคาขายสูงขึ้นและแตกต่างจากร้านทั่วไป");
  }

  // ============================================================ 7. CHOPE
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "03  ·  CHOPE", "Reservation & Traffic Generation", { kickerColor: P.ch });

    hFlow(s, M, 1.66, CW, 1.28, [
      "ลูกค้าค้นหาร้านอาหาร",
      "พบ The Glass Room",
      "ดูรูปภาพ รีวิว และ Promotion",
      "จองโต๊ะผ่าน Chope",
      "เข้ามาใช้บริการที่ร้าน",
    ], P.ch);

    T(s, "จุดเด่นสำหรับ The Glass Room", {
      x: M, y: 3.28, w: 6.3, h: 0.3, fontFace: BODY, fontSize: 13, bold: true, color: P.ch, valign: "middle",
    });
    [
      "เพิ่มจำนวน Table Reservations",
      "เข้าถึงลูกค้าที่กำลังมองหาร้านอาหาร",
      "ช่วยสร้าง Online Visibility ให้ร้าน",
      "เหมาะกับการโปรโมต Live Jazz Night",
      "ใช้ Promotion เพิ่ม Occupancy ในช่วงที่ต้องการ",
    ].forEach((t, i) => bulletRow(s, M, 3.72 + i * 0.58, 6.3, t, P.ch, false, 12.5));

    s.addShape("roundRect", {
      x: 7.42, y: 3.24, w: 5.21, h: 3.2, rectRadius: 0.08,
      fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh(),
    });
    badge(s, 7.82, 3.56, 0.62, P.ch, "cal_white");
    T(s, "Reservation & Customer Acquisition Channel", {
      x: 7.82, y: 4.36, w: 4.4, h: 0.8, fontFace: HEAD, fontSize: 19, bold: true,
      color: P.text, valign: "top", lineSpacingMultiple: 1.05,
    });
    T(s, "Chope เหมาะกับการทำหน้าที่สร้างการจองและดึงลูกค้าเข้าร้าน มากกว่าการขาย Package เพียงอย่างเดียว", {
      x: 7.82, y: 5.24, w: 4.4, h: 0.9, fontFace: BODY, fontSize: 12,
      color: P.muted, valign: "top", lineSpacingMultiple: 1.3,
    });
    footer(s, 7, false);
    s.addNotes("Chope = ช่องทางจองโต๊ะและสร้าง Traffic เหมาะกับการโปรโมต Live Jazz Night");
  }

  // ============================================================ 8. DIVIDER
  {
    const s = pres.addSlide();
    s.background = { color: P.ink };
    [[9.4, 1.0, 3.1, 84], [11.2, 3.5, 2.2, 89], [8.6, 4.4, 1.5, 90]].forEach(([x, y, d, tr]) =>
      s.addShape("ellipse", { x, y, w: d, h: d, fill: { color: P.brass, transparency: tr }, line: { color: P.brass, transparency: 95 } })
    );
    s.addImage({ data: ICONS.utensils_brass, x: 9.3, y: 2.5, w: 1.1, h: 1.1, transparency: 45 });
    s.addImage({ data: ICONS.glass_brass, x: 10.95, y: 2.5, w: 1.1, h: 1.1, transparency: 22 });

    T(s, "PART TWO", {
      x: M, y: 2.5, w: 7, h: 0.3, fontFace: BODY, fontSize: 11.5, bold: true,
      charSpacing: 3.4, color: P.brass, valign: "middle",
    });
    T(s, "Proposed Packages", {
      x: M, y: 2.9, w: 8, h: 0.95, fontFace: HEAD, fontSize: 46, bold: true, color: P.cream, valign: "middle",
    });
    T(s, "Product หลัก 2 รูปแบบ ที่นำไปปรับใช้ได้กับทุกแพลตฟอร์ม", {
      x: M, y: 3.94, w: 8, h: 0.4, fontFace: BODY, fontSize: 14, color: P.mutedD, valign: "middle",
    });
    T(s, "Jazz Dining Experience  ·  1,090 THB        Cocktail Experience  ·  999 THB", {
      x: M, y: 4.62, w: 8.4, h: 0.36, fontFace: BODY, fontSize: 11.5, bold: true,
      charSpacing: 0.8, color: P.brassLt, valign: "middle",
    });
    footer(s, 8, true);
    s.addNotes("แพ็กเกจหลัก 2 แบบ ใช้ได้กับทั้ง 3 แพลตฟอร์ม");
  }

  // ======================================================= 9 & 10. PACKAGES
  const packages = [
    {
      n: 9, side: "left", icon: "music_white", accent: P.brass,
      name: "Jazz Dining\nExperience", price: "1,090", tag: "THB NET  /  PERSON",
      includes: ["Starter", "Main Course", "Dessert", "Welcome Cocktail หรือ House Wine", "Live Jazz Performance"],
      positioning: "A complete dining & entertainment experience at The Glass Room, Kata Beach.",
      ideal: "Couples  ·  Hotel Guests  ·  International Tourists  ·  Dinner + Entertainment",
      notes: "แพ็กเกจอาหารเต็มรูปแบบ พร้อมเครื่องดื่มต้อนรับและดนตรีแจ๊สสด",
    },
    {
      n: 10, side: "right", icon: "glass_white", accent: P.brass,
      name: "Cocktail\nExperience", price: "999", tag: "THB NET  /  PERSON",
      includes: ["3 Selected Signature Cocktails", "Bar Snack / Sharing Plate", "Live Jazz Performance"],
      positioning: "A curated cocktail experience accompanied by live Jazz at The Glass Room.",
      ideal: "Couples  ·  Cocktail Lovers  ·  Young International Travelers  ·  Nightlife",
      notes: "แพ็กเกจค็อกเทล 3 แก้ว พร้อมของทานเล่นและดนตรีแจ๊สสด",
    },
  ];
  packages.forEach((pk) => {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    const panelX = pk.side === "left" ? M : W - M - 4.7;
    const colX = pk.side === "left" ? 5.85 : M;
    const colW = CW - 4.7 - 0.45;

    header(s, pk.n === 9 ? "PACKAGE 01" : "PACKAGE 02",
      pk.n === 9 ? "Jazz Dining Experience" : "Cocktail Experience");

    // price panel
    s.addShape("roundRect", {
      x: panelX, y: 1.5, w: 4.7, h: 4.9, rectRadius: 0.1,
      fill: { color: P.ink }, line: { color: P.ink }, shadow: sh({ color: "3A3428", opacity: 0.3, blur: 18, offset: 4 }),
    });
    s.addShape("ellipse", {
      x: panelX + 2.72, y: 1.98, w: 1.42, h: 1.42,
      fill: { color: P.ink }, line: { color: P.brass, width: 1, transparency: 62 },
    });
    badge(s, panelX + 0.5, 1.95, 0.78, "3A3220", pk.icon, 0.24);
    T(s, pk.name, {
      x: panelX + 0.5, y: 2.95, w: 3.7, h: 0.95, fontFace: HEAD, fontSize: 25, bold: true,
      color: P.cream, valign: "top", lineSpacingMultiple: 1.02,
    });
    T(s, pk.price, {
      x: panelX + 0.5, y: 4.0, w: 3.7, h: 1.0, fontFace: HEAD, fontSize: 62, bold: true,
      color: P.brass, valign: "middle",
    });
    T(s, pk.tag, {
      x: panelX + 0.5, y: 5.05, w: 3.7, h: 0.3, fontFace: BODY, fontSize: 10.5, bold: true,
      charSpacing: 2.2, color: P.mutedD, valign: "middle",
    });
    T(s, "Live Jazz Performance included", {
      x: panelX + 0.5, y: 5.68, w: 3.7, h: 0.32, fontFace: BODY, fontSize: 11, italic: true,
      color: P.brassLt, valign: "middle",
    });

    // details — shorter lists start lower so the column stays optically centred
    const yTop = pk.includes.length >= 5 ? 1.92 : 2.42;
    T(s, "INCLUDES", {
      x: colX, y: yTop - 0.37, w: colW, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.8, color: "A6AEB6", valign: "middle",
    });
    pk.includes.forEach((t, i) => {
      const y = yTop + i * 0.55;
      s.addShape("ellipse", { x: colX, y: y + 0.05, w: 0.3, h: 0.3, fill: { color: P.brass }, line: { color: P.brass } });
      s.addImage({ data: ICONS.check_white, x: colX + 0.085, y: y + 0.135, w: 0.13, h: 0.13 });
      T(s, t, {
        x: colX + 0.48, y, w: colW - 0.48, h: 0.4, fontFace: BODY, fontSize: 13.5,
        color: P.text, valign: "middle",
      });
    });
    const yPos = yTop + pk.includes.length * 0.55 + 0.16;
    T(s, "POSITIONING", {
      x: colX, y: yPos, w: colW, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.8, color: "A6AEB6", valign: "middle",
    });
    T(s, pk.positioning, {
      x: colX, y: yPos + 0.32, w: colW, h: 0.7, fontFace: HEAD, fontSize: 16.5, italic: true,
      color: P.text, valign: "top", lineSpacingMultiple: 1.15,
    });
    T(s, "IDEAL FOR", {
      x: colX, y: yPos + 1.08, w: colW, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.8, color: "A6AEB6", valign: "middle",
    });
    T(s, pk.ideal, {
      x: colX, y: yPos + 1.38, w: colW, h: 0.6, fontFace: BODY, fontSize: 12,
      color: P.muted, valign: "top", lineSpacingMultiple: 1.25,
    });
    footer(s, pk.n, false);
    s.addNotes(pk.notes);
  });

  // ============================================================ 11. MATRIX
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "DISTRIBUTION STRATEGY", "Recommended Product per Platform");

    const c1 = M + 0.4, c2 = 5.05, c3 = 8.35;
    T(s, "PLATFORM", { x: c1, y: 1.72, w: 3.4, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true, charSpacing: 1.6, color: "A6AEB6", valign: "middle" });
    T(s, "MAIN FUNCTION", { x: c2, y: 1.72, w: 3.1, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true, charSpacing: 1.6, color: "A6AEB6", valign: "middle" });
    T(s, "RECOMMENDED PRODUCT", { x: c3, y: 1.72, w: 4.0, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true, charSpacing: 1.6, color: "A6AEB6", valign: "middle" });

    [
      ["Hungry Hub", P.hh, "box_white", "Package Sales", "Jazz Dining / Cocktail Package", "ร้านกำหนดแพ็กเกจและราคาขายเอง"],
      ["Klook", P.kl, "plane_white", "Tourist Experience", "Jazz Dining / Cocktail Experience", "ขายเป็นประสบการณ์ท่องเที่ยวในภูเก็ต"],
      ["Chope", P.ch, "cal_white", "Reservation & Acquisition", "Table Reservation + Jazz Promotion", "เน้นจองโต๊ะและเพิ่ม Occupancy"],
    ].forEach(([name, col, ic, fn, product, note], i) => {
      const y = 2.12 + i * 1.24;
      s.addShape("roundRect", {
        x: M, y, w: CW, h: 1.08, rectRadius: 0.08,
        fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh({ blur: 10, offset: 2, opacity: 0.14 }),
      });
      badge(s, c1, y + 0.28, 0.52, col, ic);
      T(s, name, {
        x: c1 + 0.72, y, w: 2.6, h: 1.08, fontFace: HEAD, fontSize: 19, bold: true, color: P.text, valign: "middle",
      });
      T(s, fn, {
        x: c2, y, w: 3.1, h: 1.08, fontFace: BODY, fontSize: 12.5, bold: true, color: col, valign: "middle",
      });
      T(s, [
        { text: product + "\n", options: { fontSize: 13, color: P.text, bold: true } },
        { text: note, options: { fontSize: 11, color: P.muted } },
      ], { x: c3, y, w: 4.1, h: 1.08, fontFace: BODY, valign: "middle", lineSpacingMultiple: 1.3 });
    });

    T(s, "ทั้ง 3 แพลตฟอร์มขายสินค้าคนละแบบ จึงไม่แย่งลูกค้ากันเอง และช่วยกันเติม Occupancy ในช่วงเวลาที่ต่างกัน", {
      x: M, y: 6.0, w: CW, h: 0.42, fontFace: BODY, fontSize: 12.5, color: P.muted, valign: "middle",
    });
    footer(s, 11, false);
    s.addNotes("ตารางสรุปว่าแต่ละแพลตฟอร์มควรขายอะไร");
  }

  // ============================================ 12. COMPETITOR REFERENCE (1)
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "MARKET REFERENCE  ·  HUNGRY HUB & KLOOK", "Competitor Packages");
    compTable(s, 1.58, [
      [P.hh, "Hungry Hub", "Prego Kata — OZO Phuket", "Kata", "Lunch Set for 2 (Party Pack) — 4 dishes", "฿1,350 / pack", "฿675"],
      [P.hh, "Hungry Hub", "Portosino", "Phuket", "Premium Package — unlimited food", "฿799 NET", "฿799"],
      [P.hh, "Hungry Hub", "Sears & Co. — Four Points Sheraton", "Patong", "All-you-can-eat BBQ & grill", "from ฿626 NET", "฿626"],
      [P.hh, "Hungry Hub", "Sand Box Beachfront Bar & Eatery", "Phuket", "Beachfront dining package", "from ฿530", "฿530"],
      [P.hh, "Hungry Hub", "MB All Seafood", "Phuket", "Seafood package", "from ฿463", "฿463"],
      [P.hh, "Hungry Hub", "The Beach Phuket", "Kata", "Beachfront seafood & cocktails", "not published", "—"],
      [P.kl, "Klook", "Bubbles — Grand Mercure Patong", "Patong", "Seafood Night Buffet (Monday)", "฿890 NET", "฿890"],
      [P.kl, "Klook", "Bubbles — Grand Mercure Patong", "Patong", "Grand Seafood Buffet + soft drinks", "฿1,390 NET", "฿1,390"],
      [P.kl, "Klook", "Blue Elephant", "Phuket Town", "Set Menu with Reservation", "฿1,850–2,600++", "฿2,177–3,060"],
      [P.kl, "Klook", "Sears & Co. — Four Points Sheraton", "Patong", "Breakfast buffet + AYCE BBQ deal", "฿695 adult", "฿695"],
    ]);
    T(s, "All prices normalised to per person NET.  ++ prices converted at ×1.177 (10% service charge + 7% VAT).", {
      x: M, y: 6.46, w: CW, h: 0.26, fontFace: BODY, fontSize: 9.5, color: "A6AEB6", valign: "middle",
    });
    footer(s, 12, false);
    s.addNotes("Hungry Hub sits at 463-799 per person. Klook runs higher, 695-3,060, because its inventory is hotel buffets and fine-dining sets rather than independent restaurant packages.");
  }

  // ============================================ 13. COMPETITOR REFERENCE (2)
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "MARKET REFERENCE  ·  CHOPE", "Venues & Channel Price Bands");
    compTable(s, 1.52, [
      [P.ch, "Chope", "COAST Beach Club — Centara Grand", "Karon", "All-you-can-eat — food only", "฿1,590++", "฿1,871"],
      [P.ch, "Chope", "COAST Beach Club — Centara Grand", "Karon", "All-you-can-eat + free-flow alcohol", "฿2,880++", "฿3,390"],
      [P.ch, "Chope", "Kata Rocks Clubhouse", "Kata", "À la carte + Chope deals (no package)", "฿1,195–2,990++", "฿1,407–3,519"],
      [P.ch, "Chope", "En Vogue · The Tavern · Cappadocia", "Kata / Karon", "Reservation + deals only", "not published", "—"],
    ]);

    // ---- price band chart
    T(s, "PRICE BANDS — PER PERSON NET", {
      x: M, y: 4.24, w: 5.0, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.8, color: "A6AEB6", valign: "middle",
    });
    T(s, "The three channels do not compete for the same booking.", {
      x: 6.6, y: 4.24, w: 6.03, h: 0.28, fontFace: BODY, fontSize: 11, italic: true,
      color: P.muted, align: "right", valign: "middle",
    });

    const AX0 = 2.02, AX1 = 12.5, VMAX = 3500;
    const xOf = (v) => AX0 + (v / VMAX) * (AX1 - AX0);
    [1000, 2000, 3000].forEach((v) => {
      s.addShape("line", { x: xOf(v), y: 4.58, w: 0, h: 1.68, line: { color: "EAE4D7", width: 1 } });
    });
    s.addShape("line", { x: AX0, y: 6.26, w: AX1 - AX0, h: 0, line: { color: "D8D2C6", width: 1 } });
    [[0, "฿0"], [1000, "฿1,000"], [2000, "฿2,000"], [3000, "฿3,000"]].forEach(([v, lbl]) => {
      T(s, lbl, {
        x: xOf(v) - 0.4, y: 6.3, w: 0.8, h: 0.24, fontFace: BODY, fontSize: 8.5,
        color: "A6AEB6", align: "center", valign: "middle",
      });
    });

    [
      ["Hungry Hub", P.hh, 463, 799, 630],
      ["Klook", P.kl, 695, 3060, 1390],
      ["Chope", P.ch, 1407, 3390, 1871],
    ].forEach(([name, col, lo, hi, med], i) => {
      const y = 4.66 + i * 0.60;
      T(s, [
        { text: name + "\n", options: { fontSize: 10.5, bold: true, color: P.text } },
        { text: "฿" + lo.toLocaleString() + "–" + hi.toLocaleString(), options: { fontSize: 8.5, color: P.muted } },
      ], { x: M, y: y - 0.04, w: 1.25, h: 0.42, fontFace: BODY, valign: "middle", lineSpacingMultiple: 1.15 });
      s.addShape("roundRect", {
        x: xOf(lo), y, w: xOf(hi) - xOf(lo), h: 0.34, rectRadius: 0.05,
        fill: { color: col }, line: { color: col },
      });
      s.addShape("line", {
        x: xOf(med), y: y + 0.04, w: 0, h: 0.26, line: { color: P.white, width: 2 },
      });
      T(s, "฿" + med.toLocaleString(), {
        x: xOf(med) + 0.07, y, w: 0.9, h: 0.34, fontFace: BODY, fontSize: 8.5, bold: true,
        color: P.white, valign: "middle",
      });
    });
    T(s, "White marker = channel median", {
      x: M, y: 6.56, w: 5, h: 0.24, fontFace: BODY, fontSize: 8.5, color: "A6AEB6", valign: "middle",
    });
    footer(s, 13, false);
    s.addNotes("Chope carries no package mechanic — it lists premium venues for reservation only. The band chart shows the three channels occupying separate price tiers, so one venue can list on all three without price conflict.");
  }

  // ============================================ 14. PREGO KATA TEARDOWN
  {
    const s = pres.addSlide();
    s.background = { color: P.ink };
    header(s, "CLOSEST DIRECT COMPARISON", "Inside the Leading Kata Package", { dark: true });

    s.addShape("roundRect", {
      x: M, y: 1.6, w: 4.85, h: 4.72, rectRadius: 0.1,
      fill: { color: P.ink2 }, line: { color: P.ink3, width: 1 },
    });
    T(s, "HUNGRY HUB  ·  KATA BEACH", {
      x: 1.08, y: 1.9, w: 4.1, h: 0.26, fontFace: BODY, fontSize: 9, bold: true,
      charSpacing: 1.6, color: P.hh, valign: "middle",
    });
    T(s, "Prego Kata", {
      x: 1.08, y: 2.2, w: 4.1, h: 0.5, fontFace: HEAD, fontSize: 28, bold: true,
      color: P.cream, valign: "middle",
    });
    T(s, "OZO Phuket  ·  Italian  ·  Google 4.6", {
      x: 1.08, y: 2.72, w: 4.1, h: 0.3, fontFace: BODY, fontSize: 11, color: P.mutedD, valign: "middle",
    });
    T(s, "฿1,350", {
      x: 1.08, y: 3.24, w: 4.1, h: 0.86, fontFace: HEAD, fontSize: 50, bold: true,
      color: P.brass, valign: "middle",
    });
    T(s, "NET / PACK  (1–2 PEOPLE)", {
      x: 1.08, y: 4.14, w: 4.1, h: 0.28, fontFace: BODY, fontSize: 10, bold: true,
      charSpacing: 1.8, color: P.mutedD, valign: "middle",
    });
    T(s, [
      { text: "was ฿1,954", options: { strike: true, color: "7C8894", fontSize: 12 } },
      { text: "     −31%", options: { color: P.brassLt, fontSize: 12, bold: true } },
    ], { x: 1.08, y: 4.54, w: 4.1, h: 0.3, fontFace: BODY, valign: "middle" });
    s.addShape("line", { x: 1.08, y: 5.02, w: 3.9, h: 0, line: { color: P.ink3, width: 1 } });
    T(s, "= ฿675 per person", {
      x: 1.08, y: 5.14, w: 4.1, h: 0.38, fontFace: HEAD, fontSize: 20, bold: true,
      color: P.cream, valign: "middle",
    });
    T(s, "4 dishes plus 1 water per person.\nNo alcoholic drink included.", {
      x: 1.08, y: 5.58, w: 4.1, h: 0.6, fontFace: BODY, fontSize: 11,
      color: P.mutedD, valign: "top", lineSpacingMultiple: 1.3,
    });

    T(s, "HOW THE PACKAGE IS BUILT", {
      x: 6.0, y: 1.66, w: 6.63, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.8, color: P.brass, valign: "middle",
    });
    [
      "Priced per pack for 2 people — not per person",
      "Strike-through value engineered exactly: 577×2 + 400×2 = ฿1,954",
      "31% discount depth — ฿337 effective per dish against ฿488 list",
      "Choose-your-own: 2 items from Group C + 2 items from Group D",
      "44% price gap between the two groups (฿577 vs ฿400)",
      "Water only — alcohol is not part of the package",
      "Platform-exclusive badge, 14-month validity window",
      "Every dish photo is AI-generated — no real photography supplied",
    ].forEach((t, i) => bulletRow(s, 6.0, 2.06 + i * 0.55, 6.63, t, P.brass, true, 12));
    footer(s, 14, true);
    s.addNotes("Prego Kata is the one competitor package captured from the live platform page. It is also the fairest comparison: hotel restaurant, Kata Beach, Google 4.6, walking distance.");
  }

  // ============================================ 15. MARKET STRUCTURE
  {
    const s = pres.addSlide();
    s.background = { color: P.cream };
    header(s, "MARKET STRUCTURE", "Four Findings from the Competitive Set");

    const fw = 3.41, fh = 2.42;
    [
      ["utensils_brass", "Food volume is the product", "Every package is a buffet, AYCE or multi-dish set. None sells entertainment."],
      ["glass_brass", "Alcohol is the upsell tier", "Free-flow drinks cost 81% more at COAST — ฿1,590 against ฿2,880 before tax."],
      ["percent_brass", "NET vs ++ distorts the shelf", "A ++ price reads about 18% cheaper on the listing than the guest pays."],
      ["pin_brass", "Kata is under-supplied", "Klook carries no Kata dining inventory. Patong is the only contested area."],
    ].forEach(([ic, ttl, body], i) => {
      const x = M + (i % 2) * (fw + 0.18);
      const y = 1.58 + Math.floor(i / 2) * (fh + 0.14);
      s.addShape("roundRect", {
        x, y, w: fw, h: fh, rectRadius: 0.08,
        fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh({ blur: 10, offset: 2, opacity: 0.14 }),
      });
      badge(s, x + 0.36, y + 0.28, 0.6, P.ink, ic, 0.17);
      T(s, ttl, {
        x: x + 0.36, y: y + 0.98, w: fw - 0.72, h: 0.52, fontFace: HEAD, fontSize: 16, bold: true,
        color: P.text, valign: "top", lineSpacingMultiple: 1.02,
      });
      T(s, body, {
        x: x + 0.36, y: y + 1.54, w: fw - 0.72, h: 0.76, fontFace: BODY, fontSize: 10.5,
        color: P.muted, valign: "top", lineSpacingMultiple: 1.2,
      });
    });

    s.addShape("roundRect", {
      x: 7.95, y: 1.62, w: 4.68, h: 4.8, rectRadius: 0.08,
      fill: { color: P.white }, line: { color: "E7E1D5", width: 1 }, shadow: sh({ blur: 10, offset: 2, opacity: 0.14 }),
    });
    T(s, "CHANNEL COVERAGE BY AREA", {
      x: 8.29, y: 1.9, w: 4.0, h: 0.28, fontFace: BODY, fontSize: 9.5, bold: true,
      charSpacing: 1.6, color: "A6AEB6", valign: "middle",
    });
    T(s, "Venues found per area, by channel", {
      x: 8.29, y: 2.18, w: 4.0, h: 0.26, fontFace: BODY, fontSize: 10, color: P.muted, valign: "middle",
    });
    const cA = 8.29, cH = 9.69, cK = 10.55, cC = 11.41, cwN = 0.86;
    [["HUNGRY HUB", cH], ["KLOOK", cK], ["CHOPE", cC]].forEach(([lbl, cx]) => {
      T(s, lbl, {
        x: cx, y: 2.6, w: cwN, h: 0.26, fontFace: BODY, fontSize: 7.5, bold: true,
        charSpacing: 0.6, color: "A6AEB6", align: "center", valign: "middle",
      });
    });
    s.addShape("line", { x: cA, y: 2.92, w: 4.0, h: 0, line: { color: "EDE7DA", width: 1 } });
    [
      ["Kata", "2", "0", "2"],
      ["Karon", "—", "—", "3"],
      ["Patong", "2", "2", "—"],
      ["Phuket Town", "—", "1", "—"],
    ].forEach(([area, a, b, c], i) => {
      const y = 3.04 + i * 0.58;
      if (i > 0) s.addShape("line", { x: cA, y: y - 0.06, w: 4.0, h: 0, line: { color: "F2EDE2", width: 1 } });
      T(s, area, {
        x: cA, y, w: 1.4, h: 0.44, fontFace: BODY, fontSize: 11.5, bold: true, color: P.text, valign: "middle",
      });
      [[a, cH], [b, cK], [c, cC]].forEach(([val, cx]) => {
        const gap = val === "0";
        if (gap) {
          s.addShape("roundRect", {
            x: cx + 0.19, y: y + 0.04, w: 0.48, h: 0.36, rectRadius: 0.05,
            fill: { color: "FBF3DC" }, line: { color: "EBDDAF", width: 1 },
          });
        }
        T(s, val, {
          x: cx, y, w: cwN, h: 0.44, fontFace: BODY, fontSize: 13, bold: true,
          color: gap ? "8A6D1F" : (val === "—" ? "BDC4CB" : P.text), align: "center", valign: "middle",
        });
      });
    });
    s.addShape("line", { x: cA, y: 5.22, w: 4.0, h: 0, line: { color: "EDE7DA", width: 1 } });
    T(s, "Klook has no Kata Beach dining inventory in the set reviewed.\nPatong is the only area where both package platforms are active.", {
      x: cA, y: 5.36, w: 4.0, h: 0.9, fontFace: BODY, fontSize: 10,
      color: P.muted, valign: "top", lineSpacingMultiple: 1.25,
    });
    footer(s, 15, false);
    s.addNotes("Source note: Prego Kata was captured from the live platform page. The remaining rows are compiled from platform listings and venue sources and should be screenshot-verified before the figures are presented as confirmed.");
  }

  // ============================================================ 16. TOGETHER
  {
    const s = pres.addSlide();
    s.background = { color: P.ink };
    header(s, "HOW THEY WORK TOGETHER", "Three Journeys, One Destination", { dark: true });

    [
      ["Hungry Hub", "Sell Packages", P.hh],
      ["Klook", "Sell Tourist Experiences", P.kl],
      ["Chope", "Generate Reservations & Traffic", P.ch],
    ].forEach(([name, role, col], i) => {
      const y = 1.92 + i * 1.42;
      s.addShape("roundRect", {
        x: M, y, w: 4.05, h: 1.12, rectRadius: 0.08,
        fill: { color: P.ink2 }, line: { color: P.ink3, width: 1 },
      });
      s.addShape("ellipse", { x: M + 0.34, y: y + 0.42, w: 0.28, h: 0.28, fill: { color: col }, line: { color: col } });
      T(s, name, {
        x: M + 0.82, y: y + 0.18, w: 3.0, h: 0.36, fontFace: HEAD, fontSize: 18, bold: true, color: P.cream, valign: "middle",
      });
      T(s, role, {
        x: M + 0.82, y: y + 0.56, w: 3.0, h: 0.34, fontFace: BODY, fontSize: 11.5, color: P.mutedD, valign: "middle",
      });
      s.addShape("rightArrow", {
        x: 4.92, y: y + 0.47, w: 0.55, h: 0.2, fill: { color: P.brass, transparency: 25 }, line: { color: P.brass, transparency: 40 },
      });
    });

    s.addShape("ellipse", {
      x: 5.72, y: 2.42, w: 2.86, h: 2.86,
      fill: { color: P.ink2 }, line: { color: P.brass, width: 2 },
    });
    s.addImage({ data: ICONS.music_brass, x: 6.87, y: 2.98, w: 0.56, h: 0.56 });
    T(s, "The Glass Room", {
      x: 5.82, y: 3.62, w: 2.66, h: 0.5, fontFace: HEAD, fontSize: 20, bold: true,
      color: P.cream, align: "center", valign: "middle",
    });
    T(s, "KATA BEACH, PHUKET", {
      x: 5.82, y: 4.1, w: 2.66, h: 0.3, fontFace: BODY, fontSize: 9, bold: true,
      charSpacing: 1.6, color: P.brass, align: "center", valign: "middle",
    });

    [
      ["userplus_brass", "New Customers", "ลูกค้าใหม่จากทั้ง 3 ช่องทาง"],
      ["chair_brass", "Table Occupancy", "เติมที่นั่งในช่วงเวลาที่ต้องการ"],
      ["wallet_brass", "Average Spend", "ยอดใช้จ่ายต่อคนสูงขึ้น"],
    ].forEach(([ic, t, d], i) => {
      const y = 2.28 + i * 1.1;
      s.addShape("rightArrow", {
        x: 8.78, y: y + 0.36, w: 0.4, h: 0.18, fill: { color: P.brass, transparency: 25 }, line: { color: P.brass, transparency: 40 },
      });
      s.addImage({ data: ICONS[ic], x: 9.42, y: y + 0.16, w: 0.34, h: 0.34 });
      T(s, t, {
        x: 9.96, y: y + 0.04, w: 2.67, h: 0.32, fontFace: HEAD, fontSize: 16, bold: true, color: P.cream, valign: "middle",
      });
      T(s, d, {
        x: 9.96, y: y + 0.38, w: 2.67, h: 0.34, fontFace: BODY, fontSize: 11, color: P.mutedD, valign: "middle",
      });
    });

    T(s, "แต่ละช่องทางมี Customer Journey และ Sales Objective ที่ต่างกัน จึงทำงานร่วมกันได้โดยไม่ต้องแข่งขันกันเอง", {
      x: M, y: 6.16, w: CW, h: 0.42, fontFace: BODY, fontSize: 12.5, color: P.mutedD, valign: "middle",
    });
    footer(s, 16, true);
    s.addNotes("3 ช่องทางส่งลูกค้าเข้าร้านคนละแบบ ผลลัพธ์รวมคือลูกค้าใหม่ ที่นั่งเต็มขึ้น และยอดใช้จ่ายต่อคนสูงขึ้น");
  }

  // ============================================================ 17. CLOSE
  {
    const s = pres.addSlide();
    s.background = { color: P.ink };
    [[10.2, 0.4, 3.4, 85], [11.9, 3.4, 2.4, 90]].forEach(([x, y, d, tr]) =>
      s.addShape("ellipse", { x, y, w: d, h: d, fill: { color: P.brass, transparency: tr }, line: { color: P.brass, transparency: 95 } })
    );
    header(s, "THE GOAL", "What Success Looks Like", { dark: true });

    const cw = (CW - 0.4) / 3;
    [
      ["userplus_brass", "New Customer\nAcquisition", "ลูกค้าใหม่จากฐานผู้ใช้งานของแพลตฟอร์ม ทั้งไทยและต่างชาติ"],
      ["chair_brass", "Table\nOccupancy", "เติมที่นั่งในช่วงเวลาที่ต้องการเพิ่ม โดยใช้ Promotion และ Live Jazz Night"],
      ["wallet_brass", "Average\nSpend", "ขายเป็นแพ็กเกจและประสบการณ์ ทำให้ยอดต่อหัวสูงกว่าการขายอาหารทั่วไป"],
    ].forEach(([ic, t, d], i) => {
      const x = M + i * (cw + 0.2);
      s.addShape("roundRect", {
        x, y: 1.86, w: cw, h: 2.72, rectRadius: 0.08,
        fill: { color: P.ink2 }, line: { color: P.ink3, width: 1 },
      });
      s.addImage({ data: ICONS[ic], x: x + 0.44, y: 2.2, w: 0.46, h: 0.46 });
      T(s, t, {
        x: x + 0.44, y: 2.88, w: cw - 0.88, h: 0.8, fontFace: HEAD, fontSize: 21, bold: true,
        color: P.cream, valign: "top", lineSpacingMultiple: 1.02,
      });
      T(s, d, {
        x: x + 0.44, y: 3.74, w: cw - 0.88, h: 0.72, fontFace: BODY, fontSize: 11.5,
        color: P.mutedD, valign: "top", lineSpacingMultiple: 1.3,
      });
    });

    s.addShape("roundRect", {
      x: M, y: 4.94, w: CW, h: 1.42, rectRadius: 0.1,
      fill: { color: "1D2937" }, line: { color: P.brass, width: 1.25 },
    });
    T(s, "Premium Dining, Cocktail & Live Jazz Experience in Kata Beach", {
      x: 1.1, y: 5.14, w: 11.13, h: 0.52, fontFace: HEAD, fontSize: 22, bold: true,
      color: P.brassLt, valign: "middle",
    });
    T(s, "ทั้ง 3 ช่องทางถูกใช้เพื่อเพิ่มลูกค้าและรายได้ โดยยังคงรักษา Positioning ของ The Glass Room เอาไว้", {
      x: 1.1, y: 5.72, w: 11.13, h: 0.42, fontFace: BODY, fontSize: 12.5, color: P.mutedD, valign: "middle",
    });
    footer(s, 17, true);
    s.addNotes("สรุปเป้าหมาย: ลูกค้าใหม่ ที่นั่งเต็มขึ้น ยอดต่อหัวสูงขึ้น โดยรักษา Positioning ของร้าน");
  }

  const out = process.argv[2] || "The-Glass-Room-Sales-Channels.pptx";
  await pres.writeFile({ fileName: out });
  console.log("wrote", out);
}

build().catch((e) => { console.error(e); process.exit(1); });
