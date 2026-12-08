/**
 * Feedback.java backend + dashboards.
 *
 * 1. Paste this whole file into Extensions > Apps Script of your Google Sheet.
 * 2. Run setup() once (it builds Responses, Dashboard, Needs attention, Still fuzzy).
 * 3. Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
 *
 * Optional: run addSampleData() to see the dashboards filled with 40 fake tickets,
 * then clearSampleData() to remove them before the real class.
 */

const RESPONSES = "Responses";
const HEADERS = [
  "Timestamp",
  "Ticket",
  "Day",
  "Name / Roll",
  "Rating (1-5)",
  "Understanding",
  "Pace",
  "What clicked",
  "Still fuzzy",
  "For tomorrow",
  "Device",
  "Ticket ID",
];
const ALLOWED = {
  grasp: ["Crystal clear", "Mostly", "Partly", "Lost"],
  pace: ["Too slow", "Just right", "Too fast"],
};
const DAYS = 8;

/* colours */
const INK = "#1e1f22",
  PAPER = "#f7f6f3",
  MUTED = "#6b6f76";
const RED_BG = "#f9d6d9",
  RED_TX = "#8a1c26";
const AMBER_BG = "#fdefc8",
  AMBER_TX = "#7a5600";
const GREEN_BG = "#d5eedb",
  GREEN_TX = "#1d5b2c";

/* =========================================================
   Web app: the form sends its answers here
   ========================================================= */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = JSON.parse((e && e.postData && e.postData.contents) || "{}");

    if (d.website) return reply({ ok: true, ticket: 0 }); // hidden field filled = a bot

    const cache = CacheService.getScriptCache();
    const id = clean(d.id, 64);
    if (id && cache.get(id))
      return reply({ ok: true, ticket: Number(cache.get(id)) });

    const day = Number(d.day),
      rating = Number(d.rating);
    if (!(day >= 1 && day <= 31) || !(rating >= 1 && rating <= 5))
      throw new Error("day or rating missing");
    if (ALLOWED.grasp.indexOf(d.grasp) < 0 || ALLOWED.pace.indexOf(d.pace) < 0)
      throw new Error("bad choice");

    const sheet = responsesSheet();
    const ticket = Math.max(sheet.getLastRow(), 1);
    sheet.appendRow([
      new Date(),
      ticket,
      day,
      clean(d.who, 60) || "anonymous",
      rating,
      d.grasp,
      d.pace,
      clean(d.best, 400),
      clean(d.unclear, 400),
      clean(d.tomorrow, 400),
      d.device === "phone" ? "phone" : "computer",
      id,
    ]);
    if (id) cache.put(id, String(ticket), 21600);
    return reply({ ok: true, ticket: ticket });
  } catch (err) {
    return reply({ ok: false, error: String(err.message || err) });
  } finally {
    try {
      lock.releaseLock();
    } catch (x) {}
  }
}

function doGet() {
  return ContentService.createTextOutput("Exit ticket backend is running.");
}

/* =========================================================
   setup(): run once (safe to run again: it rebuilds the views)
   ========================================================= */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone("Asia/Kolkata");
  const old = ss.getSheetByName("Summary");
  if (old) ss.deleteSheet(old);

  buildResponses();
  buildDashboard();
  buildAttention();
  buildFuzzy();

  ss.setActiveSheet(ss.getSheetByName("Dashboard"));
  ss.moveActiveSheet(1);
}

/* ---------- Responses: the raw rows, colour-coded ---------- */
function buildResponses() {
  const r = responsesSheet();
  r.setFrozenRows(1);
  r.getRange(1, 1, 1, HEADERS.length)
    .setValues([HEADERS])
    .setFontWeight("bold")
    .setBackground(INK)
    .setFontColor("#ffffff")
    .setVerticalAlignment("middle");
  r.setRowHeight(1, 32);
  r.setColumnWidth(1, 140);
  r.setColumnWidth(2, 60);
  r.setColumnWidth(3, 50);
  r.setColumnWidth(4, 130);
  r.setColumnWidth(5, 90);
  r.setColumnWidth(6, 110);
  r.setColumnWidth(7, 90);
  r.setColumnWidths(8, 3, 260);
  r.setColumnWidth(11, 80);
  r.setColumnWidth(12, 120);
  r.getRange("H:J").setWrap(true);
  r.getRange("A2:A").setNumberFormat("dd-mmm hh:mm");
  r.getRange("B:C").setHorizontalAlignment("center");
  r.getRange("E:E").setHorizontalAlignment("center");
  r.hideColumns(12); // ticket ID: only for the script

  if (r.getFilter()) r.getFilter().remove();
  r.getRange(1, 1, Math.max(r.getMaxRows(), 2), HEADERS.length).createFilter();

  const all = r.getRange("A2:K");
  const rating = r.getRange("E2:E"),
    grasp = r.getRange("F2:F"),
    pace = r.getRange("G2:G");
  const rules = [
    // whole row tinted when the rating is low
    rule()
      .whenFormulaSatisfied('=AND($E2<>"",$E2<=2)')
      .setBackground("#fdecee")
      .setRanges([r.getRange("A2:D"), r.getRange("H2:K")])
      .build(),
    rule()
      .whenNumberLessThanOrEqualTo(2)
      .setBackground(RED_BG)
      .setFontColor(RED_TX)
      .setBold(true)
      .setRanges([rating])
      .build(),
    rule()
      .whenNumberEqualTo(3)
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setRanges([rating])
      .build(),
    rule()
      .whenNumberGreaterThanOrEqualTo(4)
      .setBackground(GREEN_BG)
      .setFontColor(GREEN_TX)
      .setRanges([rating])
      .build(),
    rule()
      .whenTextEqualTo("Lost")
      .setBackground(RED_BG)
      .setFontColor(RED_TX)
      .setBold(true)
      .setRanges([grasp])
      .build(),
    rule()
      .whenTextEqualTo("Partly")
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setRanges([grasp])
      .build(),
    rule()
      .whenTextEqualTo("Crystal clear")
      .setBackground(GREEN_BG)
      .setFontColor(GREEN_TX)
      .setRanges([grasp])
      .build(),
    rule()
      .whenTextEqualTo("Too fast")
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setRanges([pace])
      .build(),
    rule()
      .whenTextEqualTo("Too slow")
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setRanges([pace])
      .build(),
  ];
  r.setConditionalFormatRules(rules);
  r.getBandings().forEach((b) => b.remove());
}

/* ---------- Dashboard: KPIs, per-day table, charts ---------- */
function buildDashboard() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard");
  s.getCharts().forEach((c) => s.removeChart(c));
  s.clear();
  s.clearConditionalFormatRules();
  s.setHiddenGridlines(true);
  s.getRange("A:L").setFontFamily("Roboto").setVerticalAlignment("middle");
  s.setColumnWidth(1, 70);
  s.setColumnWidths(2, 11, 96);

  s.getRange("A1")
    .setValue("Training feedback")
    .setFontSize(22)
    .setFontWeight("bold")
    .setFontColor(INK);
  s.getRange("A2")
    .setFormula(
      '="Java Full Stack · updated "&TEXT(NOW(),"dd mmm, h:mm AM/PM")',
    )
    .setFontColor(MUTED);

  // KPI cards: label row 4, value row 5
  const R = "Responses!";
  const kpis = [
    ["B", "Tickets", "=COUNTA(" + R + "B2:B)", "0"],
    ["D", "Avg rating", "=IFERROR(AVERAGE(" + R + 'E2:E),"-")', "0.0"],
    ["F", "Low ratings (1-2)", "=COUNTIF(" + R + 'E2:E,"<=2")', "0"],
    [
      "H",
      "Partly / Lost",
      "=IFERROR((COUNTIF(" +
        R +
        'F2:F,"Partly")+COUNTIF(' +
        R +
        'F2:F,"Lost"))/COUNTA(' +
        R +
        "B2:B),0)",
      "0%",
    ],
    ["J", "Today", "=COUNTIF(" + R + 'A2:A,">="&TODAY())', "0"],
  ];
  kpis.forEach(([col, label, f, fmt]) => {
    const c = col.charCodeAt(0) - 64;
    s.getRange(4, c, 1, 2)
      .merge()
      .setValue(label)
      .setFontColor(MUTED)
      .setFontSize(10)
      .setBackground(PAPER);
    s.getRange(5, c, 1, 2)
      .merge()
      .setFormula(f)
      .setNumberFormat(fmt)
      .setFontSize(24)
      .setFontWeight("bold")
      .setBackground(PAPER);
    s.getRange(4, c, 2, 2).setBorder(
      true,
      true,
      true,
      true,
      null,
      null,
      "#e3e1db",
      SpreadsheetApp.BorderStyle.SOLID,
    );
  });
  s.setRowHeight(5, 46);
  // KPI warnings
  s.setConditionalFormatRules([
    rule()
      .whenNumberLessThan(3)
      .setFontColor(RED_TX)
      .setBackground(RED_BG)
      .setRanges([s.getRange("D5")])
      .build(),
    rule()
      .whenNumberGreaterThan(0)
      .setFontColor(RED_TX)
      .setBackground(RED_BG)
      .setRanges([s.getRange("F5")])
      .build(),
    rule()
      .whenNumberGreaterThan(0.3)
      .setFontColor(AMBER_TX)
      .setBackground(AMBER_BG)
      .setRanges([s.getRange("H5")])
      .build(),
  ]);

  // Per-day table: header row 8, days in rows 9..16
  const H = [
    "Day",
    "Tickets",
    "Avg rating",
    "Low (1-2)",
    "Crystal clear",
    "Mostly",
    "Partly",
    "Lost",
    "Too slow",
    "Just right",
    "Too fast",
    "% understood",
  ];
  s.getRange("A7").setValue("Day by day").setFontWeight("bold").setFontSize(13);
  s.getRange(8, 1, 1, H.length)
    .setValues([H])
    .setFontWeight("bold")
    .setBackground(INK)
    .setFontColor("#ffffff")
    .setWrap(true)
    .setHorizontalAlignment("center");
  s.setRowHeight(8, 34);
  const rows = [];
  for (let d = 1; d <= DAYS; d++) {
    const n = "A" + (8 + d);
    rows.push([
      d,
      "=COUNTIF(" + R + "C2:C," + n + ")",
      "=IFERROR(AVERAGEIF(" + R + "C2:C," + n + "," + R + 'E2:E),"")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'E2:E,"<=2")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'F2:F,"Crystal clear")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'F2:F,"Mostly")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'F2:F,"Partly")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'F2:F,"Lost")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'G2:G,"Too slow")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'G2:G,"Just right")',
      "=COUNTIFS(" + R + "C2:C," + n + "," + R + 'G2:G,"Too fast")',
      "=IF(B" +
        (8 + d) +
        '=0,"",(E' +
        (8 + d) +
        "+F" +
        (8 + d) +
        ")/B" +
        (8 + d) +
        ")",
    ]);
  }
  const body = s.getRange(9, 1, DAYS, H.length);
  body.setValues(rows).setHorizontalAlignment("center");
  s.getRange(9, 3, DAYS, 1).setNumberFormat("0.0");
  s.getRange(9, 12, DAYS, 1).setNumberFormat("0%");
  body.setBorder(
    true,
    true,
    true,
    true,
    true,
    true,
    "#e3e1db",
    SpreadsheetApp.BorderStyle.SOLID,
  );
  s.getRange(9, 1, DAYS, 1).setFontWeight("bold");

  const avg = s.getRange(9, 3, DAYS, 1),
    low = s.getRange(9, 4, DAYS, 1),
    lost = s.getRange(9, 8, DAYS, 1);
  const fast = s.getRange(9, 11, DAYS, 1),
    und = s.getRange(9, 12, DAYS, 1);
  const cf = s.getConditionalFormatRules();
  cf.push(
    rule()
      .whenFormulaSatisfied('=AND(C9<>"",C9<3)')
      .setBackground(RED_BG)
      .setFontColor(RED_TX)
      .setBold(true)
      .setRanges([avg])
      .build(),
    rule()
      .whenFormulaSatisfied('=AND(C9<>"",C9<4)')
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setRanges([avg])
      .build(),
    rule()
      .whenFormulaSatisfied('=AND(C9<>"",C9>=4)')
      .setBackground(GREEN_BG)
      .setFontColor(GREEN_TX)
      .setRanges([avg])
      .build(),
    rule()
      .whenNumberGreaterThan(0)
      .setBackground(RED_BG)
      .setFontColor(RED_TX)
      .setBold(true)
      .setRanges([low, lost])
      .build(),
    rule()
      .whenFormulaSatisfied("=AND(B9>0,K9/B9>=0.3)")
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setBold(true)
      .setRanges([fast])
      .build(),
    rule()
      .setGradientMinpointWithValue(
        "#f9d6d9",
        SpreadsheetApp.InterpolationType.NUMBER,
        "0.4",
      )
      .setGradientMidpointWithValue(
        "#fdefc8",
        SpreadsheetApp.InterpolationType.NUMBER,
        "0.7",
      )
      .setGradientMaxpointWithValue(
        "#d5eedb",
        SpreadsheetApp.InterpolationType.NUMBER,
        "1",
      )
      .setRanges([und])
      .build(),
  );
  s.setConditionalFormatRules(cf);
  s.getRange("A18")
    .setValue(
      "Red = needs attention · Amber = keep an eye on it · Green = going well. Low (1-2) and Lost are counts of students.",
    )
    .setFontColor(MUTED)
    .setFontSize(9);

  // Charts
  const days = s.getRange(8, 1, DAYS + 1, 1);
  s.insertChart(
    s
      .newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(days)
      .addRange(s.getRange(8, 3, DAYS + 1, 1))
      .setNumHeaders(1)
      .setPosition(20, 1, 0, 0)
      .setOption("title", "Average rating per day")
      .setOption("legend", { position: "none" })
      .setOption("colors", ["#3574f0"])
      .setOption("vAxis", { minValue: 0, maxValue: 5, gridlines: { count: 6 } })
      .setOption("width", 520)
      .setOption("height", 300)
      .build(),
  );
  s.insertChart(
    s
      .newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(days)
      .addRange(s.getRange(8, 5, DAYS + 1, 4))
      .setNumHeaders(1)
      .setPosition(20, 7, 0, 0)
      .setOption("title", "Did the concepts make sense?")
      .setOption("isStacked", true)
      .setOption("colors", ["#2e9e57", "#8fd398", "#f2b544", "#e5484d"])
      .setOption("legend", { position: "bottom" })
      .setOption("width", 520)
      .setOption("height", 300)
      .build(),
  );
  s.insertChart(
    s
      .newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(days)
      .addRange(s.getRange(8, 9, DAYS + 1, 3))
      .setNumHeaders(1)
      .setPosition(36, 1, 0, 0)
      .setOption("title", "Teaching speed")
      .setOption("isStacked", true)
      .setOption("colors", ["#9aa0a6", "#2e9e57", "#e5484d"])
      .setOption("legend", { position: "bottom" })
      .setOption("width", 520)
      .setOption("height", 300)
      .build(),
  );
  s.insertChart(
    s
      .newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(days)
      .addRange(s.getRange(8, 2, DAYS + 1, 1))
      .setNumHeaders(1)
      .setPosition(36, 7, 0, 0)
      .setOption("title", "Tickets per day")
      .setOption("legend", { position: "none" })
      .setOption("colors", ["#6aab73"])
      .setOption("width", 520)
      .setOption("height", 300)
      .build(),
  );
  s.setFrozenRows(2);
}

/* ---------- Needs attention: low ratings and "Lost" ---------- */
function buildAttention() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s =
    ss.getSheetByName("Needs attention") || ss.insertSheet("Needs attention");
  s.clear();
  s.clearConditionalFormatRules();
  s.setHiddenGridlines(true);
  s.getRange("A1")
    .setValue("Needs attention")
    .setFontSize(18)
    .setFontWeight("bold");
  s.getRange("A2")
    .setValue(
      'Every ticket rated 1-2, or marked "Lost", newest first. Talk to these students (or the whole class) first.',
    )
    .setFontColor(MUTED);
  s.getRange("A4").setFormula(
    "=IFERROR(QUERY(Responses!A1:K,\"select A, C, D, E, F, G, I, J, H where E <= 2 or F = 'Lost' order by A desc " +
      "label A 'When', C 'Day', D 'Student', E 'Rating', F 'Understanding', G 'Pace', I 'Still fuzzy', J 'For tomorrow', H 'What clicked'\",1)," +
      '"Nothing here yet. Good sign.")',
  );
  s.getRange("4:4").setFontWeight("bold");
  s.getRange("A5:A").setNumberFormat("dd-mmm hh:mm");
  s.setColumnWidth(1, 120);
  s.setColumnWidth(2, 50);
  s.setColumnWidth(3, 120);
  s.setColumnWidth(4, 60);
  s.setColumnWidth(5, 110);
  s.setColumnWidth(6, 90);
  s.setColumnWidths(7, 3, 260);
  s.getRange("G:I").setWrap(true);
  s.setConditionalFormatRules([
    rule()
      .whenNumberLessThanOrEqualTo(2)
      .setBackground(RED_BG)
      .setFontColor(RED_TX)
      .setBold(true)
      .setRanges([s.getRange("D5:D")])
      .build(),
    rule()
      .whenTextEqualTo("Lost")
      .setBackground(RED_BG)
      .setFontColor(RED_TX)
      .setBold(true)
      .setRanges([s.getRange("E5:E")])
      .build(),
  ]);
  s.setFrozenRows(4);
}

/* ---------- Still fuzzy: topics to revise ---------- */
function buildFuzzy() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName("Still fuzzy") || ss.insertSheet("Still fuzzy");
  s.showColumns(1, s.getMaxColumns());
  s.clear();
  s.clearConditionalFormatRules();
  s.setHiddenGridlines(true);
  s.getRange("A1")
    .setValue("What to revise")
    .setFontSize(18)
    .setFontWeight("bold");
  s.getRange("A2")
    .setValue("Pick a day:")
    .setFontColor(MUTED)
    .setHorizontalAlignment("right");
  const pick = s.getRange("B2");
  s.getRange(1, 13, DAYS, 1).setValues(
    Array.from({ length: DAYS }, (_, i) => [i + 1]),
  ); // day numbers for the dropdown
  s.hideColumns(13);
  pick
    .setValue(1)
    .setFontSize(14)
    .setFontWeight("bold")
    .setBackground("#fff4c2")
    .setHorizontalAlignment("center")
    .setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInRange(s.getRange(1, 13, DAYS, 1), true)
        .build(),
    );
  s.getRange("C2")
    .setValue("← change this to see that day")
    .setFontColor(MUTED)
    .setFontSize(9);

  const SPLIT_TOPICS =
    'ARRAYFORMULA(TRIM(FLATTEN(SPLIT(FILTER(Responses!I2:I,%COND%),","))))';
  const q =
    "\"select Col1, count(Col1) where Col1 <> '' group by Col1 order by count(Col1) desc label Col1 'Topic', count(Col1) 'Students'\"";
  s.getRange("A4")
    .setValue("Topics still fuzzy on the chosen day")
    .setFontWeight("bold");
  s.getRange("A5").setFormula(
    "=IFERROR(QUERY(" +
      SPLIT_TOPICS.replace("%COND%", 'Responses!C2:C=$B$2,Responses!I2:I<>""') +
      "," +
      q +
      ',0),"Nothing marked fuzzy for this day.")',
  );
  s.getRange("D4")
    .setValue("Topics still fuzzy, all days")
    .setFontWeight("bold");
  s.getRange("D5").setFormula(
    "=IFERROR(QUERY(" +
      SPLIT_TOPICS.replace("%COND%", 'Responses!I2:I<>""') +
      "," +
      q +
      ',0),"Nothing yet.")',
  );

  s.getRange("G4")
    .setValue("Every comment for the chosen day")
    .setFontWeight("bold");
  s.getRange("G5:K5")
    .setValues([
      ["Student", "Rating", "What clicked", "Still fuzzy", "For tomorrow"],
    ])
    .setFontWeight("bold")
    .setBackground(INK)
    .setFontColor("#ffffff");
  s.getRange("G6").setFormula(
    '=IFERROR(FILTER({Responses!D2:D,Responses!E2:E,Responses!H2:H,Responses!I2:I,Responses!J2:J},Responses!C2:C=$B$2),"No tickets for this day yet.")',
  );

  s.setColumnWidth(1, 220);
  s.setColumnWidth(2, 80);
  s.setColumnWidth(3, 30);
  s.setColumnWidth(4, 220);
  s.setColumnWidth(5, 80);
  s.setColumnWidth(6, 30);
  s.setColumnWidth(7, 120);
  s.setColumnWidth(8, 60);
  s.setColumnWidths(9, 3, 240);
  s.getRange("I:K").setWrap(true);
  s.setConditionalFormatRules([
    rule()
      .whenNumberLessThanOrEqualTo(2)
      .setBackground(RED_BG)
      .setFontColor(RED_TX)
      .setBold(true)
      .setRanges([s.getRange("H6:H")])
      .build(),
    rule()
      .whenFormulaSatisfied("=AND(ISNUMBER(B6),B6>=3)")
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setBold(true)
      .setRanges([s.getRange("A6:B")])
      .build(),
    rule()
      .whenFormulaSatisfied("=AND(ISNUMBER(E6),E6>=3)")
      .setBackground(AMBER_BG)
      .setFontColor(AMBER_TX)
      .setBold(true)
      .setRanges([s.getRange("D6:E")])
      .build(),
  ]);
  s.setFrozenRows(5);
}

/* =========================================================
   Sample data, to see the dashboards before class
   ========================================================= */
function addSampleData() {
  const sh = responsesSheet();
  const topics = [
    "HashMap",
    "static",
    "Constructors",
    "JOINs",
    "Servlet lifecycle",
    "PreparedStatement",
    "Sessions & cookies",
    "REST API",
  ];
  const names = [
    "anonymous",
    "Ravi",
    "Sita",
    "anonymous",
    "Kiran",
    "Lakshmi",
    "anonymous",
    "Arjun",
  ];
  const now = new Date(),
    rows = [];
  let ticket = Math.max(sh.getLastRow(), 1);
  for (let i = 0; i < 40; i++) {
    const day = 1 + (i % 4),
      rating = [5, 4, 4, 3, 5, 2, 4, 1, 3, 4][i % 10];
    const grasp =
      rating >= 5
        ? "Crystal clear"
        : rating === 4
          ? "Mostly"
          : rating === 3
            ? "Partly"
            : "Lost";
    const pace =
      rating <= 2 ? "Too fast" : i % 7 === 0 ? "Too slow" : "Just right";
    const t = new Date(now.getTime() - (4 - day) * 86400000 - i * 60000);
    rows.push([
      t,
      ticket++,
      day,
      names[i % names.length],
      rating,
      grasp,
      pace,
      "sample: the dry run helped",
      rating <= 3
        ? topics[i % topics.length] + ", " + topics[(i + 3) % topics.length]
        : "",
      rating <= 2 ? "slower please" : "",
      i % 3 ? "phone" : "computer",
      "sample-" + i,
    ]);
  }
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(
    rows,
  );
}

function clearSampleData() {
  const sh = responsesSheet();
  const ids = sh
    .getRange(2, 12, Math.max(sh.getLastRow() - 1, 1), 1)
    .getValues();
  for (let i = ids.length - 1; i >= 0; i--)
    if (String(ids[i][0]).indexOf("sample-") === 0) sh.deleteRow(i + 2);
}

/* =========================================================
   helpers
   ========================================================= */
function responsesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(RESPONSES);
  if (!sh) sh = ss.insertSheet(RESPONSES);
  if (sh.getLastRow() === 0) sh.appendRow(HEADERS);
  return sh;
}
function rule() {
  return SpreadsheetApp.newConditionalFormatRule();
}

function clean(v, max) {
  let t = String(v == null ? "" : v)
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, max);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON,
  );
}
