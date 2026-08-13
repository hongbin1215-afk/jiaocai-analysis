import fs from "node:fs/promises";
import path from "node:path";
import process from "node:process";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const OUTPUT_HEADERS = [
  "序号", "学院简称", "课程名称", "专业班级", "学生学号", "学生姓名", "教材名称",
  "ISBN号", "编著者", "出版社", "单价", "折扣", "折后价", "学生个人实报订数（本）",
  "总金额", "教材（费）核对确认无误签名", "备注",
];

const DEFAULT_COLLEGE_ORDER = [
  "数字法学学院", "智慧管理学院", "金融科技学院", "数字创意与设计学院", "数字经济学院",
  "外国语学院", "信息工程学院", "语言科技学院", "运动与智慧康养学院", "智能工程学院", "智能交互学院",
];

const DETAIL_ALIASES = {
  sequence: ["序号"],
  college: ["学院简称", "学院"],
  course: ["课程名称", "课程"],
  className: ["专业班级", "班级"],
  studentId: ["学生学号", "学号"],
  studentName: ["学生姓名", "姓名"],
  book: ["教材名称", "书名"],
  isbn: ["ISBN号", "ISBN", "ISBN号码"],
  author: ["编著者", "作者"],
  publisher: ["出版社"],
  listPrice: ["单价", "定价"],
  discount: ["折扣"],
  discountedPrice: ["折后价", "折后单价"],
  quantity: ["学生个人实报订数（本）", "学生个人实报订数", "实报订数（本）", "订数", "数量"],
  amount: ["总金额", "金额"],
  signature: ["教材（费）核对确认无误签名", "教材(费)核对确认无误签名", "确认签名", "签名"],
  notes: ["备注"],
};

const CATEGORY_ALIASES = {
  category: ["教材类别", "类别"],
  book: ["教材名称", "书名"],
  isbn: ["ISBN号", "ISBN", "ISBN号码"],
  discountedPrice: ["折后价", "折后单价"],
};

const REQUIRED_DETAIL = ["college", "className", "studentId", "studentName", "book", "quantity", "amount"];
const REQUIRED_CATEGORY = ["category", "discountedPrice"];
const collator = new Intl.Collator("zh-CN", { numeric: true, sensitivity: "base" });

function parseArgs(argv) {
  const args = {};
  for (let i = 0; i < argv.length; i += 1) {
    const token = argv[i];
    if (!token.startsWith("--")) throw new Error(`无法识别的参数: ${token}`);
    const key = token.slice(2);
    if (["all-grades", "help"].includes(key)) {
      args[key] = true;
      continue;
    }
    const value = argv[i + 1];
    if (value === undefined || value.startsWith("--")) throw new Error(`参数 --${key} 缺少值`);
    args[key] = value;
    i += 1;
  }
  return args;
}

function helpText() {
  return `用法:
  node jiaocai-analysis.mjs --input 原表.xlsx --output 目标表.xlsx [选项]

选项:
  --class-prefix 25       仅保留专业班级以该文本开头的记录
  --grade 2025级          覆盖标题中的年级
  --all-grades            明确包含所有年级
  --student-title 文本    覆盖学生汇总表标题
  --college-title 文本    覆盖学院汇总表标题
  --college-order A|B|C   指定学院输出顺序
  --audit 路径.json       保存审计摘要
  --preview-dir 目录      渲染两张工作表供视觉核查
  --help                  显示帮助`;
}

function cleanText(value) {
  return String(value ?? "").normalize("NFKC").trim().replace(/\s+/g, " ");
}

function normalizeHeader(value) {
  return cleanText(value).replace(/[·•]/g, "").replace(/\s+/g, "");
}

function normalizeBook(value) {
  return cleanText(value).replace(/\s+/g, "").toLocaleLowerCase("zh-CN");
}

function normalizeIsbn(value) {
  return cleanText(value).toUpperCase().replace(/[^0-9X]/g, "");
}

function asNumber(value, label, rowNumber) {
  if (value === null || value === "") return 0;
  const number = typeof value === "number" ? value : Number(cleanText(value).replace(/,/g, ""));
  if (!Number.isFinite(number)) throw new Error(`第 ${rowNumber} 行“${label}”不是有效数字: ${value}`);
  return number;
}

function round2(value) {
  return Math.round((value + Number.EPSILON) * 100) / 100;
}

function excelString(value) {
  return String(value ?? "").replace(/"/g, '""');
}

function columnName(index) {
  let n = index + 1;
  let result = "";
  while (n > 0) {
    n -= 1;
    result = String.fromCharCode(65 + (n % 26)) + result;
    n = Math.floor(n / 26);
  }
  return result;
}

function findSheet(workbook, preferred, aliases = []) {
  for (const name of [preferred, ...aliases]) {
    const sheet = workbook.worksheets.getItemOrNullObject(name);
    if (!sheet.isNullObject) return sheet;
  }
  throw new Error(`找不到工作表“${preferred}”`);
}

function findHeader(values, aliases, required, label) {
  const aliasMap = Object.fromEntries(Object.entries(aliases).map(([key, names]) => [key, names.map(normalizeHeader)]));
  const limit = Math.min(values.length, 20);
  for (let rowIndex = 0; rowIndex < limit; rowIndex += 1) {
    const normalized = (values[rowIndex] ?? []).map(normalizeHeader);
    const columns = {};
    for (const [key, names] of Object.entries(aliasMap)) {
      const col = normalized.findIndex((cell) => names.includes(cell));
      if (col >= 0) columns[key] = col;
    }
    if (required.every((key) => columns[key] !== undefined)) return { rowIndex, columns };
  }
  throw new Error(`${label}前 20 行未找到必需标题: ${required.join("、")}`);
}

function getCell(row, columns, key) {
  const index = columns[key];
  return index === undefined ? null : (row[index] ?? null);
}

function inferTitles(inputPath, gradeLabel) {
  const base = path.basename(inputPath, path.extname(inputPath)).replace(/^原表[-—_]?/, "");
  const parsed = base.match(/^(.*?)(\d{4}-\d{4})学年/);
  const school = parsed?.[1] ?? "";
  const academicYear = parsed?.[2] ?? "";
  const publisherSuffix = base.match(/（[^）]*）/)?.[0] ?? "";
  if (school && academicYear) {
    return {
      student: `${school}${academicYear}学年${gradeLabel}学生教材清单${publisherSuffix}教材详细清单`,
      college: `${school}${academicYear}学年${gradeLabel}学生教材清单汇总表`,
      outputBase: `目标表-${school}${academicYear}学年${gradeLabel}学生教材清单${publisherSuffix}`,
    };
  }
  return {
    student: `${gradeLabel}学生教材清单教材详细清单`,
    college: `${gradeLabel}学生教材清单汇总表`,
    outputBase: `目标表-${gradeLabel}学生教材清单`,
  };
}

function orderedValues(values, preferredOrder) {
  const rank = new Map(preferredOrder.map((value, index) => [value, index]));
  return [...values].sort((a, b) => {
    const ar = rank.has(a) ? rank.get(a) : Number.MAX_SAFE_INTEGER;
    const br = rank.has(b) ? rank.get(b) : Number.MAX_SAFE_INTEGER;
    if (ar !== br) return ar - br;
    return collator.compare(a, b);
  });
}

function applyColumnWidths(sheet, widthsPx) {
  for (let i = 0; i < widthsPx.length; i += 1) {
    sheet.getRange(`${columnName(i)}:${columnName(i)}`).format.columnWidthPx = widthsPx[i];
  }
}

async function main() {
  const args = parseArgs(process.argv.slice(2));
  if (args.help) {
    console.log(helpText());
    return;
  }
  if (!args.input || !args.output) throw new Error("必须提供 --input 和 --output");
  const inputPath = path.resolve(args.input);
  const outputPath = path.resolve(args.output);
  if (inputPath === outputPath) throw new Error("输出路径不能覆盖原表");

  const source = await SpreadsheetFile.importXlsx(await FileBlob.load(inputPath));
  const totalSheet = findSheet(source, "总表");
  const categorySheet = findSheet(source, "教材类别");
  const totalValues = totalSheet.getUsedRange().values;
  const categoryValues = categorySheet.getUsedRange().values;
  const detailHeader = findHeader(totalValues, DETAIL_ALIASES, REQUIRED_DETAIL, "总表");
  const categoryHeader = findHeader(categoryValues, CATEGORY_ALIASES, REQUIRED_CATEGORY, "教材类别");

  const categoryByIsbn = new Map();
  const categoryByBook = new Map();
  const categoryEntries = new Map();
  const standards = new Map();
  const categorySourceRows = categoryValues.slice(categoryHeader.rowIndex + 1);
  for (let offset = 0; offset < categorySourceRows.length; offset += 1) {
    const rowNumber = categoryHeader.rowIndex + offset + 2;
    const row = categorySourceRows[offset];
    const category = cleanText(getCell(row, categoryHeader.columns, "category"));
    const bookRaw = cleanText(getCell(row, categoryHeader.columns, "book"));
    const isbnRaw = cleanText(getCell(row, categoryHeader.columns, "isbn"));
    if (!category && !bookRaw && !isbnRaw) continue;
    if (!category) throw new Error(`教材类别第 ${rowNumber} 行缺少“教材类别”`);
    if (!bookRaw && !isbnRaw) throw new Error(`教材类别第 ${rowNumber} 行必须填写教材名称或 ISBN`);
    const discountedPrice = asNumber(getCell(row, categoryHeader.columns, "discountedPrice"), "折后价", rowNumber);
    const isbnKey = normalizeIsbn(isbnRaw);
    const bookKey = normalizeBook(bookRaw);
    const mappingKey = `${category}\u0001${isbnKey || bookKey}`;
    const entry = { category, bookRaw, isbnRaw, isbnKey, bookKey, discountedPrice, mappingKey };

    if (isbnKey) {
      const prior = categoryByIsbn.get(isbnKey);
      if (prior && prior.category !== category) throw new Error(`ISBN ${isbnRaw} 被映射到多个类别`);
      categoryByIsbn.set(isbnKey, entry);
    }
    if (bookKey) {
      const prior = categoryByBook.get(bookKey);
      if (prior && prior.category !== category) throw new Error(`教材“${bookRaw}”被映射到多个类别`);
      categoryByBook.set(bookKey, entry);
    }
    if (!categoryEntries.has(mappingKey)) {
      categoryEntries.set(mappingKey, entry);
      standards.set(category, round2((standards.get(category) ?? 0) + discountedPrice));
    }
  }
  if (categoryEntries.size === 0) throw new Error("教材类别表没有可用映射记录");

  const rawRows = totalValues.slice(detailHeader.rowIndex + 1);
  const parsedRows = [];
  const skippedBlankRows = [];
  const numericIdRows = [];
  const amountPriceWarnings = [];
  for (let offset = 0; offset < rawRows.length; offset += 1) {
    const sourceRowNumber = detailHeader.rowIndex + offset + 2;
    const row = rawRows[offset];
    if (!row.some((value) => value !== null && value !== "")) continue;
    const rawId = getCell(row, detailHeader.columns, "studentId");
    const book = cleanText(getCell(row, detailHeader.columns, "book"));
    const qtyRaw = getCell(row, detailHeader.columns, "quantity");
    const amountRaw = getCell(row, detailHeader.columns, "amount");
    if (rawId === null || cleanText(rawId) === "") {
      if (book || qtyRaw !== null || amountRaw !== null) throw new Error(`总表第 ${sourceRowNumber} 行疑似教材明细但缺少学生学号`);
      skippedBlankRows.push(sourceRowNumber);
      continue;
    }
    if (typeof rawId === "number") {
      if (!Number.isSafeInteger(rawId)) throw new Error(`总表第 ${sourceRowNumber} 行学号超出安全整数范围，请先在原表中将学号改为文本`);
      numericIdRows.push(sourceRowNumber);
    }
    const studentId = cleanText(rawId);
    const isbnRaw = cleanText(getCell(row, detailHeader.columns, "isbn"));
    const isbnKey = normalizeIsbn(isbnRaw);
    const bookKey = normalizeBook(book);
    const byIsbn = isbnKey ? categoryByIsbn.get(isbnKey) : null;
    const byBook = bookKey ? categoryByBook.get(bookKey) : null;
    if (byIsbn && byBook && byIsbn.mappingKey !== byBook.mappingKey) {
      throw new Error(`总表第 ${sourceRowNumber} 行 ISBN 与教材名称对应到“教材类别”表中的不同教材`);
    }
    const mapping = byIsbn ?? byBook;
    if (!mapping) throw new Error(`总表第 ${sourceRowNumber} 行教材未匹配类别: ${book || isbnRaw}`);

    const quantity = asNumber(qtyRaw, "学生个人实报订数（本）", sourceRowNumber);
    const amount = asNumber(amountRaw, "总金额", sourceRowNumber);
    const discountedPrice = asNumber(getCell(row, detailHeader.columns, "discountedPrice"), "折后价", sourceRowNumber);
    if (discountedPrice && Math.abs(round2(discountedPrice * quantity) - round2(amount)) > 0.005) {
      amountPriceWarnings.push({ sourceRowNumber, studentId, book, quantity, discountedPrice, amount });
    }

    const output = [
      getCell(row, detailHeader.columns, "sequence"),
      cleanText(getCell(row, detailHeader.columns, "college")),
      cleanText(getCell(row, detailHeader.columns, "course")),
      cleanText(getCell(row, detailHeader.columns, "className")),
      studentId,
      cleanText(getCell(row, detailHeader.columns, "studentName")),
      book,
      isbnRaw,
      cleanText(getCell(row, detailHeader.columns, "author")),
      cleanText(getCell(row, detailHeader.columns, "publisher")),
      asNumber(getCell(row, detailHeader.columns, "listPrice"), "单价", sourceRowNumber),
      asNumber(getCell(row, detailHeader.columns, "discount"), "折扣", sourceRowNumber),
      discountedPrice,
      quantity,
      amount,
      cleanText(getCell(row, detailHeader.columns, "signature")),
      cleanText(getCell(row, detailHeader.columns, "notes")),
    ];
    parsedRows.push({
      sourceRowNumber,
      output,
      sequence: output[0],
      college: output[1],
      className: output[3],
      studentId,
      studentName: output[5],
      book,
      isbnRaw,
      isbnKey,
      quantity,
      amount,
      category: mapping.category,
      mappingKey: mapping.mappingKey,
    });
  }
  if (parsedRows.length === 0) throw new Error("总表没有可处理的教材明细");

  const detectedPrefixes = [...new Set(parsedRows.map((row) => row.className.match(/^(\d{2})/)?.[1]).filter(Boolean))].sort();
  let classPrefix = args["class-prefix"] ? cleanText(args["class-prefix"]) : "";
  if (!args["all-grades"] && !classPrefix) {
    if (detectedPrefixes.length === 1) classPrefix = detectedPrefixes[0];
    else if (detectedPrefixes.length > 1) throw new Error(`检测到多个班级前缀（${detectedPrefixes.join("、")}），请传入 --class-prefix 或明确使用 --all-grades`);
  }
  let selectedRows = args["all-grades"] || !classPrefix ? parsedRows : parsedRows.filter((row) => row.className.startsWith(classPrefix));
  if (selectedRows.length === 0) throw new Error(`没有专业班级以“${classPrefix}”开头的记录`);

  let gradeLabel = cleanText(args.grade);
  if (gradeLabel && !gradeLabel.endsWith("级")) gradeLabel += "级";
  if (!gradeLabel && !args["all-grades"] && /^\d{2}$/.test(classPrefix)) gradeLabel = `20${classPrefix}级`;
  const inferredTitles = inferTitles(inputPath, gradeLabel);
  const studentTitle = cleanText(args["student-title"]) || inferredTitles.student;
  const collegeTitle = cleanText(args["college-title"]) || inferredTitles.college;

  const identityById = new Map();
  const conflicts = [];
  for (const row of selectedRows) {
    const identity = `${row.studentName}\u0001${row.college}\u0001${row.className}`;
    const prior = identityById.get(row.studentId);
    if (prior && prior.identity !== identity) conflicts.push({ studentId: row.studentId, first: prior, next: row });
    else if (!prior) identityById.set(row.studentId, { identity, studentName: row.studentName, college: row.college, className: row.className });
  }
  if (conflicts.length) throw new Error(`同一学号对应不同姓名/学院/班级，例如 ${conflicts[0].studentId}；请先修正原表`);

  selectedRows = selectedRows.map((row, index) => ({ ...row, stableIndex: index }));
  selectedRows.sort((a, b) => {
    const byId = a.studentId.localeCompare(b.studentId, "zh-CN", { numeric: false, sensitivity: "base" });
    return byId || a.stableIndex - b.stableIndex;
  });
  const payerStudentIds = new Set(
    selectedRows.filter((row) => row.quantity > 0 || row.amount > 0).map((row) => row.studentId),
  );

  const studentRows = [];
  const studentSubtotalRows = [];
  let regeneratedSequence = 0;
  let cursor = 0;
  while (cursor < selectedRows.length) {
    const id = selectedRows[cursor].studentId;
    const groupStart = cursor;
    while (cursor < selectedRows.length && selectedRows[cursor].studentId === id) cursor += 1;
    const group = selectedRows.slice(groupStart, cursor);
    const firstExcelRow = studentRows.length + 3;
    for (const row of group) {
      regeneratedSequence += 1;
      const detailOutput = [...row.output];
      detailOutput[0] = regeneratedSequence;
      detailOutput[4] = row.studentId;
      studentRows.push(detailOutput);
    }
    const lastExcelRow = studentRows.length + 2;
    const subtotalExcelRow = studentRows.length + 3;
    const subtotal = Array(OUTPUT_HEADERS.length).fill(null);
    subtotal[4] = `${id} 汇总`;
    subtotal[5] = group[0].studentName;
    studentRows.push(subtotal);
    studentSubtotalRows.push({ excelRow: subtotalExcelRow, firstExcelRow, lastExcelRow });
  }
  const studentGrandRow = studentRows.length + 3;
  const studentGrand = Array(OUTPUT_HEADERS.length).fill(null);
  studentGrand[4] = "总计";
  studentRows.push(studentGrand);

  const groupMap = new Map();
  for (const row of selectedRows) {
    const key = `${row.college}\u0001${row.className}\u0001${row.category}`;
    if (!groupMap.has(key)) groupMap.set(key, { college: row.college, className: row.className, category: row.category, ids: new Set(), amount: 0, qty: 0, mappingKeys: new Set(), isbnValues: new Set(), blankIsbnBooks: new Set() });
    const group = groupMap.get(key);
    if (row.quantity > 0 || row.amount > 0) group.ids.add(row.studentId);
    group.amount += row.amount;
    group.qty += row.quantity;
    group.mappingKeys.add(row.mappingKey);
    if (row.isbnRaw) group.isbnValues.add(row.isbnRaw);
    else group.blankIsbnBooks.add(row.book);
  }

  const preferredCollegeOrder = cleanText(args["college-order"])
    ? cleanText(args["college-order"]).split("|").map(cleanText).filter(Boolean)
    : DEFAULT_COLLEGE_ORDER;
  const collegeNames = orderedValues(new Set(selectedRows.map((row) => row.college)), preferredCollegeOrder);
  const collegeRows = [];
  const collegeMerges = [];
  const collegeDetailRows = [];
  const categoryExceptions = [];
  let collegeSerial = 0;
  for (const college of collegeNames) {
    collegeSerial += 1;
    const classes = [...new Set(selectedRows.filter((row) => row.college === college).map((row) => row.className))].sort(collator.compare);
    const groupStartExcel = collegeRows.length + 3;
    let firstCollegeRow = true;
    for (const className of classes) {
      const categories = [...new Set(selectedRows.filter((row) => row.college === college && row.className === className).map((row) => row.category))]
        .sort((a, b) => (standards.get(a) ?? 0) - (standards.get(b) ?? 0) || collator.compare(a, b));
      for (const category of categories) {
        const group = groupMap.get(`${college}\u0001${className}\u0001${category}`);
        const standard = round2(standards.get(category) ?? 0);
        const people = group.ids.size;
        const amount = round2(group.amount);
        const difference = round2(amount - standard * people);
        if (Math.abs(difference) > 0.005) categoryExceptions.push({ college, className, category, standard, people, amount, difference });
        const excelRow = collegeRows.length + 3;
        collegeRows.push([firstCollegeRow ? collegeSerial : null, firstCollegeRow ? college : null, className, category, standard, people, null]);
        collegeDetailRows.push({ excelRow, group, amount });
        firstCollegeRow = false;
      }
    }
    const groupEndExcel = collegeRows.length + 2;
    if (groupEndExcel >= groupStartExcel) collegeMerges.push({ start: groupStartExcel, end: groupEndExcel });
    const totalExcelRow = collegeRows.length + 3;
    collegeRows.push([null, null, "合计", null, null, null, null]);
    collegeMerges.at(-1).totalExcelRow = totalExcelRow;
  }
  const schoolTotalExcelRow = collegeRows.length + 3;
  collegeRows.push(["合计", null, null, null, null, null, null]);

  const workbook = Workbook.create();
  const studentSheet = workbook.worksheets.add("学生汇总表");
  const collegeSheet = workbook.worksheets.add("学院汇总表");
  studentSheet.showGridLines = false;
  collegeSheet.showGridLines = false;

  studentSheet.getRange("A1:Q1").merge();
  studentSheet.getRange("A1").values = [[studentTitle]];
  studentSheet.getRange("A2:Q2").values = [OUTPUT_HEADERS];
  studentSheet.getRange(`A3:Q${studentGrandRow}`).values = studentRows;
  // artifact-tool can coerce digit-only strings back to numbers during export.
  // A text-returning formula plus an integer display format preserves the exact
  // identifier and prevents long student IDs from rendering in scientific notation.
  studentSheet.getRange(`E3:E${studentGrandRow}`).formulas = studentRows.map((row) => [
    `="${excelString(cleanText(row[4]))}"`,
  ]);
  for (const subtotalInfo of studentSubtotalRows) {
    studentSheet.getRange(`N${subtotalInfo.excelRow}:O${subtotalInfo.excelRow}`).formulas = [[
      `=SUBTOTAL(9,N${subtotalInfo.firstExcelRow}:N${subtotalInfo.lastExcelRow})`,
      `=SUBTOTAL(9,O${subtotalInfo.firstExcelRow}:O${subtotalInfo.lastExcelRow})`,
    ]];
  }
  studentSheet.getRange(`N${studentGrandRow}:O${studentGrandRow}`).formulas = [[
    `=SUBTOTAL(9,N3:N${studentGrandRow - 1})`,
    `=SUBTOTAL(9,O3:O${studentGrandRow - 1})`,
  ]];

  studentSheet.getRange(`A1:Q${studentGrandRow}`).format = {
    font: { fontSize: 10, typeface: "宋体" },
    verticalAlignment: "center",
    horizontalAlignment: "center",
    wrapText: true,
  };
  studentSheet.getRange(`A2:Q${studentGrandRow}`).format.borders = { preset: "all", style: "thin", color: "#000000" };
  studentSheet.getRange("A1:Q1").format = { font: { bold: true, fontSize: 15, typeface: "宋体" }, horizontalAlignment: "center", verticalAlignment: "center" };
  studentSheet.getRange("A1:Q1").format.rowHeightPx = 40;
  studentSheet.getRange("A2:Q2").format = { font: { bold: true }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true };
  studentSheet.getRange("A2:Q2").format.rowHeightPx = 48;
  studentSheet.getRange(`A3:Q${studentGrandRow}`).format.rowHeightPx = 34;
  studentSheet.getRange(`E3:E${studentGrandRow}`).setNumberFormat("0");
  studentSheet.getRange(`A3:A${studentGrandRow}`).setNumberFormat("0");
  studentSheet.getRange(`K3:K${studentGrandRow}`).setNumberFormat("0.00");
  studentSheet.getRange(`L3:L${studentGrandRow}`).setNumberFormat("0.00");
  studentSheet.getRange(`M3:M${studentGrandRow}`).setNumberFormat("0.00");
  studentSheet.getRange(`N3:N${studentGrandRow}`).setNumberFormat("0");
  studentSheet.getRange(`O3:O${studentGrandRow}`).setNumberFormat("#,##0.00");
  studentSheet.getRange(`A${studentGrandRow}:Q${studentGrandRow}`).format = { font: { bold: true }, fill: "#E2F0D9", verticalAlignment: "center", horizontalAlignment: "center" };
  applyColumnWidths(studentSheet, [50, 130, 145, 115, 125, 100, 380, 145, 160, 145, 62, 50, 62, 72, 92, 140, 62]);
  studentSheet.freezePanes.freezeRows(2);

  collegeSheet.getRange("A1:G1").merge();
  collegeSheet.getRange("A1").values = [[collegeTitle]];
  collegeSheet.getRange("A2:G2").values = [["序号", "学院", "专业班级", "教材类别", "收费标准·元/人", "实际缴纳人数", "实际缴纳金额（元）"]];
  collegeSheet.getRange(`A3:G${schoolTotalExcelRow}`).values = collegeRows;

  const studentDataEndRow = studentGrandRow - 1;
  for (const item of collegeDetailRows) {
    const collegeCriteria = `"${excelString(item.group.college)}"`;
    const classCriteria = `"${excelString(item.group.className)}"`;
    const criteria = [`'学生汇总表'!$B$3:$B$${studentDataEndRow},${collegeCriteria}`, `'学生汇总表'!$D$3:$D$${studentDataEndRow},${classCriteria}`];
    const terms = [];
    for (const isbn of item.group.isbnValues) {
      terms.push(`SUMIFS('学生汇总表'!$O$3:$O$${studentDataEndRow},${criteria.join(",")},'学生汇总表'!$H$3:$H$${studentDataEndRow},"${excelString(isbn)}")`);
    }
    for (const book of item.group.blankIsbnBooks) {
      terms.push(`SUMIFS('学生汇总表'!$O$3:$O$${studentDataEndRow},${criteria.join(",")},'学生汇总表'!$H$3:$H$${studentDataEndRow},"",'学生汇总表'!$G$3:$G$${studentDataEndRow},"${excelString(book)}")`);
    }
    const amountFormula = `=${terms.join("+") || "0"}`;
    collegeSheet.getRange(`G${item.excelRow}`).formulas = [[amountFormula]];
  }
  for (const merge of collegeMerges) {
    collegeSheet.getRange(`A${merge.start}:A${merge.end}`).merge();
    collegeSheet.getRange(`B${merge.start}:B${merge.end}`).merge();
    collegeSheet.getRange(`C${merge.totalExcelRow}:F${merge.totalExcelRow}`).merge();
    collegeSheet.getRange(`G${merge.totalExcelRow}`).formulas = [[`=SUM(G${merge.start}:G${merge.end})`]];
  }
  collegeSheet.getRange(`A${schoolTotalExcelRow}:E${schoolTotalExcelRow}`).merge();
  collegeSheet.getRange(`F${schoolTotalExcelRow}`).values = [[payerStudentIds.size]];
  collegeSheet.getRange(`G${schoolTotalExcelRow}`).formulas = [[`=SUMIF(C3:C${schoolTotalExcelRow - 1},"<>合计",G3:G${schoolTotalExcelRow - 1})`]];

  const categoryGroupReconciliation = [];
  for (const item of collegeDetailRows) {
    const actual = collegeSheet.getRange(`F${item.excelRow}:G${item.excelRow}`).values[0] ?? [];
    const actualPeople = Number(actual[0] ?? 0);
    const actualAmount = round2(Number(actual[1] ?? 0));
    const expectedPeople = item.group.ids.size;
    const expectedAmount = round2(item.group.amount);
    if (actualPeople !== expectedPeople || Math.abs(actualAmount - expectedAmount) > 0.005) {
      categoryGroupReconciliation.push({
        excelRow: item.excelRow,
        college: item.group.college,
        className: item.group.className,
        category: item.group.category,
        expectedPeople,
        actualPeople,
        expectedAmount,
        actualAmount,
      });
    }
  }
  if (categoryGroupReconciliation.length) {
    const first = categoryGroupReconciliation[0];
    throw new Error(`学院汇总表类别分组与原表复算不一致：${first.college}/${first.className}/${first.category}`);
  }

  collegeSheet.getRange(`A1:G${schoolTotalExcelRow}`).format = { font: { fontSize: 10, typeface: "宋体" }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true };
  collegeSheet.getRange(`A2:G${schoolTotalExcelRow}`).format.borders = { preset: "all", style: "thin", color: "#000000" };
  collegeSheet.getRange("A1:G1").format = { font: { bold: true, fontSize: 18, typeface: "宋体" }, horizontalAlignment: "center", verticalAlignment: "center" };
  collegeSheet.getRange("A1:G1").format.rowHeightPx = 48;
  collegeSheet.getRange("A2:G2").format = { fill: "#FFFF00", font: { bold: true }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true };
  collegeSheet.getRange("A2:G2").format.rowHeightPx = 54;
  collegeSheet.getRange(`A3:G${schoolTotalExcelRow}`).format.rowHeightPx = 25;
  collegeSheet.getRange(`E3:E${schoolTotalExcelRow}`).setNumberFormat("0.00");
  collegeSheet.getRange(`F3:F${schoolTotalExcelRow}`).setNumberFormat("#,##0");
  collegeSheet.getRange(`G3:G${schoolTotalExcelRow}`).setNumberFormat("#,##0.00");
  for (const merge of collegeMerges) collegeSheet.getRange(`C${merge.totalExcelRow}:G${merge.totalExcelRow}`).format = { font: { bold: true }, fill: "#F2F2F2", horizontalAlignment: "center", verticalAlignment: "center" };
  collegeSheet.getRange(`A${schoolTotalExcelRow}:G${schoolTotalExcelRow}`).format = { font: { bold: true }, fill: "#E2F0D9", horizontalAlignment: "center", verticalAlignment: "center" };
  applyColumnWidths(collegeSheet, [70, 155, 145, 120, 100, 120, 155]);
  collegeSheet.freezePanes.freezeRows(2);

  // Read only known formula-bearing ranges. workbook.inspect currently emits a
  // whole-workbook sidecar for large sheets even when a range is supplied.
  const formulaErrorPattern = /#REF!|#DIV\/0!|#VALUE!|#NAME\?|#N\/A/;
  const formulaErrorRanges = [
    ["学生汇总表", `E3:E${studentGrandRow}`, studentSheet.getRange(`E3:E${studentGrandRow}`).values],
    ["学生汇总表", `N3:O${studentGrandRow}`, studentSheet.getRange(`N3:O${studentGrandRow}`).values],
    ["学院汇总表", `G3:G${schoolTotalExcelRow}`, collegeSheet.getRange(`G3:G${schoolTotalExcelRow}`).values],
  ];
  const formulaErrors = [];
  for (const [sheetName, range, values] of formulaErrorRanges) {
    for (let rowIndex = 0; rowIndex < values.length; rowIndex += 1) {
      for (let columnIndex = 0; columnIndex < values[rowIndex].length; columnIndex += 1) {
        const value = String(values[rowIndex][columnIndex] ?? "");
        if (formulaErrorPattern.test(value)) formulaErrors.push({ sheetName, range, rowIndex, columnIndex, value });
      }
    }
  }
  if (formulaErrors.length) throw new Error(`生成结果存在公式错误: ${JSON.stringify(formulaErrors[0])}`);

  const sourceQuantity = round2(selectedRows.reduce((sum, row) => sum + row.quantity, 0));
  const sourceAmount = round2(selectedRows.reduce((sum, row) => sum + row.amount, 0));
  const categoryPeopleTotal = [...groupMap.values()].reduce((sum, group) => sum + group.ids.size, 0);
  const categoryGroupAudit = [...groupMap.values()]
    .map((group) => ({
      college: group.college,
      className: group.className,
      category: group.category,
      distinctStudents: group.ids.size,
      quantity: round2(group.qty),
      amount: round2(group.amount),
      mappedTextbooks: [...group.mappingKeys].sort(collator.compare),
    }))
    .sort((a, b) => collator.compare(a.college, b.college) || collator.compare(a.className, b.className) || collator.compare(a.category, b.category));
  const categoryMappingAudit = [...categoryEntries.values()]
    .map((entry) => {
      const rows = selectedRows.filter((row) => row.mappingKey === entry.mappingKey && (row.quantity > 0 || row.amount > 0));
      return {
        category: entry.category,
        book: entry.bookRaw,
        isbn: entry.isbnRaw,
        sourceDetailRows: rows.length,
        distinctStudents: new Set(rows.map((row) => row.studentId)).size,
      };
    })
    .sort((a, b) => collator.compare(a.category, b.category) || collator.compare(a.book, b.book));
  const categoriesByStudentId = new Map();
  for (const row of selectedRows) {
    if (row.quantity <= 0 && row.amount <= 0) continue;
    if (!categoriesByStudentId.has(row.studentId)) categoriesByStudentId.set(row.studentId, new Set());
    categoriesByStudentId.get(row.studentId).add(row.category);
  }
  const independentPayerStudents = categoriesByStudentId.size;
  if (independentPayerStudents !== payerStudentIds.size) throw new Error("学校独立缴纳人数复算不一致");
  const crossCategoryStudents = [...categoriesByStudentId]
    .filter(([, categories]) => categories.size > 1)
    .map(([studentId, categories]) => {
      const first = selectedRows.find((row) => row.studentId === studentId);
      return {
        studentId,
        studentName: first?.studentName ?? "",
        college: first?.college ?? "",
        className: first?.className ?? "",
        categories: [...categories].sort(collator.compare),
      };
    });
  const categoryOccurrenceExcess = categoryPeopleTotal - independentPayerStudents;
  const explainedCrossCategoryExcess = crossCategoryStudents.reduce((sum, student) => sum + student.categories.length - 1, 0);
  if (categoryOccurrenceExcess !== explainedCrossCategoryExcess) throw new Error("类别缴纳人次与跨类别学生去重校验不一致");
  const collegeAmountTotal = round2([...groupMap.values()].reduce((sum, group) => sum + group.amount, 0));
  if (Math.abs(sourceAmount - collegeAmountTotal) > 0.005) throw new Error("学院汇总金额与原表金额不一致");

  const studentTotalCheck = studentSheet.getRange(`E${studentGrandRow}:O${studentGrandRow}`).values[0];
  const collegeTotalCheck = collegeSheet.getRange(`A${schoolTotalExcelRow}:G${schoolTotalExcelRow}`).values[0];

  const audit = {
    input: inputPath,
    output: outputPath,
    classPrefix: args["all-grades"] ? null : (classPrefix || null),
    grade: gradeLabel || null,
    sourceRows: selectedRows.length,
    students: identityById.size,
    independentPayerStudents,
    textbookQuantity: sourceQuantity,
    totalAmount: sourceAmount,
    collegeCount: collegeNames.length,
    classCount: new Set(selectedRows.map((row) => `${row.college}\u0001${row.className}`)).size,
    categoryGroupCount: groupMap.size,
    categoryPayerOccurrences: categoryPeopleTotal,
    categoryPayerOccurrencesMinusIndependentStudents: categoryOccurrenceExcess,
    categoryStandards: Object.fromEntries([...standards].sort((a, b) => (a[1] - b[1]) || collator.compare(a[0], b[0]))),
    checks: {
      allBooksMapped: true,
      studentIdentitiesConsistent: true,
      detailAmountEqualsCollegeAmount: Math.abs(sourceAmount - collegeAmountTotal) <= 0.005,
      everyCategoryGroupEqualsSourceDistinctStudentsAndAmount: categoryGroupReconciliation.length === 0,
      payerCountCellsUseCompatibleVerifiedValues: true,
      studentDetailSequenceRegeneratedAscending: regeneratedSequence === selectedRows.length,
      categoryOccurrenceExcessExplainedByCrossCategoryStudents: categoryOccurrenceExcess === explainedCrossCategoryExcess,
      formulaErrors: formulaErrors.length,
      studentTotalRow: studentTotalCheck,
      collegeTotalRow: collegeTotalCheck,
      categoryMappings: categoryMappingAudit,
      categoryGroups: categoryGroupAudit,
    },
    warnings: {
      numericStudentIdRows: numericIdRows.slice(0, 100),
      skippedBlankRows: skippedBlankRows.slice(0, 100),
      detailAmountPriceDifferences: amountPriceWarnings.slice(0, 100),
      categoryStandardAmountDifferences: categoryExceptions.slice(0, 100),
      crossCategoryStudents,
    },
  };

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  const exported = await SpreadsheetFile.exportXlsx(workbook);
  await exported.save(outputPath);

  if (args.audit) {
    const auditPath = path.resolve(args.audit);
    await fs.mkdir(path.dirname(auditPath), { recursive: true });
    await fs.writeFile(auditPath, `${JSON.stringify(audit, null, 2)}\n`, "utf8");
  }

  if (args["preview-dir"]) {
    const previewDir = path.resolve(args["preview-dir"]);
    await fs.mkdir(previewDir, { recursive: true });
    const renders = [
      ["学生汇总表", `A1:Q${Math.min(studentGrandRow, 24)}`, "student-head.png"],
      ["学生汇总表", `A${Math.max(1, studentGrandRow - 18)}:Q${studentGrandRow}`, "student-tail.png"],
    ];
    if (schoolTotalExcelRow <= 220) renders.push(["学院汇总表", `A1:G${schoolTotalExcelRow}`, "college-full.png"]);
    else {
      renders.push(["学院汇总表", "A1:G60", "college-head.png"]);
      renders.push(["学院汇总表", `A${schoolTotalExcelRow - 39}:G${schoolTotalExcelRow}`, "college-tail.png"]);
    }
    for (const [sheetName, range, fileName] of renders) {
      const preview = await workbook.render({ sheetName, range, scale: 1.2, format: "png" });
      await fs.writeFile(path.join(previewDir, fileName), new Uint8Array(await preview.arrayBuffer()));
    }
  }

  console.log(JSON.stringify({
    input: audit.input,
    output: audit.output,
    classPrefix: audit.classPrefix,
    grade: audit.grade,
    sourceRows: audit.sourceRows,
    students: audit.students,
    textbookQuantity: audit.textbookQuantity,
    totalAmount: audit.totalAmount,
    collegeCount: audit.collegeCount,
    classCount: audit.classCount,
    categoryGroupCount: audit.categoryGroupCount,
    checks: {
      allBooksMapped: audit.checks.allBooksMapped,
      studentIdentitiesConsistent: audit.checks.studentIdentitiesConsistent,
      detailAmountEqualsCollegeAmount: audit.checks.detailAmountEqualsCollegeAmount,
      everyCategoryGroupEqualsSourceDistinctStudentsAndAmount: audit.checks.everyCategoryGroupEqualsSourceDistinctStudentsAndAmount,
      formulaErrors: audit.checks.formulaErrors,
    },
    warningCounts: Object.fromEntries(Object.entries(audit.warnings).map(([key, value]) => [key, value.length])),
    auditPath: args.audit ? path.resolve(args.audit) : null,
    previewDir: args["preview-dir"] ? path.resolve(args["preview-dir"]) : null,
  }, null, 2));
}

main().catch((error) => {
  console.error(`ERROR: ${error instanceof Error ? error.message : error}`);
  process.exitCode = 1;
});
