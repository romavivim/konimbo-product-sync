"use client";

import { useMemo, useState } from "react";
import * as XLSX from "xlsx";
import { applyResolvedBrandFields, BRAND_FIELDS, learnCustomerBrandSpellings } from "./brand";

const IMAGE_COLUMNS = Array.from({ length: 12 }, (_, i) => `image${i + 1}_path`);
const UPDATE_FIELDS = [
  "price",
  "title",
  "desc",
  "content",
  "features",
  "model_title",
  "product_spec",
  "product_brand",
  "product_brand_he",
  "store_category_title_he",
  "store_category_position",
  ...IMAGE_COLUMNS
];

const CUSTOMER_COLUMNS_FALLBACK = [
  "id",
  "title",
  "code",
  "price",
  "store_category_title_he",
  "store_category_position",
  "content",
  "features",
  "model_title",
  "product_spec",
  "product_brand",
  ...IMAGE_COLUMNS
];

const FAMILY_RULES = [
  ["מפוחים/שואבי עלים", ["מפוח", "שואב עלים", "שואב"]],
  ["מגזמות", ["מגזמת", "גוזם"]],
  ["חרמשים", ["חרמש"]],
  ["מסורי שרשרת", ["מסור", "שרשרת", "גיזום"]],
  ["מכסחות דשא", ["מכסחת", "כיסוח"]],
  ["רובוטי כיסוח", ["רובוט"]],
  ["טרקטורוני כיסוח", ["טרקטורון"]],
  ["מתחחות", ["מתחחת", "תיחוח"]],
  ["מכונות שטיפה", ["שטיפה", "גרניק", "לחץ"]],
  ["סוללות ומטענים", ["סוללה", "מטען"]],
  ["כלי גינון ידניים", ["מזמרה", "מרית", "מעדר", "מגרפה"]],
  ["מטאטאים", ["מטאטא"]],
  ["טוחני ענפים", ["טוחן", "מרסקת", "ענפים", "גזם"]]
];

const METRICS = [
  ["source", "מוצרים בקובץ שלכם"],
  ["customer", "מוצרים אצל הלקוח"],
  ["exact", "מק״ט זהה"],
  ["high", "ביטחון גבוה"],
  ["review", "דורש בדיקה"],
  ["new", "מוצרים חדשים"],
  ["warnings", "אזהרות"]
];

function cleanCell(value) {
  if (value === null || value === undefined) return "";
  const text = String(value).trim();
  return text.toLowerCase() === "nan" ? "" : text;
}

function normalizeCode(value) {
  let text = cleanCell(value).toUpperCase();
  if (/^\d+\.0+$/.test(text)) text = text.split(".")[0];
  return text.replace(/\s+/g, "");
}

function normalizeTitle(value) {
  let text = cleanCell(value).toUpperCase();
  ["STIGA", "סטיגה", "דגם", "לשעבר", "קודם", "חדש", "חדשה"].forEach((word) => {
    text = text.replaceAll(word.toUpperCase(), " ");
  });
  return text
    .replaceAll('ס"מ', "סמ")
    .replace(/[_\-–\u2014()"',/:+]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function extractModelTokens(value) {
  const text = cleanCell(value).toUpperCase().replaceAll('ס"מ', "סמ");
  const patterns = [/\b[A-Z]{1,6}\s*\d{1,4}\s*[A-Z]{0,4}\b/g, /\b\d{1,4}\s*[A-Z]{1,4}\b/g, /\b\d+(?:\.\d+)?\s*(?:V|W|AH|AMP|אמפר|סמ)\b/g];
  const tokens = new Set();
  patterns.forEach((pattern) => {
    for (const match of text.matchAll(pattern)) {
      const token = match[0].replace(/\s+/g, "").toUpperCase();
      if (token.length >= 2) tokens.add(token);
    }
  });
  return tokens;
}

function levenshteinRatio(a, b) {
  if (!a || !b) return 0;
  const m = a.length;
  const n = b.length;
  const dp = Array.from({ length: m + 1 }, () => Array(n + 1).fill(0));
  for (let i = 0; i <= m; i += 1) dp[i][0] = i;
  for (let j = 0; j <= n; j += 1) dp[0][j] = j;
  for (let i = 1; i <= m; i += 1) {
    for (let j = 1; j <= n; j += 1) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      dp[i][j] = Math.min(dp[i - 1][j] + 1, dp[i][j - 1] + 1, dp[i - 1][j - 1] + cost);
    }
  }
  return 1 - dp[m][n] / Math.max(m, n);
}

function modelParts(token) {
  const match = token.match(/^([A-Z]+)(\d+)/);
  return match ? [match[1], match[2]] : null;
}

function hasModelConflict(sourceTokens, customerTokens) {
  for (const sourceToken of sourceTokens) {
    const sourcePart = modelParts(sourceToken);
    if (!sourcePart) continue;
    for (const customerToken of customerTokens) {
      const customerPart = modelParts(customerToken);
      if (customerPart && sourcePart[0] === customerPart[0] && sourcePart[1] !== customerPart[1]) return true;
    }
  }
  return false;
}

function hasAccessoryConflict(sourceTitle, customerTitle) {
  const accessoryWords = ["אביזר", "מיכל", "מחזיק", "ברז", "ציר", "קסטה", "סכין", "פילטר", "חלק", "ידית", "כבל"];
  const sourceHas = accessoryWords.some((word) => sourceTitle.includes(word));
  const customerHas = accessoryWords.some((word) => customerTitle.includes(word));
  const sourceBodyOnly = sourceTitle.includes("גוף בלבד") || sourceTitle.includes("ללא סוללה") || sourceTitle.includes("ללא מטען");
  const customerBodyOnly = customerTitle.includes("גוף בלבד") || customerTitle.includes("ללא סוללה") || customerTitle.includes("ללא מטען");
  const sourceKit = sourceTitle.includes("סוללה") || sourceTitle.includes("מטען");
  const customerKit = customerTitle.includes("סוללה") || customerTitle.includes("מטען");
  return sourceHas !== customerHas || (sourceBodyOnly && customerKit && !customerBodyOnly) || (customerBodyOnly && sourceKit && !sourceBodyOnly);
}

function strongModelOverlap(sourceTokens, customerTokens) {
  return [...sourceTokens].filter((token) => customerTokens.has(token) && /[A-Z]/.test(token) && /\d/.test(token));
}

function productFamily(title) {
  const text = cleanCell(title);
  const match = FAMILY_RULES.find(([, terms]) => terms.some((term) => text.includes(term)));
  return match ? match[0] : "אחר";
}

function errorMessage(error) {
  if (!error) return "לא התקבל פירוט שגיאה מהדפדפן.";
  if (typeof error === "string") return error;
  if (error.message) return error.message;
  if (error.target?.error?.message) return error.target.error.message;
  if (error.type) return `אירוע דפדפן: ${error.type}`;
  try {
    return JSON.stringify(error);
  } catch {
    return "שגיאה לא מזוהה בקריאת הקובץ.";
  }
}

function parseWorkbook(buffer, fileName) {
  const lowerName = fileName.toLowerCase();
  const attempts = [];
  const addAttempt = (label, read) => attempts.push({ label, read });

  addAttempt("Excel binary", () => XLSX.read(buffer, { type: "array" }));

  if (lowerName.endsWith(".csv") || lowerName.endsWith(".txt") || lowerName.endsWith(".xls")) {
    const utf8Text = new TextDecoder("utf-8").decode(buffer);
    const hebrewText = new TextDecoder("windows-1255").decode(buffer);
    addAttempt("Konimbo XML/HTML table UTF-8", () => workbookFromTextTable(utf8Text));
    addAttempt("Konimbo XML/HTML table Windows Hebrew", () => workbookFromTextTable(hebrewText));
    addAttempt("UTF-8 text", () => XLSX.read(sanitizeCdata(utf8Text), { type: "string" }));
    addAttempt("Windows Hebrew text", () => XLSX.read(sanitizeCdata(hebrewText), { type: "string" }));
  }

  const errors = [];
  for (const attempt of attempts) {
    try {
      const workbook = attempt.read();
      if (!workbook.SheetNames?.length) throw new Error("לא נמצאו גיליונות בקובץ.");
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json(sheet, { defval: "", raw: false });
      if (!rows.length) throw new Error("הגיליון הראשון ריק.");
      if (!hasUsableKonimboColumns(rows)) throw new Error("הקובץ נקרא חלקית אבל לא נמצאו עמודות קונימבו בסיסיות כמו title/code/id.");
      return { rows, columns: Object.keys(rows[0]) };
    } catch (error) {
      errors.push(`${attempt.label}: ${errorMessage(error)}`);
    }
  }

  throw new Error(`לא הצלחתי לקרוא את "${fileName}". ודא שזה קובץ XLS/XLSX/CSV תקין שירד מקונימבו. פירוט: ${errors.join(" | ")}`);
}

function hasUsableKonimboColumns(rows) {
  const columns = Object.keys(rows[0] || {}).map((column) => column.trim().toLowerCase());
  const hasTitle = columns.includes("title");
  const hasCode = columns.includes("code");
  const hasId = columns.includes("id");
  if (!hasTitle || (!hasCode && !hasId)) return false;
  return rows.some((row) => cleanCell(row.title) && (cleanCell(row.code) || cleanCell(row.id)));
}

function sanitizeCdata(text) {
  return text
    .replace(/<!\[cdata\[(.*?)\]\]>/gis, "$1")
    .replace(/<!\[CDATA\[(.*?)\]\]>/gs, "$1");
}

function workbookFromTextTable(text) {
  const rows = rowsFromXmlSpreadsheet(text) || rowsFromHtmlTable(text);
  if (!rows?.length) throw new Error("לא נמצאה טבלה בתוך קובץ הטקסט/HTML.");
  const sheet = XLSX.utils.json_to_sheet(rows);
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, sheet, "Sheet1");
  return workbook;
}

function rowsFromXmlSpreadsheet(text) {
  if (!/<Workbook|<Worksheet|<Table|<Row|<Cell|<Data/i.test(text)) return null;
  const cleanText = sanitizeCdata(text);
  const parser = new DOMParser();
  const xml = parser.parseFromString(cleanText, "text/xml");
  if (xml.querySelector("parsererror")) return null;
  const rowNodes = [...xml.getElementsByTagName("Row")];
  if (!rowNodes.length) return null;
  const matrix = rowNodes
    .map((rowNode) => {
      const values = [];
      for (const cell of rowNode.getElementsByTagName("Cell")) {
        const indexAttr = cell.getAttribute("ss:Index") || cell.getAttribute("Index");
        if (indexAttr) {
          const targetIndex = Number(indexAttr) - 1;
          while (values.length < targetIndex) values.push("");
        }
        const data = cell.getElementsByTagName("Data")[0];
        values.push(cleanCell(data?.textContent || cell.textContent || ""));
      }
      return values;
    })
    .filter((row) => row.some(Boolean));
  return objectsFromMatrix(matrix);
}

function rowsFromHtmlTable(text) {
  if (!/<table|<tr|<td|<th/i.test(text)) return null;
  const cleanText = sanitizeCdata(text);
  const parser = new DOMParser();
  const doc = parser.parseFromString(cleanText, "text/html");
  const table = doc.querySelector("table");
  if (!table) return null;
  const matrix = [...table.querySelectorAll("tr")]
    .map((row) => [...row.querySelectorAll("th,td")].map((cell) => cleanCell(cell.textContent)))
    .filter((row) => row.some(Boolean));
  return objectsFromMatrix(matrix);
}

function objectsFromMatrix(matrix) {
  if (!matrix?.length) return null;
  const headerIndex = matrix.findIndex((row) => row.filter(Boolean).length >= 2);
  if (headerIndex < 0) return null;
  const headers = matrix[headerIndex].map((header, index) => cleanCell(header) || `column_${index + 1}`);
  const rows = matrix.slice(headerIndex + 1).filter((row) => row.some(Boolean));
  if (!rows.length) return null;
  return rows.map((row) =>
    Object.fromEntries(headers.map((header, index) => [header, cleanCell(row[index])]))
  );
}

function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      try {
        resolve(parseWorkbook(reader.result, file.name));
      } catch (error) {
        reject(error);
      }
    };
    reader.onerror = () => reject(reader.error || new Error("הדפדפן לא הצליח לקרוא את הקובץ."));
    reader.readAsArrayBuffer(file);
  });
}

function completenessScore(row) {
  let score = 0;
  ["content", "desc", "features", "model_title", "product_spec"].forEach((field) => {
    if (cleanCell(row[field])) score += 3;
  });
  IMAGE_COLUMNS.forEach((field) => {
    if (cleanCell(row[field])) score += 1;
  });
  ["title", "price", "store_category_title_he", "product_brand"].forEach((field) => {
    if (cleanCell(row[field])) score += 1;
  });
  return score;
}

function canonicalizeSource(rows) {
  const groups = new Map();
  rows.forEach((row, index) => {
    const enriched = { ...row, _source_row: index + 2, _code_norm: normalizeCode(row.code) };
    const key = enriched._code_norm || `blank-${index}`;
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(enriched);
  });
  const warnings = [];
  const selected = [];
  groups.forEach((group, key) => {
    const best = group.reduce((a, b) => (completenessScore(b) > completenessScore(a) ? b : a), group[0]);
    if (!key.startsWith("blank-") && group.length > 1) {
      warnings.push({
        warning_type: "duplicate_source_code",
        code: key,
        count: group.length,
        titles: group.map((row) => cleanCell(row.title)).join(" | ")
      });
    }
    selected.push(best);
  });
  return { rows: selected.sort((a, b) => a._source_row - b._source_row), warnings };
}

function prepareCustomer(rows) {
  const enriched = rows.map((row, index) => ({ ...row, _customer_row: index + 2, _code_norm: normalizeCode(row.code) }));
  const codeToCustomer = new Map();
  const groups = new Map();
  enriched.forEach((row, index) => {
    if (!row._code_norm) return;
    if (!groups.has(row._code_norm)) groups.set(row._code_norm, []);
    groups.get(row._code_norm).push({ row, index });
  });
  const warnings = [];
  groups.forEach((group, code) => {
    codeToCustomer.set(code, group[0].index);
    if (group.length > 1) {
      warnings.push({
        warning_type: "duplicate_customer_code",
        code,
        count: group.length,
        titles: group.map(({ row }) => cleanCell(row.title)).join(" | ")
      });
    }
  });
  return { rows: enriched, codeToCustomer, warnings };
}

function fuzzyCandidates(sourceRow, customerRows, usedCustomer) {
  const sourceTitle = normalizeTitle(sourceRow.title);
  const sourceTokens = extractModelTokens(sourceRow.title);
  return customerRows
    .map((customerRow, customerIndex) => {
      if (usedCustomer.has(customerIndex)) return null;
      const customerTitle = normalizeTitle(customerRow.title);
      const customerTokens = extractModelTokens(customerRow.title);
      const sharedTokens = [...sourceTokens].filter((token) => customerTokens.has(token));
      const strongShared = strongModelOverlap(sourceTokens, customerTokens);
      const conflict = hasModelConflict(sourceTokens, customerTokens) || hasAccessoryConflict(sourceTitle, customerTitle);
      const ratio = levenshteinRatio(sourceTitle, customerTitle);
      let score = ratio;
      if (strongShared.length) score += 0.12;
      else if (sharedTokens.length) score += 0.03;
      if (conflict) score -= 0.18;
      return {
        score: Math.max(0, Math.min(score, 1)),
        reason: `title_ratio=${ratio.toFixed(2)}${sharedTokens.length ? `; shared_model=${sharedTokens.join(",")}` : ""}${conflict ? "; conflict=model_or_accessory" : ""}`,
        customerIndex
      };
    })
    .filter(Boolean)
    .sort((a, b) => b.score - a.score);
}

function classifyMatches(sourceRows, customerRows, codeToCustomer) {
  const matches = [];
  const usedCustomer = new Set();
  sourceRows.forEach((sourceRow, sourceIndex) => {
    const customerIndex = sourceRow._code_norm ? codeToCustomer.get(sourceRow._code_norm) : undefined;
    if (customerIndex !== undefined) {
      matches.push({ match_type: "exact_code", confidence: 1, reason: "same normalized code", sourceIndex, customerIndex, second_confidence: 0 });
      usedCustomer.add(customerIndex);
    }
  });
  const exactSource = new Set(matches.map((match) => match.sourceIndex));
  sourceRows.forEach((sourceRow, sourceIndex) => {
    if (exactSource.has(sourceIndex)) return;
    const candidates = fuzzyCandidates(sourceRow, customerRows, usedCustomer);
    const best = candidates[0];
    const second = candidates[1]?.score || 0;
    if (!best || best.score < 0.6) {
      matches.push({ match_type: "new_product", confidence: 0, reason: "no safe customer match found", sourceIndex, customerIndex: null, second_confidence: 0 });
      return;
    }
    const sourceTokens = extractModelTokens(sourceRow.title);
    const customerTokens = extractModelTokens(customerRows[best.customerIndex].title);
    const conflict = hasModelConflict(sourceTokens, customerTokens) || hasAccessoryConflict(normalizeTitle(sourceRow.title), normalizeTitle(customerRows[best.customerIndex].title));
    const hasSharedModel = strongModelOverlap(sourceTokens, customerTokens).length > 0;
    const margin = best.score - second;
    if (best.score >= 0.86 && margin >= 0.08 && hasSharedModel && !conflict) {
      matches.push({ match_type: "high_confidence", confidence: best.score, reason: `${best.reason}; margin=${margin.toFixed(2)}`, sourceIndex, customerIndex: best.customerIndex, second_confidence: second });
      usedCustomer.add(best.customerIndex);
    } else {
      matches.push({ match_type: "needs_review", confidence: best.score, reason: `${best.reason}; margin=${margin.toFixed(2)}`, sourceIndex, customerIndex: best.customerIndex, second_confidence: second });
    }
  });
  return matches.sort((a, b) => sourceRows[a.sourceIndex]._source_row - sourceRows[b.sourceIndex]._source_row);
}

function learnCategoryMaps(sourceRows, customerRows, matches) {
  const bySourceAndFamily = new Map();
  const byFamily = new Map();
  const bySourceCategory = new Map();
  const examples = new Map();
  const bump = (map, key, category) => {
    if (!map.has(key)) map.set(key, new Map());
    map.get(key).set(category, (map.get(key).get(category) || 0) + 1);
  };
  matches.forEach((match) => {
    if (match.match_type !== "exact_code" || match.customerIndex === null) return;
    const source = sourceRows[match.sourceIndex];
    const customer = customerRows[match.customerIndex];
    const sourceCategory = cleanCell(source.store_category_title_he);
    const customerCategory = cleanCell(customer.store_category_title_he);
    if (!customerCategory) return;
    const family = productFamily(source.title);
    bump(bySourceAndFamily, `${sourceCategory}|||${family}`, customerCategory);
    bump(byFamily, family, customerCategory);
    bump(bySourceCategory, sourceCategory, customerCategory);
    examples.set(`${sourceCategory}|||${family}|||${customerCategory}`, cleanCell(source.title));
  });
  return { bySourceAndFamily, byFamily, bySourceCategory, examples };
}

function bestCategory(sourceRow, maps, customerCategories) {
  const sourceCategory = cleanCell(sourceRow.store_category_title_he);
  const family = productFamily(sourceRow.title);
  const options = [
    ["source+family", maps.bySourceAndFamily.get(`${sourceCategory}|||${family}`)],
    ["family", maps.byFamily.get(family)],
    ["source_category", maps.bySourceCategory.get(sourceCategory)]
  ];
  for (const [method, counts] of options) {
    if (!counts || !counts.size) continue;
    const total = [...counts.values()].reduce((sum, value) => sum + value, 0);
    const [category, count] = [...counts.entries()].sort((a, b) => b[1] - a[1])[0];
    const share = count / total;
    let confidence = "low";
    if (method === "source+family") confidence = share >= 0.65 || count >= 3 ? "high" : "medium";
    else if (method === "family" && count >= 2) confidence = share >= 0.45 ? "medium" : "low";
    const example = maps.examples.get(`${sourceCategory}|||${family}|||${category}`);
    return {
      sourceCategory,
      family,
      category,
      confidence,
      reason: `נלמד לפי ${family}: ${count} מתוך ${total} מוצרים קיימים${example ? `; לדוגמה: ${example}` : ""}`
    };
  }
  return {
    sourceCategory,
    family,
    category: customerCategories.includes(sourceCategory) ? sourceCategory : customerCategories[0] || "",
    confidence: "low",
    reason: "לא נמצאה דוגמה מספיק טובה אצל הלקוח; נדרשת בדיקה"
  };
}

function analyzeData(sourceInput, customerInput) {
  const source = canonicalizeSource(sourceInput.rows);
  const customer = prepareCustomer(customerInput.rows);
  const customerBrandSpellings = Object.fromEntries(
    BRAND_FIELDS.map((field) => [field, learnCustomerBrandSpellings(customer.rows, field)])
  );
  const matches = classifyMatches(source.rows, customer.rows, customer.codeToCustomer);
  const warnings = [...source.warnings, ...customer.warnings];
  const customerCategories = [...new Set(customerInput.rows.map((row) => cleanCell(row.store_category_title_he)).filter(Boolean))].sort();
  const categoryMaps = learnCategoryMaps(source.rows, customer.rows, matches);
  const counts = matches.reduce((acc, match) => ({ ...acc, [match.match_type]: (acc[match.match_type] || 0) + 1 }), {});
  const rows = matches.map((match, index) => {
    const sourceRow = source.rows[match.sourceIndex];
    const customerRow = match.customerIndex === null || match.customerIndex === undefined ? {} : customer.rows[match.customerIndex];
    const category = bestCategory(sourceRow, categoryMaps, customerCategories);
    const defaultAction = match.match_type === "exact_code" || match.match_type === "high_confidence" ? "update" : match.match_type === "new_product" ? "create" : "skip";
    return {
      row_id: String(index),
      default_action: defaultAction,
      action: defaultAction,
      match_type: match.match_type,
      confidence: match.confidence,
      reason: match.reason,
      sourceIndex: match.sourceIndex,
      customerIndex: match.customerIndex,
      source_code: cleanCell(sourceRow.code),
      source_title: cleanCell(sourceRow.title),
      source_price: cleanCell(sourceRow.price),
      customer_id: cleanCell(customerRow.id),
      customer_code: cleanCell(customerRow.code),
      customer_title: cleanCell(customerRow.title),
      customer_price: cleanCell(customerRow.price),
      update_price: true,
      update_title: ["exact_code", "high_confidence", "new_product"].includes(match.match_type),
      update_content: ["exact_code", "high_confidence", "new_product"].includes(match.match_type),
      update_images: ["exact_code", "high_confidence", "new_product"].includes(match.match_type),
      source_category: category.sourceCategory,
      product_family: category.family,
      suggested_category: category.category,
      selected_category: category.category,
      category_confidence: category.confidence,
      category_reason: category.reason
    };
  });
  return {
    sourceRows: source.rows,
    customerRows: customer.rows,
    customerColumns: customerInput.columns,
    customerBrandSpellings,
    customerCategories,
    warnings,
    rows,
    cards: {
      source: source.rows.length,
      customer: customer.rows.length,
      exact: counts.exact_code || 0,
      high: counts.high_confidence || 0,
      review: counts.needs_review || 0,
      new: counts.new_product || 0,
      warnings: warnings.length
    }
  };
}

function overlayImport(row, sourceRows, customerRows, columns, customerBrandSpellings) {
  const source = sourceRows[row.sourceIndex];
  const customer = row.action === "update" && row.customerIndex !== null && row.customerIndex !== undefined ? customerRows[row.customerIndex] : {};
  const output = {};
  columns.forEach((column) => {
    output[column] = cleanCell(customer[column]);
  });
  if (row.action === "create") output.id = "";
  UPDATE_FIELDS.forEach((field) => {
    if (BRAND_FIELDS.includes(field)) return;
    if (columns.includes(field) && cleanCell(source[field])) output[field] = cleanCell(source[field]);
  });
  applyResolvedBrandFields({
    output,
    source,
    customer,
    action: row.action,
    updateContent: row.update_content,
    columns,
    customerBrandSpellings
  });
  if (row.action === "create" && columns.includes("code")) output.code = cleanCell(source.code);
  if (row.action === "create" && columns.includes("title")) output.title = cleanCell(source.title);
  if (!row.update_price && columns.includes("price")) output.price = row.action === "update" ? cleanCell(customer.price) : "";
  if (row.action === "update" && !row.update_title && columns.includes("title")) output.title = cleanCell(customer.title);
  if (!row.update_content) {
    ["desc", "content", "features", "model_title", "product_spec", "product_brand", "product_brand_he", "store_category_title_he", "store_category_position"].forEach((field) => {
      if (columns.includes(field)) output[field] = row.action === "update" ? cleanCell(customer[field]) : "";
    });
  }
  if (!row.update_images) {
    IMAGE_COLUMNS.forEach((field) => {
      if (columns.includes(field)) output[field] = row.action === "update" ? cleanCell(customer[field]) : "";
    });
  }
  if (row.selected_category && columns.includes("store_category_title_he")) output.store_category_title_he = row.selected_category;
  return output;
}

function labelMatch(type) {
  if (type === "exact_code") return "מק״ט זהה";
  if (type === "high_confidence") return "ביטחון גבוה";
  if (type === "needs_review") return "דורש בדיקה";
  if (type === "new_product") return "מוצר חדש";
  return type;
}

function labelCategoryConfidence(value) {
  if (value === "high") return "ביטחון גבוה";
  if (value === "medium") return "ביטחון בינוני";
  if (value === "low") return "דורש בדיקה";
  return value || "";
}

export default function Home() {
  const [sourceFile, setSourceFile] = useState(null);
  const [customerFile, setCustomerFile] = useState(null);
  const [status, setStatus] = useState("ממתין לקבצים.");
  const [analysis, setAnalysis] = useState(null);
  const [activeFilter, setActiveFilter] = useState("all");
  const [search, setSearch] = useState("");

  async function analyze() {
    if (!sourceFile || !customerFile) {
      setStatus("יש לבחור גם קובץ שלכם וגם קובץ לקוח.");
      return;
    }
    setStatus("קורא קבצים ובודק התאמות בדפדפן...");
    try {
      const [sourceInput, customerInput] = await Promise.all([readWorkbook(sourceFile), readWorkbook(customerFile)]);
      setAnalysis(analyzeData(sourceInput, customerInput));
      setStatus("הבדיקה הושלמה. אפשר לסנן, לשנות החלטות ולייצא.");
    } catch (error) {
      setStatus(`שגיאה בקריאת הקבצים: ${errorMessage(error)}`);
    }
  }

  function updateRow(rowId, patch) {
    setAnalysis((current) => ({
      ...current,
      rows: current.rows.map((row) => (row.row_id === rowId ? { ...row, ...patch } : row))
    }));
  }

  function applyFamily(row) {
    setAnalysis((current) => ({
      ...current,
      rows: current.rows.map((candidate) =>
        candidate.product_family === row.product_family && candidate.action === "create" ? { ...candidate, selected_category: row.selected_category } : candidate
      )
    }));
  }

  function applyAllTitleUpdates(enabled) {
    setAnalysis((current) => ({
      ...current,
      rows: current.rows.map((row) => (row.action === "update" ? { ...row, update_title: enabled } : { ...row, update_title: true }))
    }));
  }

  function exportWorkbook() {
    if (!analysis) return;
    const columns = analysis.customerColumns?.length ? analysis.customerColumns : CUSTOMER_COLUMNS_FALLBACK;
    const exportRows = analysis.rows
      .filter((row) => row.action !== "skip")
      .filter((row) => row.action === "create" || (row.action === "update" && row.customerIndex !== null && row.customerIndex !== undefined))
      .map((row) =>
        overlayImport(
          row,
          analysis.sourceRows,
          analysis.customerRows,
          columns,
          analysis.customerBrandSpellings
        )
      );
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(exportRows, { header: columns }), "Konimbo Import");
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(analysis.rows), "Review Log");
    XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(analysis.warnings), "Warnings");
    XLSX.writeFile(workbook, `konimbo_import_${new Date().toISOString().slice(0, 10)}.xlsx`);
    setStatus("קובץ היבוא נוצר וירד למחשב.");
  }

  const visibleRows = useMemo(() => {
    if (!analysis) return [];
    const term = search.trim().toLowerCase();
    if (activeFilter === "warnings") return [];
    return analysis.rows.filter((row) => {
      if (activeFilter !== "all" && row.match_type !== activeFilter) return false;
      if (!term) return true;
      return [row.source_code, row.source_title, row.customer_code, row.customer_title, row.selected_category].join(" ").toLowerCase().includes(term);
    });
  }, [analysis, activeFilter, search]);

  return (
    <main className="app">
      <section className="topbar">
        <div>
          <h1>יישור מוצרי קונימבו</h1>
          <p>התאמת מוצרים, קטגוריות ויצוא קובץ יבוא. אפשר להעלות ישירות קובצי XLS מקונימבו, XLSX או CSV.</p>
        </div>
        <button className="primary" disabled={!analysis} onClick={exportWorkbook}>
          יצוא קובץ קונימבו
        </button>
      </section>

      <section className="notice">אין צורך להמיר ידנית ל־CSV. העלאת הקבצים, הניתוח והיצוא מתבצעים מקומית בדפדפן המשתמש, והקבצים לא נשלחים לשרת.</section>

      <section className="upload-panel">
        <label>
          <span>קובץ המוצרים שלכם</span>
          <input type="file" accept=".xls,.xlsx,.csv" onChange={(event) => setSourceFile(event.target.files?.[0] || null)} />
        </label>
        <label>
          <span>קובץ המוצרים של הלקוח</span>
          <input type="file" accept=".xls,.xlsx,.csv" onChange={(event) => setCustomerFile(event.target.files?.[0] || null)} />
        </label>
        <button className="analyze" onClick={analyze}>
          בדיקת התאמות
        </button>
        <div className="status">{status}</div>
      </section>

      {analysis && (
        <>
          <section className="summary">
            {METRICS.map(([key, label]) => (
              <div className="metric" key={key}>
                <strong>{analysis.cards[key] || 0}</strong>
                <span>{label}</span>
              </div>
            ))}
          </section>

          <section className="bulk-actions">
            <div>
              <strong>עדכון שם מוצר</strong>
              <span>הכיבוי הגורף חל רק על מוצרים קיימים. מוצרים חדשים תמיד יקבלו שם מוצר.</span>
            </div>
            <div className="bulk-buttons">
              <button type="button" onClick={() => applyAllTitleUpdates(false)}>
                כבה עדכון שמות בכל השורות
              </button>
              <button type="button" onClick={() => applyAllTitleUpdates(true)}>
                הפעל עדכון שמות בכל השורות
              </button>
            </div>
          </section>

          <section className="workspace">
            <aside className="filters">
              {[
                ["all", "כל השורות"],
                ["exact_code", "מק״ט זהה"],
                ["needs_review", "דורש בדיקה"],
                ["new_product", "מוצרים חדשים"],
                ["warnings", "אזהרות"]
              ].map(([filter, label]) => (
                <button className={`filter ${activeFilter === filter ? "active" : ""}`} key={filter} onClick={() => setActiveFilter(filter)}>
                  {label}
                </button>
              ))}
            </aside>
            <section className="list">
              <div className="list-header">
                <input type="search" placeholder="חיפוש לפי שם, מק״ט או קטגוריה" value={search} onChange={(event) => setSearch(event.target.value)} />
                <div className="row-count">{activeFilter === "warnings" ? `${analysis.warnings.length} אזהרות` : `${visibleRows.length} שורות`}</div>
              </div>
              <div className="rows">
                {activeFilter === "warnings"
                  ? analysis.warnings.map((warning, index) => (
                      <article className="warning-card" key={index}>
                        <strong>{warning.warning_type}</strong>
                        <p>
                          מק״ט: {warning.code} | כמות: {warning.count}
                        </p>
                        <p>{warning.titles}</p>
                      </article>
                    ))
                  : visibleRows.map((row) => (
                      <article
                        className={`row-card ${row.match_type === "exact_code" ? "exact" : row.match_type === "needs_review" ? "review" : "new-product"}`}
                        key={row.row_id}
                      >
                        <div className="row-grid">
                          <div className="product">
                            <span className={`badge ${row.match_type}`}>{labelMatch(row.match_type)}</span>
                            <h3>{row.source_title}</h3>
                            <dl>
                              <dt>מק״ט</dt>
                              <dd>{row.source_code}</dd>
                              <dt>מחיר</dt>
                              <dd>{row.source_price}</dd>
                              <dt>קטגוריה</dt>
                              <dd>{row.source_category || "-"}</dd>
                            </dl>
                          </div>
                          <div className="product">
                            <span className="badge">אצל הלקוח</span>
                            <h3>{row.customer_title || "לא נמצאה התאמה"}</h3>
                            <dl>
                              <dt>מק״ט</dt>
                              <dd>{row.customer_code || "-"}</dd>
                              <dt>מחיר</dt>
                              <dd>{row.customer_price || "-"}</dd>
                            </dl>
                          </div>
                          <div className="actions">
                            <select value={row.action} onChange={(event) => updateRow(row.row_id, { action: event.target.value })}>
                              <option value="update">עדכון מוצר קיים</option>
                              <option value="create">הוספה כמוצר חדש</option>
                              <option value="skip">לא לכלול ביצוא</option>
                            </select>
                            <div className="checks">
                              <label>
                                <input type="checkbox" checked={row.update_price} onChange={(event) => updateRow(row.row_id, { update_price: event.target.checked })} /> עדכון מחיר
                              </label>
                              <label>
                                <input
                                  type="checkbox"
                                  checked={row.action === "create" ? true : row.update_title}
                                  disabled={row.action === "create"}
                                  onChange={(event) => updateRow(row.row_id, { update_title: event.target.checked })}
                                />{" "}
                                עדכון שם מוצר
                              </label>
                              <label>
                                <input type="checkbox" checked={row.update_content} onChange={(event) => updateRow(row.row_id, { update_content: event.target.checked })} /> עדכון תוכן
                              </label>
                              <label>
                                <input type="checkbox" checked={row.update_images} onChange={(event) => updateRow(row.row_id, { update_images: event.target.checked })} /> עדכון תמונות
                              </label>
                            </div>
                            <div className="category-box">
                              <label>
                                <span>קטגוריה באתר הלקוח</span>
                                <select value={row.selected_category} onChange={(event) => updateRow(row.row_id, { selected_category: event.target.value })}>
                                  {analysis.customerCategories.map((category) => (
                                    <option value={category} key={category}>
                                      {category}
                                    </option>
                                  ))}
                                </select>
                              </label>
                              <button className="mini" type="button" onClick={() => applyFamily(row)}>
                                החל על דומים
                              </button>
                            </div>
                          </div>
                        </div>
                        <div className="reason">
                          <div>סיבת החלטה: {row.reason}</div>
                          <div>
                            קטגוריה מומלצת: {row.suggested_category || "-"} | {labelCategoryConfidence(row.category_confidence)} | {row.category_reason}
                          </div>
                        </div>
                      </article>
                    ))}
              </div>
            </section>
          </section>
        </>
      )}
    </main>
  );
}
