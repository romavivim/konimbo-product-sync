import test from "node:test";
import assert from "node:assert/strict";
import * as XLSX from "xlsx";

import {
  applyResolvedBrandFields,
  BRAND_FIELDS,
  learnCustomerBrandSpellings
} from "../app/brand.js";

test("preserves customer brand spelling in a representative workbook export", () => {
  const customerSheet = XLSX.utils.json_to_sheet([
    { code: "existing-1", product_brand: "STIGA", product_brand_he: "סטיגה" },
    { code: "existing-2", product_brand: "STIGA", product_brand_he: "סטיגה" },
    { code: "existing-3", product_brand: "Stiga", product_brand_he: "סטיגה" }
  ]);
  const customerRows = XLSX.utils.sheet_to_json(customerSheet, { defval: "" });
  const customerBrandSpellings = Object.fromEntries(
    BRAND_FIELDS.map((field) => [field, learnCustomerBrandSpellings(customerRows, field)])
  );

  const existingOutput = applyResolvedBrandFields({
    output: {},
    source: { product_brand: "Stiga", product_brand_he: "STIGA" },
    customer: customerRows[0],
    action: "update",
    updateContent: true,
    columns: BRAND_FIELDS,
    customerBrandSpellings
  });
  const newOutput = applyResolvedBrandFields({
    output: {},
    source: { product_brand: "Stiga", product_brand_he: "סטיגה" },
    customer: {},
    action: "create",
    updateContent: true,
    columns: BRAND_FIELDS,
    customerBrandSpellings
  });

  assert.deepEqual(existingOutput, {
    product_brand: "STIGA",
    product_brand_he: "סטיגה"
  });
  assert.deepEqual(newOutput, {
    product_brand: "STIGA",
    product_brand_he: "סטיגה"
  });
});
