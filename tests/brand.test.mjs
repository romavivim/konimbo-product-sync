import test from "node:test";
import assert from "node:assert/strict";

import { learnCustomerBrandSpellings, resolveTargetBrand } from "../app/brand.js";

test("learns the spelling used most often by the customer site", () => {
  const spellings = learnCustomerBrandSpellings(
    [
      { product_brand: "STIGA" },
      { product_brand: "STIGA" },
      { product_brand: "Stiga" }
    ],
    "product_brand"
  );

  assert.equal(spellings.get("STIGA"), "STIGA");
});

test("keeps the exact customer spelling for an existing product", () => {
  const result = resolveTargetBrand({
    sourceBrand: "Stiga",
    customerBrand: "STIGA",
    action: "update",
    updateContent: true,
    customerSpellings: new Map([["STIGA", "STIGA"]])
  });

  assert.equal(result, "STIGA");
});

test("uses the customer site's canonical spelling for a new product", () => {
  const result = resolveTargetBrand({
    sourceBrand: "Stiga",
    customerBrand: "",
    action: "create",
    updateContent: true,
    customerSpellings: new Map([["STIGA", "STIGA"]])
  });

  assert.equal(result, "STIGA");
});

test("does not add a brand to a new product when content updates are disabled", () => {
  const result = resolveTargetBrand({
    sourceBrand: "Stiga",
    customerBrand: "",
    action: "create",
    updateContent: false,
    customerSpellings: new Map([["STIGA", "STIGA"]])
  });

  assert.equal(result, "");
});
