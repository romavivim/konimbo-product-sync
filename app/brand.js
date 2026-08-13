export const BRAND_FIELDS = ["product_brand", "product_brand_he"];

function cleanBrand(value) {
  if (value === null || value === undefined) return "";
  const text = String(value).trim();
  return text.toLowerCase() === "nan" ? "" : text;
}

function normalizeBrand(value) {
  return cleanBrand(value).normalize("NFKC").replace(/\s+/g, " ").toUpperCase();
}

export function learnCustomerBrandSpellings(rows, field) {
  const variantsByBrand = new Map();

  rows.forEach((row) => {
    const spelling = cleanBrand(row[field]);
    const key = normalizeBrand(spelling);
    if (!key) return;

    if (!variantsByBrand.has(key)) variantsByBrand.set(key, new Map());
    const variants = variantsByBrand.get(key);
    variants.set(spelling, (variants.get(spelling) || 0) + 1);
  });

  return new Map(
    [...variantsByBrand.entries()].map(([key, variants]) => {
      const [preferredSpelling] = [...variants.entries()].sort((a, b) => b[1] - a[1])[0];
      return [key, preferredSpelling];
    })
  );
}

export function resolveTargetBrand({
  sourceBrand,
  customerBrand,
  action,
  updateContent,
  customerSpellings
}) {
  const existingSpelling = cleanBrand(customerBrand);
  if (action === "update" && existingSpelling) return existingSpelling;
  if (!updateContent) return action === "update" ? existingSpelling : "";

  const sourceSpelling = cleanBrand(sourceBrand);
  const key = normalizeBrand(sourceSpelling);
  return customerSpellings.get(key) || sourceSpelling;
}

export function applyResolvedBrandFields({
  output,
  source,
  customer,
  action,
  updateContent,
  columns,
  customerBrandSpellings
}) {
  BRAND_FIELDS.forEach((field) => {
    if (!columns.includes(field)) return;
    output[field] = resolveTargetBrand({
      sourceBrand: source[field],
      customerBrand: customer[field],
      action,
      updateContent,
      customerSpellings: customerBrandSpellings[field]
    });
  });

  return output;
}
