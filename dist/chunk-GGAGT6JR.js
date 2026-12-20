import { mailMergeXlsx, mailMergeDelimitedChunks, selectMailMergeRecipients } from 'ooxml-core/docx/mail-merge';

// src/docx/mailings/recipient-data.ts
var RECIPIENT_LIMITS = {
  delimitedBytes: 32 * 1024 * 1024,
  workbookBytes: 20 * 1024 * 1024,
  records: 1e5,
  fields: 255,
  cells: 4e6,
  characters: 32 * 1024 * 1024,
  valueLength: 16384
}, DATA_LIMITS = {
  maxFields: RECIPIENT_LIMITS.fields,
  maxRecords: RECIPIENT_LIMITS.records,
  maxCells: RECIPIENT_LIMITS.cells,
  maxCharacters: RECIPIENT_LIMITS.characters,
  maxValueLength: RECIPIENT_LIMITS.valueLength
}, CHUNK_BYTES = 1024 * 1024;
async function* fileTextChunks(file, size = CHUNK_BYTES) {
  let decoder = new TextDecoder();
  for (let start = 0; start < file.size; start += size) {
    let bytes = await file.slice(start, start + size).arrayBuffer();
    yield decoder.decode(bytes, { stream: true });
  }
  let rest = decoder.decode();
  rest && (yield rest);
}
async function readRecipientFile(file, csvDelimiter = "auto") {
  let name = file.name.toLowerCase();
  if (name.endsWith(".xlsx")) {
    if (file.size > RECIPIENT_LIMITS.workbookBytes)
      throw new RangeError("Recipient workbook exceeds 20 MiB.");
    return checkedFields(
      await mailMergeXlsx(await file.arrayBuffer(), {
        dataLimits: DATA_LIMITS,
        limits: {
          maxInputBytes: RECIPIENT_LIMITS.workbookBytes,
          maxPartBytes: 128 * 1024 * 1024,
          maxTotalBytes: 192 * 1024 * 1024,
          maxParts: 512,
          maxXmlElements: 2e6
        }
      }).read()
    );
  }
  if (name.endsWith(".csv") || name.endsWith(".tsv")) {
    if (file.size > RECIPIENT_LIMITS.delimitedBytes)
      throw new RangeError("Recipient file exceeds 32 MiB.");
    let delimiter = name.endsWith(".tsv") ? "	" : csvDelimiter;
    return checkedFields(
      await mailMergeDelimitedChunks(() => fileTextChunks(file), {
        dataLimits: DATA_LIMITS,
        ...delimiter === "auto" ? {} : { delimiter }
      }).read()
    );
  }
  throw new TypeError("Unsupported recipient file type.");
}
function checkField(field) {
  if (typeof field != "string" || !field.trim() || field.length > 128 || /[\u0000-\u001f\uE000\uE001]/.test(field))
    throw new TypeError("Invalid recipient field name.");
}
function checkedFields(data) {
  for (let field of data.fields ?? []) checkField(field);
  return data;
}
function recipientValue(value) {
  return value === null || typeof value == "string" || typeof value == "boolean" || typeof value == "number" && Number.isFinite(value) || value instanceof Date && Number.isFinite(value.getTime());
}
function snapshotRecipients(input) {
  let { records, fields } = input;
  if (!Array.isArray(records) || records.length > DATA_LIMITS.maxRecords)
    throw new RangeError("Invalid recipient count.");
  let names = /* @__PURE__ */ new Set(), characters = 0, cells = 0, addField = (field) => {
    if (checkField(field), names.add(field), names.size > DATA_LIMITS.maxFields) throw new RangeError("Too many recipient fields.");
  };
  if (fields !== void 0) {
    if (!Array.isArray(fields) || fields.length > DATA_LIMITS.maxFields)
      throw new RangeError("Invalid recipient field count.");
    for (let field of fields) addField(field);
  }
  return { records: records.map((record) => {
    if (!record || typeof record != "object" || Array.isArray(record))
      throw new TypeError("Invalid recipient.");
    let values = [];
    for (let field in record) {
      if (!Object.hasOwn(record, field)) continue;
      if (addField(field), ++cells > DATA_LIMITS.maxCells) throw new RangeError("Too many recipient values.");
      let value = record[field];
      if (!recipientValue(value)) throw new TypeError("Invalid recipient value.");
      if (typeof value == "string" && (characters += value.length, value.length > DATA_LIMITS.maxValueLength || characters > DATA_LIMITS.maxCharacters))
        throw new RangeError("Recipient text exceeds the size limit.");
      values.push([field, value instanceof Date ? new Date(value.getTime()) : value]);
    }
    return Object.fromEntries(values);
  }), fields: [...names] };
}
function allRecipients() {
  return { excluded: /* @__PURE__ */ new Set(), filter: "", filterField: "", sortField: "", descending: false };
}
function recipientText(record, field) {
  let value = Object.hasOwn(record, field) ? record[field] : null;
  return value instanceof Date ? value.toISOString() : String(value ?? "");
}
function recipientMatches(record, fields, term, locale) {
  return fields.some(
    (field) => recipientText(record, field).toLocaleLowerCase(locale).includes(term)
  );
}
function selectedRecipients(data, settings, locale, showExcluded = false) {
  let { excluded, filter, filterField, sortField, descending } = settings, term = filter.trim().toLocaleLowerCase(locale), fields = filterField ? [filterField] : data.fields ?? [], collator = new Intl.Collator(locale, { numeric: true }), direction = descending ? -1 : 1;
  return selectMailMergeRecipients(data, {
    filter: (record) => (showExcluded || !excluded.has(record)) && (!term || recipientMatches(record, fields, term, locale)),
    ...sortField && {
      sort: (left, right) => direction * collator.compare(recipientText(left, sortField), recipientText(right, sortField))
    }
  });
}

export { allRecipients, readRecipientFile, recipientMatches, recipientText, selectedRecipients, snapshotRecipients };
