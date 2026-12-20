import { localPreference } from './chunk-T6EMGSYR.js';

// src/xlsx/csv-preferences.ts
var CSV_DEFAULTS = {
  leadingZeros: true,
  longNumbers: true,
  scientific: true,
  letterDates: true,
  reportConversions: true
}, CSV_OPTION_KEYS = Object.keys(CSV_DEFAULTS).filter(
  (key) => Object.hasOwn(CSV_DEFAULTS, key)
), preference = localPreference("ooxml.xlsx.csvImport", (value) => {
  let options = { ...CSV_DEFAULTS };
  if (value && typeof value == "object")
    for (let [key, stored] of Object.entries(value)) {
      let option = CSV_OPTION_KEYS.find((candidate) => candidate === key);
      option && typeof stored == "boolean" && (options[option] = stored);
    }
  return options;
}), readCsvPreferences = preference.get, writeCsvPreferences = preference.set;
function csvImportOptions() {
  let { reportConversions, ...conversions } = readCsvPreferences();
  return { conversions, reportConversions };
}

export { CSV_DEFAULTS, CSV_OPTION_KEYS, csvImportOptions, readCsvPreferences, writeCsvPreferences };
