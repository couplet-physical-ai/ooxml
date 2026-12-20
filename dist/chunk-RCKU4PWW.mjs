import { registerHostI18next } from './chunk-AGLAMOAU.mjs';
import { useTranslation } from 'react-i18next';

function isEmptyPlainObject(value) {
  if (typeof value !== "object" || value === null) {
    return false;
  }
  const prototype = Object.getPrototypeOf(value);
  const plain = prototype === null || Object.getPrototypeOf(prototype) === null;
  return plain && Object.keys(value).length === 0;
}
function isMissingInstance(result) {
  return result.ready === false && isEmptyPlainObject(result.i18n);
}
var NO_FIELDS = {};
function useHostI18next() {
  const result = useTranslation();
  if (isMissingInstance(result)) {
    return null;
  }
  const { t, i18n } = result;
  return {
    t,
    i18n: typeof i18n === "object" && i18n !== null ? i18n : NO_FIELDS
  };
}
registerHostI18next(useHostI18next);
