import { normalizeCellText } from './cellText.js';

const INVALID_FILENAME_CHARACTERS = /[<>:"/\\|?*\u0000-\u001F\u007F]+/g;
const WINDOWS_RESERVED_NAMES = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;
export const MAX_FILENAME_BASE_LENGTH = 72;

export function truncateCodePoints(text, maxLength) {
  const characters = Array.from(text);
  return characters.length > maxLength ? characters.slice(0, maxLength).join('').trimEnd() : text;
}

export function sanitizeFileBase(value, rowNumber = 1) {
  let base = normalizeCellText(value)
    .replace(/\s+/g, ' ')
    .replace(/\.docx$/i, '')
    .replace(INVALID_FILENAME_CHARACTERS, '_')
    .replace(/^\.+/, '')
    .replace(/[. ]+$/g, '')
    .trim();

  if (!base) {
    base = `记录_${rowNumber}`;
  }

  if (WINDOWS_RESERVED_NAMES.test(base.split('.')[0])) {
    base = `_${base}`;
  }

  base = truncateCodePoints(base, MAX_FILENAME_BASE_LENGTH).replace(/[. ]+$/g, '');
  return base || `记录_${rowNumber}`;
}

export function createFileAllocator() {
  const usedNames = new Set();

  return function allocateFile(value, rowNumber) {
    const base = sanitizeFileBase(value, rowNumber);
    let candidate = base;
    let suffixNumber = 2;

    while (usedNames.has(candidate.toLocaleLowerCase('en-US'))) {
      const suffix = `_${suffixNumber}`;
      const shortened = truncateCodePoints(base, MAX_FILENAME_BASE_LENGTH - suffix.length)
        .replace(/[. ]+$/g, '');
      candidate = `${shortened}${suffix}`;
      suffixNumber += 1;
    }

    usedNames.add(candidate.toLocaleLowerCase('en-US'));
    return {
      baseName: candidate,
      fileName: `${candidate}.docx`,
    };
  };
}

export function sourceBaseNameFromFile(fileName) {
  const withoutExtension = String(fileName || '').replace(/\.xlsx$/i, '');
  return sanitizeFileBase(withoutExtension, 1) || '拆分结果';
}

