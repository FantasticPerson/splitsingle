const CONTROL_CHARACTERS = /[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g;

function pad2(value) {
  return String(value).padStart(2, '0');
}

function formatDate(value) {
  if (Number.isNaN(value.getTime())) {
    return '';
  }

  const date = `${value.getFullYear()}-${pad2(value.getMonth() + 1)}-${pad2(value.getDate())}`;
  const hasTime = value.getHours() !== 0 || value.getMinutes() !== 0 || value.getSeconds() !== 0;

  if (!hasTime) {
    return date;
  }

  const time = `${pad2(value.getHours())}:${pad2(value.getMinutes())}`;
  return value.getSeconds() === 0 ? `${date} ${time}` : `${date} ${time}:${pad2(value.getSeconds())}`;
}

function rawToText(value) {
  if (value === null || value === undefined) {
    return '';
  }

  if (typeof value === 'string') {
    return value;
  }

  if (typeof value === 'number') {
    return Number.isFinite(value) ? String(Object.is(value, -0) ? 0 : value) : '';
  }

  if (typeof value === 'boolean') {
    return value ? 'TRUE' : 'FALSE';
  }

  if (value instanceof Date) {
    return formatDate(value);
  }

  if (typeof value === 'object') {
    if (Array.isArray(value.richText)) {
      return value.richText.map((part) => part?.text ?? '').join('');
    }

    if ('hyperlink' in value) {
      return rawToText(value.text ?? value.hyperlink);
    }

    if ('formula' in value || 'sharedFormula' in value) {
      return rawToText(value.result);
    }

    if ('error' in value) {
      const error = String(value.error ?? '');
      return error.startsWith('#') ? error : `#${error}`;
    }

    if ('text' in value) {
      return rawToText(value.text);
    }
  }

  return String(value);
}

export function normalizeCellText(value) {
  return rawToText(value)
    .replace(/\r\n?/g, '\n')
    .replace(/\t/g, '  ')
    .replace(/\u00A0/g, ' ')
    .replace(CONTROL_CHARACTERS, '')
    .trim();
}

export function toCellText(value) {
  return normalizeCellText(value);
}

export function toDocumentTitle(value, rowNumber, maxLength = 120) {
  const compact = normalizeCellText(value).replace(/\s+/g, ' ').trim();
  if (!compact) {
    return `记录 ${rowNumber}`;
  }

  const characters = Array.from(compact);
  return characters.length > maxLength ? `${characters.slice(0, maxLength).join('')}…` : compact;
}

