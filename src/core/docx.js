import {
  AlignmentType,
  BorderStyle,
  Document,
  Footer,
  HeadingLevel,
  Packer,
  Paragraph,
  SimpleField,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlignTable,
  WidthType,
} from 'docx';
import { toDocumentTitle } from './cellText.js';

const FONT = {
  ascii: 'Calibri',
  hAnsi: 'Calibri',
  eastAsia: 'Microsoft YaHei',
  cs: 'Microsoft YaHei',
};

const COLORS = {
  ink: '1F2C28',
  labelInk: '263C35',
  muted: '6E756F',
  border: 'D8D0C2',
  labelFill: 'F4EFE5',
  placeholder: '9A9F99',
};

const PAGE_WIDTH = 11906;
const PAGE_HEIGHT = 16838;
const PAGE_MARGIN = 1247;
const CONTENT_WIDTH = PAGE_WIDTH - PAGE_MARGIN * 2;
const LABEL_WIDTH = 2300;
const VALUE_WIDTH = CONTENT_WIDTH - LABEL_WIDTH;

const CELL_MARGINS = {
  top: 135,
  bottom: 135,
  left: 180,
  right: 180,
};

const INNER_BORDER = { style: BorderStyle.SINGLE, size: 4, color: COLORS.border };
const OUTER_BORDER = { style: BorderStyle.SINGLE, size: 6, color: COLORS.border };

function valueParagraphs(value) {
  const isPlaceholder = value === '';
  const displayValue = isPlaceholder ? '—' : value;
  const lines = displayValue.split('\n');
  const displayLines = lines.length ? lines : [''];

  return displayLines.map((line, index) => {
    const isLastLine = index === displayLines.length - 1;
    const lineHeight = isPlaceholder ? 300 : 340;

    return new Paragraph({
      spacing: {
        before: 0,
        after: isLastLine ? 0 : 70,
        line: lineHeight,
      },
      children: line
        ? [
            new TextRun({
              text: line,
              font: FONT,
              size: 22,
              color: isPlaceholder ? COLORS.placeholder : COLORS.ink,
            }),
          ]
        : [],
    });
  });
}

function buildFieldRow(label, value) {
  const displayValue = value === '' ? '—' : value;

  return new TableRow({
    cantSplit: displayValue.length < 700,
    children: [
      new TableCell({
        width: { size: LABEL_WIDTH, type: WidthType.DXA },
        shading: { fill: COLORS.labelFill },
        margins: CELL_MARGINS,
        verticalAlign: VerticalAlignTable.CENTER,
        children: [
          new Paragraph({
            spacing: { before: 0, after: 0, line: 310 },
            children: [
              new TextRun({
                text: label,
                font: FONT,
                size: 21,
                bold: true,
                color: COLORS.labelInk,
              }),
            ],
          }),
        ],
      }),
      new TableCell({
        width: { size: VALUE_WIDTH, type: WidthType.DXA },
        margins: CELL_MARGINS,
        verticalAlign: VerticalAlignTable.CENTER,
        children: valueParagraphs(value),
      }),
    ],
  });
}

function buildFooter() {
  return new Footer({
    children: [
      new Paragraph({
        style: 'FooterText',
        alignment: AlignmentType.RIGHT,
        children: [
          new TextRun({ text: '第 ', font: FONT, size: 16, color: COLORS.muted }),
          new SimpleField('PAGE', '1'),
          new TextRun({ text: ' 页', font: FONT, size: 16, color: COLORS.muted }),
        ],
      }),
    ],
  });
}

export async function buildRecordDocx({
  record,
  columns,
  nameColumnPosition,
  skipEmpty = true,
  sourceFileName = '',
  sheetName = '',
}) {
  const rawTitle = nameColumnPosition >= 0 ? record.values[nameColumnPosition] || '' : '';
  const title = toDocumentTitle(rawTitle, record.rowNumber);

  const fields = columns
    .map((column, position) => ({
      label: column.label || `第 ${column.index} 列`,
      value: record.values[position] || '',
    }))
    .filter((field) => !skipEmpty || field.value.trim() !== '');

  if (fields.length === 0) {
    fields.push({ label: '说明', value: '—' });
  }

  const metaParts = [];
  if (sourceFileName) {
    metaParts.push(`来源：${sourceFileName}`);
  }
  if (sheetName) {
    metaParts.push(sheetName);
  }
  metaParts.push(`第 ${record.rowNumber} 行`);

  const children = [
    new Paragraph({
      heading: HeadingLevel.TITLE,
      keepNext: true,
      spacing: { before: 60, after: 100, line: 460 },
      children: [
        new TextRun({
          text: title,
          font: FONT,
          size: 40,
          bold: true,
          color: COLORS.ink,
        }),
      ],
    }),
    new Paragraph({
      keepNext: true,
      spacing: { before: 0, after: 300, line: 300 },
      children: [
        new TextRun({
          text: metaParts.join('  ·  '),
          font: FONT,
          size: 18,
          color: COLORS.muted,
        }),
      ],
    }),
    new Table({
      rows: fields.map((field) => buildFieldRow(field.label, field.value)),
      width: { size: CONTENT_WIDTH, type: WidthType.DXA },
      columnWidths: [LABEL_WIDTH, VALUE_WIDTH],
      layout: TableLayoutType.FIXED,
      borders: {
        top: OUTER_BORDER,
        bottom: OUTER_BORDER,
        left: OUTER_BORDER,
        right: OUTER_BORDER,
        insideHorizontal: INNER_BORDER,
        insideVertical: INNER_BORDER,
      },
    }),
  ];

  const document = new Document({
    title,
    subject: sourceFileName ? `${sourceFileName} · ${sheetName}` : sheetName,
    creator: '拆成单',
    description: `由 Excel 第 ${record.rowNumber} 行自动生成的 Word 记录`,
    styles: {
      default: {
        document: {
          run: {
            font: FONT,
            size: 22,
            color: COLORS.ink,
          },
          paragraph: {
            spacing: { before: 0, after: 0, line: 320 },
          },
        },
        title: {
          run: {
            font: FONT,
            size: 40,
            bold: true,
            color: COLORS.ink,
          },
          paragraph: {
            spacing: { before: 60, after: 100, line: 460 },
          },
        },
      },
      paragraphStyles: [
        {
          id: 'FooterText',
          name: 'Footer Text',
          basedOn: 'Normal',
          run: {
            font: FONT,
            size: 16,
            color: COLORS.muted,
          },
          paragraph: {
            spacing: { before: 0, after: 0 },
          },
        },
      ],
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: PAGE_WIDTH,
              height: PAGE_HEIGHT,
            },
            margin: {
              top: PAGE_MARGIN,
              right: PAGE_MARGIN,
              bottom: PAGE_MARGIN,
              left: PAGE_MARGIN,
              header: 520,
              footer: 520,
            },
          },
        },
        footers: {
          default: buildFooter(),
        },
        children,
      },
    ],
  });

  return Packer.toBuffer(document);
}

