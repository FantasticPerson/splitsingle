import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';

const rootDir = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const outputDir = path.join(rootDir, 'examples');
const outputPath = path.join(outputDir, '客户档案示例.xlsx');

const workbook = new ExcelJS.Workbook();
workbook.creator = '拆成单';
workbook.created = new Date(2026, 11, 21);

function styleSheet(worksheet, widths) {
  worksheet.views = [{ state: 'frozen', ySplit: 1 }];
  worksheet.autoFilter = {
    from: { row: 1, column: 1 },
    to: { row: 1, column: widths.length },
  };

  widths.forEach((width, index) => {
    worksheet.getColumn(index + 1).width = width;
  });

  const header = worksheet.getRow(1);
  header.height = 28;
  header.eachCell((cell) => {
    cell.font = { name: 'Microsoft YaHei', size: 10.5, bold: true, color: { argb: 'FFFDF8F0' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF173F35' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
    cell.border = {
      bottom: { style: 'thin', color: { argb: 'FF0F2C25' } },
    };
  });

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) {
      return;
    }
    row.height = 25;
    row.eachCell({ includeEmpty: true }, (cell, columnNumber) => {
      cell.font = { name: 'Microsoft YaHei', size: 10, color: { argb: 'FF233029' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: columnNumber === widths.length };
      cell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: rowNumber % 2 === 0 ? 'FFFFFFFF' : 'FFFBF8F1' },
      };
      cell.border = {
        bottom: { style: 'hair', color: { argb: 'FFE5DED0' } },
      };
    });
  });

  worksheet.getRow(1).eachCell((cell) => {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF173F35' } };
  });
}

const team = workbook.addWorksheet('团队档案');
team.addRow(['姓名', '部门', '职位', '手机', '邮箱', '入职日期', '办公地点', '备注']);
const teamRows = [
  ['林知夏', '内容中心', '主编', '13800001201', 'zhixia.lin@example.com', new Date(2024, 2, 18), '上海 · 徐汇', '负责公众号深度栏目，偏好上午沟通'],
  ['周予安', '视频中心', '编导', '13800001202', 'yuan.zhou@example.com', new Date(2023, 10, 6), '杭州 · 滨江', '有外拍任务时提前一天确认器材'],
  ['陈星野', '品牌合作', '客户经理', '13800001203', 'xingye.chen@example.com', new Date(2025, 0, 13), '上海 · 静安', '华东区重点客户对接人'],
  ['苏禾', '产品设计', '视觉设计师', '13800001204', 'he.su@example.com', new Date(2024, 6, 22), '远程办公', '海报与信息图设计'],
  ['沈清和', '技术研发', '前端工程师', '13800001205', 'qinghe.shen@example.com', new Date(2022, 8, 5), '南京 · 建邺', '负责工具站与内部效率平台'],
  ['许南乔', '内容中心', '内容运营', '13800001206', 'nanqiao.xu@example.com', new Date(2025, 3, 7), '上海 · 徐汇', '负责选题库与作者排期；\n周二、周四驻公司'],
  ['顾云舟', '商务拓展', '渠道经理', '13800001207', 'yunzhou.gu@example.com', new Date(2023, 5, 19), '深圳 · 南山', '大湾区渠道合作'],
  ['唐若溪', '人力资源', 'HRBP', '13800001208', 'ruoxi.tang@example.com', new Date(2024, 9, 28), '上海 · 静安', '负责内容与设计团队招聘'],
];
team.addRows(teamRows);
team.getColumn(6).numFmt = 'yyyy-mm-dd';
styleSheet(team, [12, 14, 16, 16, 28, 14, 16, 38]);
team.getRow(7).height = 42;

const events = workbook.addWorksheet('活动名单');
events.addRow(['姓名', '活动名称', '场次', '报名时间', '备注']);
const eventRows = [
  ['林知夏', '年度选题共创会', '上午场', new Date(2026, 11, 28, 9, 30), '负责开场分享'],
  ['周予安', '年度选题共创会', '上午场', new Date(2026, 11, 28, 9, 42), ''],
  ['苏禾', '年度选题共创会', '下午场', new Date(2026, 11, 28, 13, 15), '携带视觉样张'],
  ['许南乔', '年度选题共创会', '下午场', new Date(2026, 11, 28, 13, 26), '需要靠前座位\n方便记录'],
  ['顾云舟', '年度选题共创会', '线上场', new Date(2026, 11, 29, 10, 0), '深圳远程参加'],
];
events.addRows(eventRows);
events.getColumn(4).numFmt = 'yyyy-mm-dd hh:mm';
styleSheet(events, [12, 24, 12, 20, 28]);
events.getRow(5).height = 40;

await fs.mkdir(outputDir, { recursive: true });
await workbook.xlsx.writeFile(outputPath);
console.log(`示例表格已生成：${outputPath}`);

