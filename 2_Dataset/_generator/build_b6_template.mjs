// Called by build_b6_template.py. Author only supplemental sheets with Artifact Tool.
import fs from 'node:fs/promises';
import path from 'node:path';
import { Workbook, SpreadsheetFile } from '@oai/artifact-tool';

const dir = process.argv[2];
const meta = JSON.parse(await fs.readFile(path.join(dir, 'input.json'), 'utf8'));
const wb = Workbook.create();
const navy = '#203864', grey = '#F3F5F9', ink = '#25364A', line = '#D5DCE5';
const names = ['Dashboard', 'Data_Dash', 'Cai_dat', 'Brief', 'PV_Dash', 'Huong_dan_B6'];
const sheets = Object.fromEntries(names.map(n => [n, wb.worksheets.add(n)]));
const put = (s, cell, val) => s.getRange(cell).values = [[val]];
function base(s, region) {
  s.showGridLines = false;
  s.getRange(region).format.font = { name: 'Arial', size: 10, color: ink };
  s.getRange(region).format.rowHeight = 22;
  s.getRange(region).format.verticalAlignment = 'center';
}
function merge(s, range, text, fill = null) {
  s.mergeCells(range);
  const r = s.getRange(range);
  r.values = [[text]];
  if (fill) r.format.fill = fill;
}
function title(s, range, text) {
  merge(s, range, text, navy);
  s.getRange(range).format.font = { name: 'Arial', size: 18, bold: true, color: '#FFFFFF' };
  s.getRange(range).format.rowHeight = 34;
}
function header(s, range) {
  s.getRange(range).format.fill = navy;
  s.getRange(range).format.font = { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' };
  s.getRange(range).format.wrapText = true;
}
function box(s, range) {
  s.getRange(range).format.fill = '#FFFFFF';
  s.getRange(range).format.borders = { preset: 'outside', style: 'thin', color: line };
}

const dash = sheets.Dashboard;
base(dash, 'A1:X54');
dash.tabColor = navy;
dash.getRange('A1:X54').format.fill = grey;
dash.getRange('A1:X54').format.columnWidth = 10;
dash.getRange('A1:A54').format.columnWidth = 2;
dash.getRange('T1:T54').format.columnWidth = 2;
title(dash, 'B2:S2', 'MCI Mart · Dashboard bán hàng 2025');
merge(dash, 'B3:S3', 'KHUNG THỰC HÀNH · Điền công thức và dựng biểu đồ trong buổi học. Hướng dẫn: Huong_dan_B6.');
dash.getRange('B3:S3').format.font.size = 9;
const labels = ['DOANH THU', 'SỐ ĐƠN', 'GIÁ TRỊ ĐƠN TB (AOV)', 'BIÊN LỢI NHUẬN GỘP', 'TĂNG TRƯỞNG SO CÙNG KỲ', 'KHÁCH HOẠT ĐỘNG'];
const cols = [['B','D'],['E','G'],['H','J'],['K','M'],['N','P'],['Q','S']];
const formats = ['#,##0.0,," tr"', '#,##0', '#,##0', '0.0%', '0.0%', '#,##0'];
cols.forEach(([a,b], k) => {
  box(dash, `${a}5:${b}11`);
  merge(dash, `${a}5:${b}5`, labels[k]);
  dash.getRange(`${a}5:${b}5`).format.font = { name:'Arial', size:8, bold:true, color:ink };
  dash.getRange(`${a}5:${b}5`).format.wrapText = true;
  merge(dash, `${a}6:${b}7`, null);
  dash.getRange(`${a}6:${b}7`).setNumberFormat(formats[k]);
  dash.getRange(`${a}6:${b}7`).format.font = { name:'Arial', size:22, bold:true, color:navy };
  for (const r of [8,9,10,11]) merge(dash, `${a}${r}:${b}${r}`, null);
  dash.getRange(`${a}9:${b}9`).setNumberFormat('"Mức đạt "0.0%');
  dash.getRange(`${a}5:${b}11`).format.horizontalAlignment = 'center';
});
dash.getRange('B5:S5').format.rowHeight = 30;
dash.getRange('B11:S11').format.rowHeight = 26;
merge(dash, 'B13:S13', 'XU HƯỚNG', navy); header(dash, 'B13:S13');
merge(dash, 'B31:S31', 'CHI TIẾT', navy); header(dash, 'B31:S31');
for (const [range, head, text] of [
  ['B15:J28','B15:J16','Đặt PivotChart Line: doanh thu theo ngày'],
  ['K15:S28','K15:S16','Đặt Combo: thực tế và target theo tháng'],
  ['B33:G47','B33:G35','Đặt Waterfall: chênh lệch theo cửa hàng'],
  ['H33:M47','H33:M35','Đặt Bar: Top 5 sản phẩm'],
  ['N33:S47','N33:S35','Đặt Map hoặc Bar: doanh thu theo thành phố'],
  ['U5:X14','U5:X7','Đặt Slicer Tháng'],
  ['U17:X26','U17:X19','Đặt Slicer Miền'],
]) {
  box(dash, range); merge(dash, head, text);
  dash.getRange(head).format.wrapText = true;
  dash.getRange(head).format.horizontalAlignment = 'center';
  dash.getRange(head).format.font.color = '#68788B';
}
merge(dash, 'B50:S51', 'Ô trống trong thẻ: hàng 6 giá trị · hàng 8 target · hàng 9 mức đạt · hàng 10 trạng thái · hàng 11 sparkline.');
dash.getRange('B50:S51').format.wrapText = true;

const dd = sheets.Data_Dash;
base(dd, 'A1:I55');
dd.getRange('A1:I55').format.columnWidth = 18;
dd.getRange('A1:A55').format.columnWidth = 24;
title(dd, 'A1:I1', 'Data_Dash · Khung lấy số từ Data Model');
merge(dd, 'A2:I2', 'Điền CUBEVALUE và công thức ở các ô trống. Các nhãn và danh mục đã có sẵn.');
dd.getRange('A3:E3').values = [['KPI','Giá trị','Target','Mức đạt','Trạng thái']]; header(dd,'A3:E3');
dd.getRange('A4:A9').values = ['Doanh thu','Số đơn','AOV','GM%','YoY','Khách hoạt động'].map(v=>[v]);
dd.getRange('B4:C9').setNumberFormat('#,##0');
dd.getRange('B7:C8').setNumberFormat('0.0%');
dd.getRange('D4:D9').setNumberFormat('0.0%');
dd.getRange('E1:E55').format.columnWidth = 22;
merge(dd,'A11:I11','Theo tháng · nguồn cho sparkline T1–T4');
dd.getRange('A12:I12').values = [['Tháng','Doanh thu','Target','Mức đạt','Số đơn','AOV','GM%','YoY','Khách hoạt động']]; header(dd,'A12:I12');
dd.getRange('A13:A16').values = [[1],[2],[3],[4]];
dd.getRange('B13:I16').setNumberFormat('#,##0');
dd.getRange('D13:D16').setNumberFormat('0.0%');
dd.getRange('G13:H16').setNumberFormat('0.0%');
merge(dd,'A19:I19','Waterfall · chênh lệch theo cửa hàng');
dd.getRange('A20:C20').values = [['Mã','Cửa hàng','Chênh lệch vs target']]; header(dd,'A20:C20');
dd.getRange('A21:B32').values = meta.stores;
put(dd,'B33','Tổng'); dd.getRange('C21:C33').setNumberFormat('#,##0');
dd.getRange('B1:B55').format.columnWidth = 26;
dd.getRange('C1:C55').format.columnWidth = 26;
merge(dd,'A36:I36','Doanh thu theo thành phố');
dd.getRange('A37:B37').values = [['Thành phố','Doanh thu']]; header(dd,'A37:B37');
dd.getRange('A38:A46').values = meta.cities;
dd.getRange('B38:B46').setNumberFormat('#,##0');
merge(dd,'A52:I52','Tiêu đề chart · viết kết luận sau khi đối soát dữ liệu');
dd.freezePanes.freezeRows(3);

const cfg = sheets.Cai_dat;
base(cfg,'A1:H22');
cfg.getRange('A1:A22').format.columnWidth = 36;
cfg.getRange('B1:C22').format.columnWidth = 15;
cfg.getRange('D1:D22').format.columnWidth = 72;
title(cfg,'A1:D1','Cài đặt · Target và ngưỡng RAG');
for (const [cell,val] of Object.entries(meta.settings)) if (cell !== 'A1') put(cfg,cell,val);
cfg.getRange('D2:D19').format.wrapText = true;
for (const r of [2,17,18,19]) {
  merge(cfg,`A${r}:D${r}`,meta.settings[`A${r}`]);
  cfg.getRange(`A${r}:D${r}`).format.wrapText = true;
  cfg.getRange(`A${r}:D${r}`).format.rowHeight = 34;
}
header(cfg,'A4:D4'); header(cfg,'A12:D12');
cfg.getRange('C5:C9').format.fill = '#FFF2CC';
cfg.getRange('C13:C14').format.fill = '#FFF2CC';
cfg.getRange('C5:C6').setNumberFormat('#,##0');
cfg.getRange('C7:C8').setNumberFormat('0%');
cfg.getRange('C9').setNumberFormat('#,##0');
cfg.getRange('C13:C14').setNumberFormat('0%');
cfg.getRange('A5:D9').format.rowHeight = 40;

const brief = sheets.Brief;
base(brief,'A1:C22');
brief.getRange('A1:A22').format.columnWidth = 34;
brief.getRange('B1:B22').format.columnWidth = 45;
brief.getRange('C1:C22').format.columnWidth = 85;
title(brief,'A1:C1','Brief dashboard · Bạn điền');
merge(brief,'A2:C2','Hoàn thành brief trước khi dựng chart. Mỗi visual cần trả lời một câu hỏi đo lường được.');
brief.getRange('A4:C4').values = [['Mục','Gợi ý','Nội dung của bạn']]; header(brief,'A4:C4');
for (const [r,a,b] of [[5,'Người xem','Ai xem, trong cuộc họp nào?'],[6,'Câu hỏi 1','Chỉ số · chiều · thời gian · mốc so sánh'],[7,'Câu hỏi 2',''],[8,'Câu hỏi 3',''],[9,'Câu hỏi 4',''],[10,'Câu hỏi 5',''],[11,'Tần suất cập nhật','Bao lâu một lần?'],[12,'Quyết định','Người xem cần quyết định điều gì?']]) {
  put(brief,`A${r}`,a);put(brief,`B${r}`,b);
}
brief.getRange('C5:C12').format.fill = '#FFF2CC';
brief.getRange('A5:C12').format.rowHeight = 44;
brief.getRange('A4:C20').format.wrapText = true;
brief.getRange('A15:C15').values = [['Visual','Câu hỏi được trả lời','Ghi chú']]; header(brief,'A15:C15');
brief.getRange('A16:A20').values = ['Thẻ KPI + Combo','Waterfall cửa hàng','Line theo ngày','Top 5 sản phẩm','Map hoặc Bar thành phố'].map(v=>[v]);
brief.getRange('B16:C20').format.fill = '#FFF2CC';
brief.getRange('A16:C20').format.rowHeight = 36;

const pv = sheets.PV_Dash;
base(pv,'A1:Q40'); pv.getRange('A1:Q40').format.columnWidth = 14;
title(pv,'A1:Q1','PV_Dash · Vùng dựng PivotTable từ Data Model');
merge(pv,'A2:Q2','Tạo Pivot từ ThisWorkbookDataModel tại A4. Dùng sheet này để đặt các Pivot nguồn và nối Slicer.');

const guide = sheets.Huong_dan_B6;
base(guide,'A1:D24');
guide.getRange('A1:A24').format.columnWidth = 8;
guide.getRange('B1:D24').format.columnWidth = 38;
title(guide,'A1:D1','Buổi 6 · File thực hành có sẵn bố cục');
const lines = [
  'Lưu thành B6_<HoTen>.xlsx. Dùng Excel 365 Windows có Power Pivot.',
  'Dữ liệu, Power Query, Data Model và sản phẩm B1–B5 được giữ nguyên từ đáp án B5.',
  'KHÔNG bấm Refresh All: DataFolder còn trỏ tới máy dựng file. Dùng dữ liệu đã có trong Data Model.',
  'Đã có: bố cục 6 thẻ KPI, vùng đặt 5 chart và 2 Slicer, nhãn bảng, danh mục cửa hàng/thành phố, target và ngưỡng RAG.',
  'Chưa có: công thức B6, kết quả KPI, RAG, sparkline, Pivot B6, Slicer và chart. Các ô kết quả để trống.',
  '1. Brief: điền người xem, 3–5 câu hỏi, tần suất cập nhật và quyết định cần hỗ trợ.',
  '2. Cai_dat: xem target C5:C9 và ngưỡng C13:C14. Target doanh thu lấy từ measure Total Target.',
  '3. PV_Dash: tạo Pivot trống từ Data Model ở A4; chèn Slicer Tháng và Miền, đặt lên Dashboard.',
  'Đặt tên Slicer trong Slicer Settings: Slicer_Thang và Slicer_Region. Chọn một tháng; bắt đầu với tháng 4.',
  '4. Data_Dash: điền B4:E9; B13:I16 cho sparkline; C21:C33 cho waterfall; B38:B46 cho thành phố.',
  '5. Dashboard: hàng 6 lấy giá trị, hàng 8 viết target, hàng 9 lấy mức đạt, hàng 10 lấy trạng thái, hàng 11 chèn sparkline.',
  'Các thẻ bắt đầu ở cột B, E, H, K, N, Q. Ô B9 đã có định dạng "Mức đạt "0.0%; bạn chỉ cần liên kết số.',
  '6. Dựng chart vào các khung, nối Slicer qua Report Connections. Combo chỉ nối Miền; waterfall chỉ nghe Tháng.',
  '7. Kiểm tra tháng 4, tháng 3, tháng 2; viết tiêu đề chart thành kết luận và thử đổi Slicer.',
  'Địa chỉ ô làm việc khớp đáp án B6 và kịch bản. Với file này, bỏ qua bước tạo sheet và định dạng khung.',
  'Các sheet sau Huong_dan_B6 là sản phẩm B1–B5. Các số ở đó là dữ liệu/bài trước, dùng làm nguồn cho B6.',
  'Slicer cũ của B5 dùng tên Slicer_B5_Thang và Slicer_B5_Region, để bạn tạo Slicer B6 đúng tên mà không bị trùng.',
];
lines.forEach((v,i)=>{
  merge(guide,`A${i+3}:D${i+3}`,v);
  guide.getRange(`A${i+3}:D${i+3}`).format.wrapText = true;
  guide.getRange(`A${i+3}:D${i+3}`).format.rowHeight = 38;
});

wb.recalculate();
for (const [name,range] of [['Dashboard','A1:X52'],['Data_Dash','A1:I46'],['Cai_dat','A1:D19'],['Brief','A1:C20'],['Huong_dan_B6','A1:D19'],['PV_Dash','A1:Q8']]) {
  const preview = await wb.render({ sheetName:name, range, scale:1, format:'png' });
  await fs.writeFile(path.join(dir,name+'.png'),new Uint8Array(await preview.arrayBuffer()));
}
const out = await SpreadsheetFile.exportXlsx(wb);
await out.save(path.join(dir,'layout.xlsx'));
console.log('Layout exported; empty KPI cells and reserved chart areas; no B6 answer formulas.');
