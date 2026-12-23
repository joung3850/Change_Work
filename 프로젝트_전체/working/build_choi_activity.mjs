import fs from 'node:fs/promises';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
const require = createRequire('C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt/dependencies/node/package.json');
const { Workbook, SpreadsheetFile } = await import(pathToFileURL(require.resolve('@oai/artifact-tool')).href);

const src = JSON.parse(await fs.readFile('working/choi_extract_temp.json', 'utf8'));
const entries = src.records;
const wb = Workbook.create();
const sh = wb.worksheets.add('최수원 활동내역');
sh.showGridLines = false;
sh.getRange('A2').values = [['최수원 강사 활동내역 | 2026년 1~3월']];
sh.getRange('A3').values = [['출처: 2026년도 1월~3월_활동보고서_서울지점.xlsx · 13개 주간 시트']];
sh.getRange('A4').values = [['1월 4개 시트에서 최수원 이름 미확인 · 3월 5주차의 4월 일정 제외']];
sh.getRange('A5').values = [['원본 기재 시간대이며 실제 진행 시간·완료 여부는 별도 확인 필요 · 휴일·휴가 표기도 원문대로 포함']];
sh.getRange('A7:F7').values = [['날짜','요일','원본 시간대','원본 기재 내용','원본 시트','원본 셀']];
const days = ['일','월','화','수','목','금','토'];
const values = entries.map(r=>[r.serial, days[new Date(r.date+'T00:00:00Z').getUTCDay()],r.time,r.activity,r.sheet,r.cell]);
const end=7+values.length;
sh.getRange(`A8:F${end}`).values=values;
sh.getRange(`A8:A${end}`).setNumberFormat('yyyy-mm-dd');
sh.getRange(`A2:F${end}`).format.font={name:'맑은 고딕',size:10,color:'#222222'};
sh.getRange('A2:F2').format.font={name:'맑은 고딕',size:15,bold:true,color:'#17365D'};
sh.getRange('A3:F5').format.font={name:'맑은 고딕',size:9,color:'#555555'};
sh.getRange('A7:F7').format={fill:'#264B70',font:{name:'맑은 고딕',size:10,bold:true,color:'#FFFFFF'},verticalAlignment:'center'};
sh.getRange('A:A').format.columnWidth=15;
sh.getRange('B:B').format.columnWidth=7;
sh.getRange('C:C').format.columnWidth=20;
sh.getRange('D:D').format.columnWidth=55;
sh.getRange('E:E').format.columnWidth=16;
sh.getRange('F:F').format.columnWidth=11;
sh.getRange(`A8:F${end}`).format.verticalAlignment='center';
sh.getRange(`D8:D${end}`).format.wrapText=true;
sh.getRange('A7:F7').format.rowHeight=25;
for(let i=0;i<entries.length;i++){
  const lines=entries[i].activity.split('\n').length;
  sh.getRange(`A${i+8}:F${i+8}`).format.rowHeight=Math.max(22,lines*16+5);
}
sh.freezePanes.freezeRows(7);
sh.tables.add(`A7:F${end}`,true,'ChoiActivity');
wb.recalculate();
const check=await wb.inspect({kind:'table',range:'최수원 활동내역!A7:F12',include:'values',tableMaxRows:6,tableMaxCols:6});
console.log(check.ndjson);
const output=await SpreadsheetFile.exportXlsx(wb);
await output.save('output/최수원_강사_2026년_1~3월_활동내역.xlsx');
try {
 const preview=await wb.render({sheetName:'최수원 활동내역',range:'A1:F15',scale:1.3,format:'png'});
 await fs.writeFile('working/choi_activity_preview.png',new Uint8Array(await preview.arrayBuffer()));
 console.log('preview saved');
} catch(e){console.error('render failed:',e.message)}
console.log(`saved ${entries.length} records`);
