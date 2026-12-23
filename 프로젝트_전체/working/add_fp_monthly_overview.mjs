import fs from 'node:fs/promises';
import {createRequire} from 'node:module';
import {pathToFileURL} from 'node:url';
const req=createRequire('C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt/dependencies/node/package.json');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(req.resolve('@oai/artifact-tool')).href);
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load('output/신입강사_PT_자격증_준비계획_초안.xlsx'));
const s=wb.worksheets.add('월별개요');s.showGridLines=false;
for(const [c,w] of [['A',12],['B',41],['C',44],['D',37],['E',41]])s.getRange(`${c}:${c}`).format.columnWidth=w;
s.getRange('A1:E17').format.font={name:'맑은 고딕',size:10.5,color:'#222222'};
s.mergeCells('A1:E1');s.getRange('A1').values=[['2027년도 밀본코리아 FP 연수']];
s.getRange('A1:E1').format.font={name:'맑은 고딕',size:18,bold:true,color:'#222222'};s.getRange('A1:E1').format.horizontalAlignment='center';s.getRange('A1:E1').format.verticalAlignment='center';s.getRange('A1:E1').format.rowHeight=41;
s.mergeCells('A2:E2');s.getRange('A2').values=[['연수 미션']];
s.mergeCells('A3:E3');s.getRange('A3').values=[['밀본과 미용 현장을 이해하고, 살롱과 대리점의 성장을 교육으로 지원할 수 있는 필드 퍼슨으로 성장합니다.']];
s.getRange('A4').values=[['목표']];
s.mergeCells('A5:E5');s.getRange('A5').values=[['마인드 육성  |  고객의 관점을 이해하고, 현재 업무와 학습에 책임을 다하며 협업합니다.']];
s.mergeCells('A6:E6');s.getRange('A6').values=[['FP 기초 역량  |  미용 기술과 밀본 제품을 학습하고, 정확한 설명과 현장 소통 능력을 단계적으로 갖춥니다.']];
s.getRange('A7').values=[['월별 개요']];
s.getRange('A2:E7').format.verticalAlignment='center';s.getRange('A3:E6').format.wrapText=true;
for(const r of [2,4,7])s.getRange(`A${r}:E${r}`).format.font={name:'맑은 고딕',size:10.5,bold:true,color:'#222222'};
s.getRange('A2:E2').format.rowHeight=27;s.getRange('A3:E3').format.rowHeight=28;s.getRange('A4:E4').format.rowHeight=25;s.getRange('A5:E6').format.rowHeight=36;s.getRange('A7:E7').format.rowHeight=28;
s.getRange('A8:E8').values=[['기간','목표','OFF-JT\n교육·개인학습','OJT\n현장 학습','과제·테스트']];
const rows=[
 ['1개월차','밀본코리아의 사업·교육영업부 역할을 이해하고 미용 기초와 자격증 필기 학습을 시작합니다.','• 밀본이즘과 밀본의 사업·제품 개요 학습\n• 모발·두피·위생 및 미용 이론\n• 미용사(일반) 출제기준·시험일정 확인','• 회사 방침과 현 업무 일정을 고려해 강사 면담·교육 참관 협의\n• 살롱 및 대리점 협업 흐름 이해','• 필기 학습·오답 기록 및 가능 시 응시\n• 교육 일정 및 수강 승인 여부 확인'],
 ['2개월차','미용사(일반) 필기 준비와 샴푸·커트 등 실기 기초를 병행합니다.','• 필기 모의문제 및 취약 영역 보완\n• 샴푸·커트·와인딩 기초\n• 컬러스탠다드 수강 승인 및 일정 확인','• 회사와 협의한 범위에서 교육 참관·선임자 동행\n• 현장 관찰 내용 기록','• 필기 결과 확인 및 필요 시 재응시 준비\n• 기초 실습 기록·피드백'],
 ['3개월차','자격증 실기 완성도와 안전·위생을 점검하고 취득을 목표로 준비합니다.','• 샴푸·커트·와인딩·컬러·세팅 연습\n• 공개문제·준비물·작업 순서 확인\n• 모의 실습 및 취약 과제 보완','• 가능 시 지도자의 실습 피드백\n• 교육 참관·현장 동행은 일정 협의','• 필기 합격 후 실기 접수·응시 검토\n• 합격 발표 및 취득 절차 확인'],
 ['4개월차','자격증 취득 확인 후 올디브 PT를 우선 준비하고 어딕시 학습을 시작합니다.','• 올디브 제품 이해·교육 구성·설명 원고\n• 발성·발음·속도와 발표 태도 연습\n• 어딕시 제품 기초 학습','• 가능 시 선임자 강의 참관\n• 모의 발표 및 선임자 피드백 협의','• 올디브 모의 PT와 평가표 기준 점검\n• 어딕시 자료·질문 정리'],
 ['5개월차','어딕시 PT를 보완하고 글로벌 밀본(GM) 제품 교육과 PT를 준비합니다.','• 어딕시 발표 구성·모의 발표\n• GM 제품 이해·교육자료·설명 연습\n• 질문·판서·수강자 소통 연습','• 가능 시 선임자 발표 참관·현장 동행\n• 모의 발표 피드백 반영','• 어딕시·GM 모의 PT\n• 실제 평가 주제·일정·합격 기준 확인']
];
s.getRange('A9:E13').values=rows;
s.getRange('A8:E13').format.borders={preset:'all',style:'thin',color:'#888888'};
s.getRange('A8:E8').format={fill:'#DCE6F1',font:{name:'맑은 고딕',size:11,bold:true,color:'#222222'},horizontalAlignment:'center',verticalAlignment:'center',wrapText:true};
s.getRange('A9:A13').format.fill='#DCE6F1';s.getRange('A9:A13').format.font={name:'맑은 고딕',size:10.5,bold:true,color:'#222222'};
s.getRange('A9:A13').format.horizontalAlignment='center';s.getRange('A9:E13').format.verticalAlignment='center';s.getRange('A9:E13').format.wrapText=true;
s.getRange('A8:E8').format.rowHeight=34;s.getRange('A9:E13').format.rowHeight=140;
s.mergeCells('A15:E15');s.getRange('A15').values=[['※ 개인 연수 제안: 1개월차는 시작일 기준이며 실제 달력상 월과 다릅니다. 2027년 시작 월과 이동 시점은 미정입니다.']];
s.mergeCells('A16:E16');s.getRange('A16').values=[['※ 자격증 3개월 취득은 목표입니다. 취득이 지연되면 PT 시작도 조정하며, 교육·참관·시험·비용 및 업무 일정은 회사와 협의합니다.']];
s.mergeCells('A17:E17');s.getRange('A17').values=[['※ 기존 신입사원 연수표의 FP 업무 이해·교육 참관·현장 동행 구성을 참고했으며, 확정된 회사 공식 일정은 아닙니다.']];
s.getRange('A15:E17').format.font={name:'맑은 고딕',size:9,color:'#555555'};s.getRange('A15:E17').format.wrapText=true;s.getRange('A15:E17').format.rowHeight=28;
wb.recalculate();await (await SpreadsheetFile.exportXlsx(wb)).save('output/2027_밀본코리아_FP연수_월별개요_포함.xlsx');
try {const p=await wb.render({sheetName:'월별개요',range:'A1:E13',scale:0.9,format:'png'});await fs.writeFile('working/fp_month_overview_preview.png',new Uint8Array(await p.arrayBuffer()));}catch(e){console.error('preview',e.message)}
console.log('월별개요 생성, 기존 두 시트 보존 확인 예정');
