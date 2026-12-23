import fs from 'node:fs/promises';
import { createRequire } from 'node:module';
import { pathToFileURL } from 'node:url';
const req=createRequire('C:/Program Files/WindowsApps/OpenAI.CodexPrimaryRuntime.v26-1123-915-0_26.1123.915.0_x64__3k8sg7r9htsxt/dependencies/node/package.json');
const {Workbook,SpreadsheetFile}=await import(pathToFileURL(req.resolve('@oai/artifact-tool')).href);
const groups=[
['준비 및 기초',['시험 시행계획과 접수 가능 회차를 확인하고 회사와 학습시간 협의','출제기준·공개문제 확인 및 학습 범위 정리','미용 업무와 위생·안전의 기초 학습','피부·두피와 모발의 기초 구조 학습','도구와 용도 확인 및 위생관리 방법 학습','모발·두피 이론 복습과 문제 풀이','복습 또는 휴식: 질문·오답 정리']],
['필기 기초와 샴푸',['위생 및 감염 예방 관련 이론 학습','모발과 두피 관련 이론 및 문제 풀이','샴푸의 목적과 기본 절차 학습','지도하에 샴푸 기본 동작 연습','샴푸 순서와 고객 배려 사항 점검','필기 문제 풀이와 샴푸 절차 복습','복습 또는 휴식: 오답과 실습 기록']],
['필기 및 실기 기초',['모발 화학과 염색 기초 이론 학습','펌·헤어스타일 관련 이론 학습','피부·공중위생 관련 문제 풀이','도구 준비와 위생·안전 동작 연습','지도하에 샴푸 및 모발 관리 순서 점검','필기 모의문제와 약점 파악','복습 또는 휴식: 필기시험 접수 가능 여부 확인']],
['필기 응시 제안',['출제기준에 따른 핵심 개념 종합 복습','모의문제 풀이 및 오답 원인 확인','시험장·준비물 확인과 취약 부분 복습','필기시험 응시 제안: 접수 가능한 실제 일정에 맞춰 조정','결과 확인 후 합격 시 실기 접수 검토, 미합격 시 보완계획 수립','지도하에 커트 도구·자세와 기초 동작 학습','복습 또는 휴식: 결과와 다음 일정 정리']],
['실기 기초',['실기 공개문제와 준비물·위생 기준 확인','샴푸 절차 및 고객 보호 동작 연습','커트 기본 자세·섹션 나누기 학습','지도하에 커트 기본 동작 연습','커트 순서와 도구 사용 점검','필기 합격 시 실기 접수 가능 회차 확인·신청 검토','복습 또는 휴식: 연습 기록과 질문 정리']],
['커트·펌 기초',['커트 기본 동작과 작업 순서 반복','커트 완성 상태와 위생 점검','와인딩 기본 도구 및 작업 순서 학습','지도하에 와인딩 기초 동작 연습','와인딩 동작과 정리 상태 점검','샴푸·커트 취약 단계 보완','복습 또는 휴식: 실기 피드백 정리']],
['염색·스타일 기초',['염색 도구와 고객 보호·위생 절차 학습','지도하에 컬러 작업 기초 순서 연습','헤어세팅 기본 도구와 사용 순서 학습','지도하에 세팅 기초 동작 연습','와인딩 절차 복습 및 자세 점검','커트·염색 취약 동작 반복','복습 또는 휴식: 재료·도구 상태 확인']],
['과제별 반복',['샴푸 과제 순서와 시간 점검','커트 과제 순서와 완성 상태 점검','와인딩 과제 순서와 작업 자세 점검','컬러 과제 순서 및 위생 점검','세팅 과제 순서와 완성 상태 점검','과제별 약점 확인과 지도자 피드백','복습 또는 휴식: 개선할 항목 정리']],
['시간 관리',['샴푸와 고객 보호 동작 시간 측정','커트 과제 시간 측정 및 결과 확인','와인딩 과제 시간 측정 및 결과 확인','컬러 과제 시간 측정 및 결과 확인','세팅 과제 시간 측정 및 결과 확인','안전·위생과 준비물 점검을 포함한 실습','복습 또는 휴식: 지연 원인 기록']],
['모의 실습 1',['공개문제와 유의사항을 다시 확인','모의 실습: 과제 순서와 준비 절차 점검','모의 실습 결과에서 부족한 부분 보완','커트와 세팅 취약 동작 반복','와인딩과 컬러 취약 동작 반복','샴푸와 위생·고객 보호 절차 점검','복습 또는 휴식: 피드백 기록']],
['모의 실습 2',['실기시험 조건에 맞춘 모의 실습 제안','모의 실습 결과를 지도자와 점검','작업 순서와 시간 배분 보완','완성 상태와 위생 기준 재확인','부족 과제 집중 연습','준비물·시험장·접수 상태 확인','복습 또는 휴식: 최종 보완 항목 정리']],
['실기 응시 준비',['취약 과제 보완과 전체 절차 복습','모의 실습: 과제별 시간·완성도 점검','피드백 반영 및 준비물 점검','실기시험 응시 제안: 실제 접수·시험 일정에 맞춰 조정','시험 일정에 따라 보완 연습 또는 시험 준비','응시 후 확인 사항 정리 및 발표 일정 확인','복습 또는 휴식: 결과 대기']],
['결과 확인 및 다음 단계',['시험 일정에 따라 응시 또는 보완 연습','시험 일정에 따라 응시 또는 보완 연습','결과 발표 일정과 합격 여부 확인','미합격 시 피드백 반영 및 재응시 일정 확인','자격증 취득 확인 시 교육영업부와 다음 단계 협의','3개월 준비 결과 및 미완료 사항 정리','복습 또는 휴식']]
];
let rows=[]; for(const [phase,tasks] of groups) for(const task of tasks){if(rows.length>=90)break;rows.push([rows.length+1+'일차',phase,task,'']);}
if(rows.length!==90)throw Error('expected 90 days');
const wb=Workbook.create(),s=wb.worksheets.add('3개월 자격증 준비');s.showGridLines=false;
s.getRange('A2').values=[['미용사 일반 자격증 3개월 준비계획']];
s.getRange('A3').values=[['시작일 미정 · 연속 90일로 나눈 제안 일정 · 현 업무와 교육 일정에 맞춰 조정']];
s.getRange('A4').values=[['PT 연습은 자격증 취득 확인 이후 별도 협의 · 3개월 취득은 목표이며 합격·발표일은 미확정']];
s.getRange('A5').values=[['필기 합격 후 실기 접수 검토 · 접수·시험·발표는 Q-Net 공고와 실제 가능 회차에 따라 조정']];
s.getRange('A6').values=[['첨부 연수표의 기초 교육·참관·실습 흐름 참고. 자격증 선행 일정은 개인 제안입니다.']];
s.getRange('A8:D8').values=[['일차','학습 단계','학습 및 실습 계획','기록·조정 사항']];s.getRange('A9:D98').values=rows;
s.getRange('A2:D98').format.font={name:'맑은 고딕',size:10,color:'#222222'};
s.getRange('A2').format.font={name:'맑은 고딕',size:15,bold:true,color:'#203C58'};
s.getRange('A3:D6').format.font={name:'맑은 고딕',size:9,color:'#555555'};
s.getRange('A8:D8').format={fill:'#274968',font:{name:'맑은 고딕',size:10,bold:true,color:'#FFFFFF'},verticalAlignment:'center'};
s.getRange('A:A').format.columnWidth=11;s.getRange('B:B').format.columnWidth=20;s.getRange('C:C').format.columnWidth=70;s.getRange('D:D').format.columnWidth=30;
s.getRange('A9:D98').format.rowHeight=25;s.getRange('C9:D98').format.wrapText=true;s.getRange('A8:D98').format.verticalAlignment='center';
s.getRange('D9:D98').format.fill='#FFF8E4';s.freezePanes.freezeRows(8);
s.getRange('A100').values=[['확인: 실제 시작일, 학습시간, 비용·지원, 강사 지도 및 평가·응시 일정은 회사와 협의합니다.']];
s.getRange('A101').values=[['Q-Net 시험일정: https://q-net.or.kr/crf021.do?gId=&gSite=Q&id=crf02101&scheType=05']];
s.getRange('A102').values=[['Q-Net 종목 안내: https://www.q-net.or.kr/crf005.do?gId=&id=crf00503s02&jmCd=7937&jmInfoDivCcd=B0']];
s.getRange('A100:D102').format.font={name:'맑은 고딕',size:9,color:'#555555'};
wb.recalculate();
await (await SpreadsheetFile.exportXlsx(wb)).save('output/미용사_자격증_3개월_일차별_준비계획_초안.xlsx');
try {let p=await wb.render({sheetName:'3개월 자격증 준비',range:'A1:D18',scale:1,format:'png'});await fs.writeFile('working/미용사_준비계획_미리보기.png',new Uint8Array(await p.arrayBuffer()));}catch(e){console.error('preview',e.message)}
console.log('일차별 행',rows.length,'첫날',rows[0][2],'마지막',rows.at(-1)[2]);
