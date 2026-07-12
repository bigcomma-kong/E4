/*************************************************************
 * E4 공모전 접수 알림 스크립트 (Google Apps Script)
 * - 폼 제출 시, 회사 메일로 "제출 내용 전체 + 첨부파일 링크"를 자동 발송
 * - 설치 방법은 아래 별도 안내 참고
 *************************************************************/

// ===== 설정 (여기만 고치면 됩니다) =====
const NOTIFY_TO      = 'it_infra@mastern.co.kr'; // 접수 알림 받을 회사 메일 (여러 명이면 콤마로: 'a@x.com, b@x.com')
const CC             = '';                       // 참조로 함께 받을 메일 (없으면 빈 문자열 '')
const SUBJECT_PREFIX = '[E4 공모전 접수]';       // 메일 제목 앞머리
const TIMEZONE       = 'Asia/Seoul';

// --- 첨부파일 열람 권한 설정 ---
// 'SPECIFIC'    : 아래 SHARE_WITH 에 적은 사람만 열람 가능 (권장)
// 'ANYONE_LINK' : 링크를 가진 누구나 열람 가능 (편하지만 유출 위험)
// 'NONE'        : 권한 변경 안 함 (소유자/공동작업자만 열람)
const SHARE_MODE = 'SPECIFIC';
const SHARE_WITH = ['baeheeju97@gmail.com', 'dev.cocong@gmail.com']; // SPECIFIC 일 때 열람권 줄 사람들

// --- 응답 스프레드시트 권한 설정 ---
// SHARE_WITH 에 적은 사람들에게 응답 스프레드시트 권한을 자동 부여
// 'EDIT' = 편집 가능(응답 관리·메모용, 권장) / 'VIEW' = 보기만 / 'NONE' = 부여 안 함
const SHEET_ACCESS = 'EDIT';
// =====================================

function onFormSubmit(e) {
  const formResponse    = e.response;
  const items           = formResponse.getItemResponses();
  const respondentEmail = formResponse.getRespondentEmail() || '(이메일 미수집)';
  const ts              = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

  // 연결된 응답 스프레드시트 링크 + 팀 권한 자동 부여
  let sheetLink = '(연결된 스프레드시트 없음)';
  try {
    const destId = e.source.getDestinationId(); // 폼에 연결된 스프레드시트 ID
    if (destId) {
      const sheetFile = DriveApp.getFileById(destId);
      sheetLink = '<a href="' + SpreadsheetApp.openById(destId).getUrl() + '">▶ 전체 응답 스프레드시트 열기</a>';
      if (SHARE_WITH.length) {
        if (SHEET_ACCESS === 'EDIT')      sheetFile.addEditors(SHARE_WITH);
        else if (SHEET_ACCESS === 'VIEW') sheetFile.addViewers(SHARE_WITH);
      }
    }
  } catch (err) {
    sheetLink = '(스프레드시트 링크/권한 처리 실패: ' + err + ')';
  }

  let html = '';
  html += '<h2 style="margin:0 0 12px">📥 새 접수가 도착했습니다</h2>';
  html += '<p style="margin:0 0 4px"><b>제출 시각:</b> ' + ts + '</p>';
  html += '<p style="margin:0 0 12px"><b>응답자 이메일:</b> ' + respondentEmail + '</p>';
  html += '<hr>';

  items.forEach(function (it) {
    const title = it.getItem().getTitle();
    const type  = it.getItem().getType();
    let answer  = it.getResponse();

    if (type === FormApp.ItemType.FILE_UPLOAD) {
      // 업로드된 파일 → Drive 링크로 변환
      const ids = [].concat(answer);
      answer = ids.map(function (id) {
        try {
          const f = DriveApp.getFileById(id);
          // 열람 권한 부여
          if (SHARE_MODE === 'ANYONE_LINK') {
            f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
          } else if (SHARE_MODE === 'SPECIFIC' && SHARE_WITH.length) {
            f.addViewers(SHARE_WITH);
          }
          return '<a href="' + f.getUrl() + '">' + f.getName() + '</a>';
        } catch (err) {
          return '(파일 링크 생성 실패: ' + id + ' / 원인: ' + err + ')';
        }
      }).join('<br>');
    } else if (Array.isArray(answer)) {
      answer = answer.join(', ');
    }

    html += '<p style="margin:0 0 12px"><b>' + title + '</b><br>' +
            (answer || '(무응답)') + '</p>';
  });

  html += '<hr>';
  html += '<p>' + sheetLink + '</p>';

  const options = { htmlBody: html };
  if (CC) options.cc = CC;

  MailApp.sendEmail(
    NOTIFY_TO,
    SUBJECT_PREFIX + ' ' + respondentEmail + ' (' + ts + ')',
    '',            // 텍스트 대체본 (HTML 미지원 클라이언트용)
    options
  );
}
