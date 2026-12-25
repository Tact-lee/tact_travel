/**
 @OnlyCurrentDoc
 추가된 안, 코멘트, 투표를 이 스크립트가 붙은 구글 시트에 저장한다.
 설정: 새 구글 시트 > 확장 프로그램 > Apps Script > 이 파일 내용 붙여넣기 > 배포 > 새 배포 > 웹 앱
       실행 계정 "나", 액세스 권한 "모든 사용자" > 나온 주소를 index.html의 SHEET에 넣기
*/
const LIMIT = { slot: 80, opt: 80, by: 20, name: 60, text: 300, map: 500 }

const sheet = () => SpreadsheetApp.getActive().getSheets()[0]
const rows = () => sheet().getDataRange().getValues().filter(r => r[0]).map(([id, to, json]) => ({ ...JSON.parse(json), id, to }))
const reply = data => ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON)

function doGet() { return reply(rows()) }

function doPost(e) {
  const lock = LockService.getScriptLock()
  lock.waitLock(20000)
  try {
    const { del, to, ...v } = JSON.parse(e.postData.contents)
    if (del) {
      const i = rows().findIndex(r => r.id === del)
      if (i >= 0) sheet().deleteRow(i + 1)
      return reply(rows())
    }
    const need = { options: ['slot', 'by', 'name'], comments: ['opt', 'by', 'text'], votes: ['slot', 'by'] }[to]
    const bad = !need || need.some(k => !v[k]) || Object.entries(v).some(([k, x]) => typeof x !== 'string' || !(x.length <= LIMIT[k]))
    // shortcut: 링크를 아는 누구나 쓰므로 1,000줄에서 멈춤, 더 필요하면 시트에서 정리
    if (bad || sheet().getLastRow() >= 1000) return reply({ error: '저장 불가' })
    // 한 자리에 한 사람 한 표. 다른 안을 누르면 옮기고, opt가 비면 취소
    const i = to === 'votes' ? rows().findIndex(r => r.to === to && r.slot === v.slot && r.by === v.by) : -1
    if (i >= 0) sheet().getRange(i + 1, 3).setValue(JSON.stringify(v))
    else sheet().appendRow([Utilities.getUuid(), to, JSON.stringify(v)])
    SpreadsheetApp.flush()
    return reply(rows())
  } finally { lock.releaseLock() }
}
