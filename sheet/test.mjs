// node sheet/test.mjs : 가짜 시트로 Code.gs의 저장, 거절, 삭제, 투표 확인. "serve"를 붙이면 8790 포트에서 응답
import { readFileSync } from 'node:fs'
import { createServer } from 'node:http'
import { randomUUID } from 'node:crypto'
import assert from 'node:assert/strict'
import vm from 'node:vm'

const data = [], sheet = {
  getDataRange: () => ({ getValues: () => data.length ? data.map(r => [...r]) : [['']] }),
  getLastRow: () => data.length, appendRow: r => data.push(r), deleteRow: n => data.splice(n - 1, 1),
  getRange: (row, col) => ({ setValue: x => { data[row - 1][col - 1] = x } }),
}
const gs = vm.createContext({
  SpreadsheetApp: { getActive: () => ({ getSheets: () => [sheet] }), flush() {} },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Utilities: { getUuid: randomUUID },
  ContentService: { MimeType: {}, createTextOutput: t => ({ setMimeType: () => t }) },
})
vm.runInContext(readFileSync(new URL('Code.gs', import.meta.url), 'utf8'), gs)
const post = v => JSON.parse(gs.doPost({ postData: { contents: JSON.stringify(v) } }))

assert.deepEqual(JSON.parse(gs.doGet()), [])
const [c] = post({ to: 'comments', opt: 'a.b', by: '잇수', text: '=1+1 <b>' })
assert.equal(c.text, '=1+1 <b>')
assert.ok(!String(data[0][2]).startsWith('=')) // 시트 수식으로 실행되지 않음
assert.equal(post({ to: 'options', slot: 's', by: '도촌', name: '라멘', text: '', map: '' }).length, 2)
for (const v of [{ to: 'x', by: 'a' }, { to: 'comments', opt: 'a', by: 'a', text: '' }, { to: 'comments', opt: 'a', by: 'a', text: 'x'.repeat(301) }, { to: 'comments', opt: 'a', by: 'a', text: 'x', extra: 'y' }]) assert.ok(post(v).error)
assert.deepEqual(post({ del: c.id }).map(r => r.name), ['라멘'])
const vote = (slot, by, opt) => post({ to: 'votes', slot, by, opt }).filter(r => r.to === 'votes' && r.opt).map(r => `${r.slot} ${r.by} ${r.opt}`)
vote('s', '김형', 's.a'); vote('s', '잇수', 's.a')
assert.deepEqual(vote('s', '김형', 's.b'), ['s 김형 s.b', 's 잇수 s.a']) // 옮기기
assert.deepEqual(vote('t', '김형', 't.a'), ['s 김형 s.b', 's 잇수 s.a', 't 김형 t.a']) // 다른 자리는 따로
assert.deepEqual(vote('s', '김형', ''), ['s 잇수 s.a', 't 김형 t.a']) // 취소
assert.equal(post({ del: 'none' }).filter(r => r.name === '라멘').length, 1) // 다른 줄은 그대로
assert.ok(post({ to: 'votes', slot: 's', opt: 's.a' }).error)
data.length = 0
console.log('ok')

if (process.argv[2] === 'serve') createServer(async (q, r) => {
  let b = ''; for await (const x of q) b += x
  if (q.method === 'OPTIONS') return r.writeHead(405).end() // 실제 Apps Script처럼 사전 요청 거절
  r.writeHead(200, { 'access-control-allow-origin': '*' }).end(q.method === 'POST' ? gs.doPost({ postData: { contents: b } }) : gs.doGet())
}).listen(8790, '127.0.0.1')
