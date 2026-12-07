/*
 * neis.js — 나이스 수상대장 엑셀 읽기와 상장에 넣을 값 만들기 (SheetJS 필요)
 */
(function (global) {
  'use strict';

  // 머리글의 빈칸·줄바꿈·괄호 내용을 지워서 비교한다. 예: "성명\r\n(수상대표명)" → "성명"
  const norm = (s) => String(s ?? '').replace(/\(.*?\)/g, '').replace(/\s+/g, '');

  const COLUMNS = {
    학년: '학년', 학과: '학과', 반: '반', 번호: '번호', 성명: '성명',
    수상명: '수상명', 등급: '등급', 상장번호: '상장번호', 수상일자: '수상일자',
    수여기관: '수여기관', 결재상태: '결재상태', 비고: '비고',
  };
  const REQUIRED = ['학년', '반', '번호', '성명', '수상명', '상장번호', '수상일자'];

  /** 엑셀 파일(ArrayBuffer)을 읽어 수상 행 목록을 돌려준다 */
  function parseLedger(buf) {
    const wb = XLSX.read(buf, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });

    // 머리글 줄 찾기 (앞쪽 10줄 안에서 '상장번호'가 있는 줄)
    let headerRow = -1;
    for (let r = 0; r < Math.min(grid.length, 10); r++) {
      if (grid[r].some((c) => norm(c) === '상장번호')) { headerRow = r; break; }
    }
    if (headerRow < 0) throw new Error('수상대장 머리글(상장번호 칸)을 찾지 못했습니다. 나이스에서 내려받은 수상대장 엑셀인지 확인해 주세요.');

    const col = {};
    grid[headerRow].forEach((h, i) => {
      const key = COLUMNS[norm(h)];
      if (key && col[key] === undefined) col[key] = i;
    });
    const missing = REQUIRED.filter((k) => col[k] === undefined);
    if (missing.length) throw new Error('수상대장에 다음 칸이 없습니다: ' + missing.join(', '));

    const rows = [];
    for (let r = headerRow + 1; r < grid.length; r++) {
      const line = grid[r];
      const get = (k) => (col[k] === undefined ? '' : String(line[col[k]] ?? '').trim());
      if (!get('성명') || !get('상장번호')) continue;
      if (norm(get('상장번호')) === '상장번호') continue; // 페이지마다 반복된 머리글
      rows.push({
        학년: toInt(get('학년')), 반: toInt(get('반')), 번호: toInt(get('번호')),
        성명: get('성명'), 학과: get('학과'), 수상명: get('수상명'), 등급: get('등급'),
        상장번호: get('상장번호'), 수상일자: get('수상일자'), 수여기관: get('수여기관'),
        결재상태: get('결재상태'), 비고: get('비고'),
      });
    }
    if (!rows.length) throw new Error('수상 내역이 한 줄도 없습니다.');
    return rows;
  }

  function toInt(s) {
    const n = parseInt(String(s).replace(/[^0-9]/g, ''), 10);
    return Number.isFinite(n) ? n : '';
  }

  /**
   * 나이스 '학교생활기록부 인적사항' 엑셀(반 하나) → { dept, grade, cls, students:[{num, name, birth}] }
   * 주소·주민번호 뒷자리는 읽지 않는다. 생년월일은 주민번호 앞 6자리로 "08.12.25." 모양.
   */
  function parseRoster(buf) {
    const wb = XLSX.read(buf, { type: 'array' });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const grid = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
    let title = null;
    for (let r = 0; r < Math.min(grid.length, 15) && !title; r++) {
      for (const c of grid[r]) {
        const m = String(c).match(/^(.*?)\s*(\d)\s*학년\s*(\d+)\s*반/);
        if (m) { title = m; break; }
      }
    }
    if (!title) throw new Error('"○학년 ○반" 제목을 찾지 못했습니다. 나이스 학교생활기록부 인적사항 엑셀인지 확인해 주세요.');
    const words = title[1].trim().split(/\s+/);
    const dept = words[words.length - 1] || '';
    let col = null;
    const students = [];
    const seen = new Set();
    for (const line of grid) {
      const heads = line.map(norm);
      if (heads.includes('성명') && heads.some((h) => h.startsWith('번호'))) {
        col = { num: heads.findIndex((h) => h.startsWith('번호')), name: heads.indexOf('성명'), rrn: heads.findIndex((h) => h.startsWith('주민')) };
        continue; // 쪽마다 반복되는 머리글
      }
      if (!col) continue;
      const num = toInt(line[col.num]);
      const name = String(line[col.name] ?? '').trim();
      if (!num || !name) continue;
      const key = num + '|' + name;
      if (seen.has(key)) continue;
      seen.add(key);
      const rrn = col.rrn >= 0 ? String(line[col.rrn] ?? '').match(/^\s*(\d{2})(\d{2})(\d{2})/) : null;
      students.push({ num, name, birth: rrn ? `${rrn[1]}.${rrn[2]}.${rrn[3]}.` : '' });
    }
    if (!students.length) throw new Error('학생 줄을 찾지 못했습니다.');
    students.sort((a, b) => a.num - b.num);
    return { dept, grade: +title[2], cls: +title[3], students };
  }

  /** 수상명에서 상 이름만: "교과우수상(공통수학2)" → "교과우수상" */
  function baseAwardName(name) {
    return String(name || '').split('(')[0].trim();
  }

  /** 수상명 괄호 안: "교과우수상(공통수학2)" → "공통수학2" */
  function awardDetail(name) {
    const m = String(name || '').match(/\(([^)]*)\)/);
    return m ? m[1].trim() : '';
  }

  function parseDate(s) {
    const m = String(s || '').match(/(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);
    return m ? { y: +m[1], m: +m[2], d: +m[3] } : null;
  }

  const pad2 = (n) => String(n).padStart(2, ' ');

  /** "2026.07.16." → "2026년  7월 16일" (상장 양식과 같은 칸 맞춤) */
  function formatAwardDate(s) {
    const d = parseDate(s);
    return d ? `${d.y}년 ${pad2(d.m)}월 ${pad2(d.d)}일` : String(s || '');
  }

  /** 오늘 날짜 → "2026년 12월  4일" (추천서 {{작성일}}: 출력하는 날) */
  function todayText(now = new Date()) {
    return `${now.getFullYear()}년 ${pad2(now.getMonth() + 1)}월 ${pad2(now.getDate())}일`;
  }

  /** 수상일자로 학년도·학기 추정: 3~8월 1학기, 9~12월 2학기, 1~2월은 전 학년도 2학기 */
  function schoolTerm(s) {
    const d = parseDate(s);
    if (!d) return { 학년도: '', 학기: '' };
    if (d.m <= 2) return { 학년도: d.y - 1, 학기: 2 };
    return { 학년도: d.y, 학기: d.m <= 8 ? 1 : 2 };
  }

  /** 수상대장 한 줄 → 상장 양식에 넣을 값 */
  function certificateValues(row) {
    const term = schoolTerm(row.수상일자);
    return {
      상장번호: row.상장번호,
      수상명: row.수상명,
      과목: awardDetail(row.수상명),
      등급: row.등급,
      학년: row.학년,
      반: row.반,
      번호: row.번호,
      학번: studentNo(row),
      성명: row.성명,
      수상일자: formatAwardDate(row.수상일자),
      학년도: term.학년도,
      학기: term.학기,
    };
  }

  /** 학번 4자리: 학년1 + 반1 + 번호2 (예: 3917) */
  function studentNo(row) {
    if (row.학년 === '' || row.반 === '' || row.번호 === '') return '';
    return `${row.학년}${row.반}${String(row.번호).padStart(2, '0')}`;
  }

  const CERT_FIELDS = ['상장번호', '수상명', '과목', '등급', '학년', '반', '번호', '학번', '성명', '수상일자', '학년도', '학기'];

  global.NEIS = { todayText, parseLedger, parseRoster, baseAwardName, formatAwardDate, schoolTerm, certificateValues, studentNo, CERT_FIELDS };
})(window);
