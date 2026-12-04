/*
 * hwpx.js — 한글(hwpx) 양식에 값을 채워 넣는 모듈 (브라우저 전용, JSZip 필요)
 *
 * 양식 규칙
 *  - 양식 본문(Contents/section0.xml)에 {{칸이름}} 을 적어 둔다. 예: {{성명}}
 *  - 학생 한 명 = 양식 한 벌(보통 1쪽). 여러 명이면 쪽을 나눠 이어 붙인다.
 *  - 값에 줄바꿈(\n)이 있으면 한글의 줄바꿈으로 넣는다.
 */
(function (global) {
  'use strict';

  const NS_HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph';
  const SECTION = 'Contents/section0.xml';
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>';
  // {{칸}} — 전각 중괄호 ｛｛칸｝｝도 받아 준다
  const PLACEHOLDER = /[{｛]{2}\s*([^{}｛｝]+?)\s*[}｝]{2}/g;
  // 쪽마다 고유해야 하는 개체(표, 그림, 도형)
  const OBJECT_TAGS = new Set(['tbl', 'pic', 'rect', 'ellipse', 'arc', 'polygon', 'curve',
    'line', 'container', 'ole', 'equation', 'textart', 'connectLine']);

  function isHp(node, name) {
    // 한글 버전마다 이름공간 주소가 다를 수 있어 태그 이름만 본다
    return node && node.nodeType === 1 && node.localName === name;
  }

  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) {
      throw new Error('양식 파일을 읽을 수 없습니다. 한글에서 hwpx로 다시 저장해 주세요.');
    }
    return doc;
  }

  function serializeXml(doc) {
    let out = new XMLSerializer().serializeToString(doc);
    if (!out.startsWith('<?xml')) out = XML_DECL + out;
    return out;
  }

  /** 이 문단(p)에 직접 속한 글자 노드들 (표 안의 다른 문단 글자는 제외) */
  function ownTextNodes(p) {
    const result = [];
    const ts = p.getElementsByTagNameNS('*', 't');
    for (const t of ts) {
      let a = t.parentNode;
      while (a && !isHp(a, 'p')) a = a.parentNode;
      if (a !== p) continue;
      for (const c of t.childNodes) if (c.nodeType === 3) result.push(c);
    }
    return result;
  }

  /** 문단 하나의 {{칸}}을 값으로 바꾼다. 바뀌었으면 true */
  function fillParagraph(p, values) {
    const nodes = ownTextNodes(p);
    if (!nodes.length) return false;
    const full = nodes.map((n) => n.data).join('');
    if (!/[{｛]{2}/.test(full)) return false;

    // 각 글자 노드의 시작 위치
    const starts = [];
    const lens = nodes.map((n) => n.data.length); // 바꾸기 전 길이로 위치를 잡는다
    let pos = 0;
    for (const len of lens) { starts.push(pos); pos += len; }
    // offset 번째 글자가 들어 있는 노드
    const locate = (offset) => {
      for (let i = 0; i < nodes.length; i++) {
        if (offset < starts[i] + lens[i]) return { i, off: offset - starts[i] };
      }
      const i = nodes.length - 1;
      return { i, off: offset - starts[i] };
    };

    const matches = [];
    PLACEHOLDER.lastIndex = 0;
    let m;
    while ((m = PLACEHOLDER.exec(full))) {
      const key = m[1];
      if (!Object.prototype.hasOwnProperty.call(values, key)) continue; // 모르는 칸은 그대로 둔다
      matches.push({ start: m.index, end: m.index + m[0].length, value: String(values[key] ?? '') });
    }
    if (!matches.length) return false;

    // 뒤에서부터 바꿔야 앞의 위치가 흔들리지 않는다
    for (let k = matches.length - 1; k >= 0; k--) {
      const { start, end, value } = matches[k];
      const s = locate(start);
      const e = locate(end - 1); // 마지막 글자가 있는 노드
      const sNode = nodes[s.i];
      const eNode = nodes[e.i];
      if (s.i === e.i) {
        sNode.data = sNode.data.slice(0, s.off) + value + sNode.data.slice(e.off + 1);
      } else {
        const after = eNode.data.slice(e.off + 1);
        sNode.data = sNode.data.slice(0, s.off) + value;
        for (let j = s.i + 1; j < e.i; j++) nodes[j].data = '';
        eNode.data = after;
      }
    }
    expandLineBreaks(nodes);
    return true;
  }

  /**
   * 문단 전체가 {{칸}} 하나이고 값이 여러 줄이면, 줄마다 문단을 복제한다.
   * (추천 내용 1. 2. 3. 이 각각 문단이 되어 문단 서식이 그대로 적용된다)
   * 돌려준 문단들은 각자 한 줄짜리 값으로 채워진다.
   */
  function splitMultiline(p, values) {
    const text = ownTextNodes(p).map((n) => n.data).join('').trim();
    PLACEHOLDER.lastIndex = 0;
    const m = PLACEHOLDER.exec(text);
    if (!m || m[0] !== text || !Object.prototype.hasOwnProperty.call(values, m[1])) return [p];
    const lines = String(values[m[1]] ?? '').replace(/\r/g, '').split('\n').map((l) => l.trim()).filter(Boolean);
    if (lines.length < 2) return [p];
    const parent = p.parentNode;
    const out = lines.map((line) => {
      const q = p.cloneNode(true);
      parent.insertBefore(q, p);
      fillParagraph(q, { [m[1]]: line });
      dropLayoutCache(q);
      return q;
    });
    parent.removeChild(p);
    return out; // 이미 채웠으므로 다른 칸만 남아 있다
  }

  /** 글자 안의 \n 을 <hp:lineBreak/> 로 바꾼다 */
  function expandLineBreaks(textNodes) {
    for (const n of textNodes) {
      if (n.data.indexOf('\n') < 0) continue;
      const parts = n.data.replace(/\r/g, '').split('\n');
      const doc = n.ownerDocument;
      const parent = n.parentNode;
      parts.forEach((part, idx) => {
        if (idx > 0) parent.insertBefore(doc.createElementNS(parent.namespaceURI || NS_HP, (parent.prefix ? parent.prefix + ':' : '') + 'lineBreak'), n);
        if (part) parent.insertBefore(doc.createTextNode(part), n);
      });
      parent.removeChild(n);
    }
  }

  /** 글자가 바뀐 문단과 그 바깥 문단의 줄 배치 정보를 지워 한글이 다시 계산하게 한다 */
  function dropLayoutCache(p) {
    let cur = p;
    while (cur) {
      if (isHp(cur, 'p')) {
        for (const c of Array.from(cur.childNodes)) if (isHp(c, 'linesegarray')) cur.removeChild(c);
      }
      cur = cur.parentNode;
    }
  }

  /** 두 번째 쪽부터: 구역 설정(secPr)과 단 설정을 빼고 쪽 나눔을 넣는다 */
  function makeFollowingPage(firstPara) {
    firstPara.setAttribute('pageBreak', '1');
    for (const run of Array.from(firstPara.childNodes)) {
      if (!isHp(run, 'run')) continue;
      for (const c of Array.from(run.childNodes)) {
        if (isHp(c, 'secPr')) run.removeChild(c);
        else if (isHp(c, 'ctrl') && Array.from(c.childNodes).some((x) => isHp(x, 'colPr'))) run.removeChild(c);
      }
    }
  }

  function renumberObjects(root, nextId) {
    const all = root.getElementsByTagNameNS('*', '*');
    for (const el of all) {
      if (!OBJECT_TAGS.has(el.localName)) continue;
      if (/^\d+$/.test(el.getAttribute('id') || '')) el.setAttribute('id', String(nextId()));
      if (/^\d+$/.test(el.getAttribute('instid') || '')) el.setAttribute('instid', String(nextId()));
    }
  }

  async function openTemplate(data) {
    const zip = await JSZip.loadAsync(data);
    const file = zip.file(SECTION);
    if (!file) throw new Error('hwpx 양식이 아닙니다. (본문이 없습니다)');
    return { zip, xml: await file.async('string') };
  }

  /** 양식에 들어 있는 {{칸}} 이름 목록 */
  async function listFields(data) {
    const { xml } = await openTemplate(data);
    const doc = parseXml(xml);
    const names = new Set();
    for (const p of doc.getElementsByTagNameNS('*', 'p')) {
      const text = ownTextNodes(p).map((n) => n.data).join('');
      let m;
      PLACEHOLDER.lastIndex = 0;
      while ((m = PLACEHOLDER.exec(text))) names.add(m[1]);
    }
    return Array.from(names);
  }

  /**
   * 양식(data) 한 개로 records(학생별 값) 만큼 쪽을 만들어 hwpx Blob을 돌려준다.
   * records: [{ 성명: '홍길동', ... }, ...]
   */
  async function build(data, records) {
    if (!records.length) throw new Error('출력할 학생이 없습니다.');
    const { zip, xml } = await openTemplate(data);
    const doc = parseXml(xml);
    const sec = doc.documentElement;
    const pageNodes = Array.from(sec.childNodes).filter((n) => n.nodeType === 1);
    if (!pageNodes.length || !isHp(pageNodes[0], 'p')) throw new Error('양식 본문 구조를 알 수 없습니다.');
    for (const n of Array.from(sec.childNodes)) sec.removeChild(n);

    let idSeed = 1900000000 + Math.floor(Math.random() * 100000000);
    const nextId = () => ++idSeed;

    records.forEach((rec, i) => {
      const clones = pageNodes.map((n) => n.cloneNode(true));
      if (i > 0) {
        makeFollowingPage(clones[0]);
        clones.forEach((c) => renumberObjects(c, nextId));
      }
      for (const c of clones) {
        const paras = [c, ...Array.from(c.getElementsByTagNameNS('*', 'p'))];
        for (const p of paras) {
          for (const q of splitMultiline(p, rec)) if (fillParagraph(q, rec)) dropLayoutCache(q);
        }
        sec.appendChild(c);
      }
    });

    const out = new JSZip();
    // mimetype은 압축하지 않고 맨 앞에 둔다 (hwpx 규칙)
    const mime = zip.file('mimetype');
    out.file('mimetype', mime ? await mime.async('string') : 'application/hwp+zip', { compression: 'STORE', createFolders: false });
    for (const name of Object.keys(zip.files)) {
      const f = zip.files[name];
      if (name === 'mimetype' || f.dir) continue;
      const body = name === SECTION ? serializeXml(doc) : await f.async('uint8array');
      out.file(name, body, { createFolders: false });
    }
    return out.generateAsync({
      type: 'blob',
      mimeType: 'application/hwp+zip',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
  }

  global.HWPX = { build, listFields };
})(window);
