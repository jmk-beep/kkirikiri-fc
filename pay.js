/*
 * 납부 해석: 입금액 3만원을 한 달분으로 보고, 어느 달 회비인지 맞춥니다.
 * 우선순위: 비고에 적힌 작년 미납분 > "N월에 납부"로 적힌 달 > (2달치 이상이면) 작년 미납분 > 그달 > 그해에 비어 있는 달
 * 결과는 회원마다 m.x에 넣습니다.
 *   cov[i]  i+1월 회비를 낸 입금 {y, m}      dep[i]  i+1월 입금이 메운 달 {list:[[년,월]], annual, next}
 *   unpaid  아직 안 낸 달                      type    year 연납 | mon 매달 | bulk 몰아서 | off 휴면·탈퇴
 *   old     작년에서 넘어온, 아직 안 낸 달
 */
const FEE = 30000, ANNUAL = 300000;

const MISS = /(\d[\d,\s월]*?)월?\s*(?:회비)?\s*미납/;
function owed(m) {
  const t = m.note.match(MISS);
  if (t) return [...new Set(t[1].match(/\d+/g).map(Number).filter((x) => x > 0 && x < 13))];
  return m.note.includes('납부') ? [] : m.c.flatMap((v, i) => (v === '미납' ? [i + 1] : []));
}
/* m.nx: 내년 연납으로 받은 입금의 자리. 비고에 "2027년 연납"처럼 내년이 적혀 있을 때만 찾습니다. */
const NEXT = /(\d{4})년\s*연납/;
const nextAt = (m, y) => {
  const t = m.note.match(NEXT);
  if (t && +t[1] === y + 1) for (let i = 11; i > 8; i--) if (m.c[i] >= ANNUAL) return i;
  return -1;
};
const annual = (m) => /연납|완납/.test(m.note.replace(NEXT, '')) || m.c.some((v, i) => v === '연납완료' || (v >= ANNUAL && i !== m.nx));
const isPay = (v) => typeof v === 'number' && v > 0;
const EXEMPT = (v) => typeof v === 'string' && v !== '' && !/납/.test(v);

function settle(years) {
  let prev = {};
  years.forEach((y) => {
    const next = {};
    y.members.forEach((m) => {
      const old = (prev[m.n] && prev[m.n].y === y.y - 1) ? prev[m.n] : null;
      m.nx = nextAt(m, y.y);
      const lock = new Set(owed(m).map((k) => k - 1));
      const x = m.x = { cov: Array(12).fill(null), dep: Array(12).fill(null), byPrev: !!(old && old.next) };
      // "8월에 납부"인데 8월 입금이 없으면 그 뒤 첫 입금을 가리키는 것으로 봅니다.
      const to = m.c.map((v) => {
        const k = typeof v === 'string' && !/\d{4}년/.test(v) && v.match(/(\d+)월에?\s*납부/);
        if (!k) return -1;
        for (let j = k[1] - 1; j < 12; j++) if (isPay(m.c[j])) return j;
        return -1;
      });
      let yearly = x.byPrev;
      m.c.forEach((v, t) => {
        if (!isPay(v)) return;
        const d = x.dep[t] = { list: [], annual: v >= ANNUAL, next: false };
        let n = Math.floor((d.annual ? v - ANNUAL : v) / FEE);
        const back = () => {
          while (n > 0 && old && old.arr.length) {
            const i = old.arr.shift();
            old.m.x.cov[i] = { y: y.y, m: t + 1 };
            d.list.push([y.y - 1, i + 1]); n--;
          }
        };
        const put = (i) => {
          if (n > 0 && !x.cov[i] && !lock.has(i) && !EXEMPT(m.c[i])) { x.cov[i] = { y: y.y, m: t + 1 }; d.list.push([y.y, i + 1]); n--; }
        };
        const each = (f) => { for (let i = 0; i < 12; i++) if (f(i)) put(i); };
        if (t === m.nx || (d.annual && yearly && t > 8)) d.next = true; // 30만원은 내년 몫, 나머지는 아래에서 올해 달에 맞춥니다.
        else if (d.annual) {
          back();
          yearly = true;
          m.c.forEach((c, i) => { if (!x.cov[i] && !EXEMPT(c)) x.cov[i] = { y: y.y, m: t + 1, annual: true }; });
          return;
        }
        if (old && old.when === t + 1) back();
        each((i) => i < t && to[i] === t);
        if (n > 1) back();
        put(t);
        each((i) => i > t && to[i] === t);
        each((i) => i < t && to[i] < t);
        back();
        each((i) => i > t && !isPay(m.c[i]) && to[i] < 0 && m.c[i] !== '미납');
        d.list.sort((a, b) => a[0] - b[0] || a[1] - b[1]);
      });
      if (annual(m)) m.c.forEach((c, i) => { if (!x.cov[i] && !isPay(c) && !EXEMPT(c) && !lock.has(i)) x.cov[i] = { y: x.byPrev ? y.y - 1 : y.y, m: x.byPrev ? 12 : 1, annual: true }; });
      const when = m.note.match(/(\d{4})년\s*(\d+)월에?\s*납부/);
      const arr = m.c.flatMap((v, i) => (!x.cov[i] && !EXEMPT(v) && (lock.has(i) || v === '미납' || /\d{4}년/.test(v) || (when && v !== '')) ? [i] : []));
      x.oldRef = old;
      next[m.n] = { y: y.y, m: m, arr: arr, when: when ? +when[2] : 0, next: x.dep.some((d) => d && d.next) };
    });
    prev = next;
  });
  // 뒤 연도의 입금까지 모두 반영된 다음에 미납과 유형을 정합니다.
  years.forEach((y) => y.members.forEach((m) => {
    const x = m.x;
    x.unpaid = owed(m).filter((k) => !x.cov[k - 1]);
    x.old = x.oldRef ? x.oldRef.arr.map((i) => i + 1) : [];
    delete x.oldRef;
    x.late = x.cov.filter((c, i) => c && !c.annual && c.y * 12 + c.m > y.y * 12 + i + 1).length;
    x.back = x.dep.reduce((s, d) => s + (d ? d.list.filter((l) => l[0] < y.y).length : 0), 0);
    x.type = !x.unpaid.length && (/휴면|탈퇴/.test(m.c[11] + m.note) || m.c.every((v) => EXEMPT(v))) ? 'off'
      : annual(m) || x.byPrev ? 'year' : x.late || x.back ? 'bulk' : 'mon';
  }));
}

/** 6,7,8 -> "6~8월" */
function monthsText(a) {
  const o = [];
  a.forEach((k) => { const l = o[o.length - 1]; if (l && l[1] === k - 1) l[1] = k; else o.push([k, k]); });
  return o.map(([s, e]) => (s === e ? s : e === s + 1 ? s + '·' + e : s + '~' + e)).join('·') + '월';
}
/** 입금 하나가 메운 달: ["작년 11·12월", "1월"] */
function depText(d, y) {
  const p = d.list.filter((l) => l[0] < y).map((l) => l[1]), c = d.list.filter((l) => l[0] === y).map((l) => l[1]);
  return [p.length ? '작년 ' + monthsText(p) : '', c.length ? monthsText(c) : ''].filter(Boolean);
}
if (typeof module !== 'undefined') module.exports = { ANNUAL, settle, owed, annual, monthsText, depText };
