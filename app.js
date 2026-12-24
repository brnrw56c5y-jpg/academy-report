/* =========================================================
   학원·PT 월간 리포트 메이커 — 100% 브라우저 클라이언트 사이드
   · 서버 전송 없음 (fetch/XHR 없음, CSP connect-src 'none')
   · 모든 데이터는 메모리에만 존재 (localStorage/sessionStorage 미사용)
   ========================================================= */
(function () {
  'use strict';

  /* ---------------- 상수 ---------------- */
  const KMONG_GIG_URL = 'https://kmong.com/gig/902371'; // 크몽 「학원·공부방 출결·성적·학부모 리포트 엑셀」 연결 자리

  const TERMS = {
    academy: {
      key: 'academy',
      person: '학생',
      guardian: '학부모',
      orgLabel: '학원명',
      staffLabel: '담당 선생님',
      orgDefault: '에메랄드 학원',
      staffDefault: '김하늘 선생님',
      reportTitle: '월간 학습 리포트',
      reportHeading: '월간 학습 리포트 문구',
      commentLabel: '선생님 한마디',
      payNoun: '수강료',
      payHeading: '수강료 결제·미납 안내 문구',
      selectTitle: '학생 선택',
      emoji: '📚',
      templateWord: '학원',
      metrics: [
        { field: 'score', label: '평균 점수', short: '평균 점수', unit: '점', min: 0, max: 100, step: 1, ph: '94' },
        { field: 'hw', label: '숙제 달성률(%)', short: '숙제 달성률', unit: '%', min: 0, max: 100, step: 1, ph: '98' },
      ],
      colHelp: ['이름', '출석', '지각', '결석', '평균 점수', '숙제 달성률(%)', '결제 예정일', '미납 금액(원)', '한 줄 코멘트'],
      colTip: '예) 출석·지각·결석은 횟수(숫자), 결제 예정일은 2026-12-25 형식, 미납 금액은 숫자만 적어도 자동 인식됩니다.',
    },
    pt: {
      key: 'pt',
      person: '회원',
      guardian: '회원',
      orgLabel: '센터명',
      staffLabel: '담당 트레이너',
      orgDefault: '그린 PT 스튜디오',
      staffDefault: '박트레이너',
      reportTitle: '월간 운동 리포트',
      reportHeading: '월간 운동 리포트 문구',
      commentLabel: '트레이너 한마디',
      payNoun: '이용료',
      payHeading: '이용료 결제·미납 안내 문구',
      selectTitle: '회원 선택',
      emoji: '💪',
      templateWord: 'PT',
      metrics: [
        { field: 'remain', label: '잔여 PT(회)', short: '잔여 PT', unit: '회', min: 0, max: 999, step: 1, ph: '4' },
        { field: 'weight', label: '체중 변화(kg)', short: '체중 변화', unit: 'kg', min: -99, max: 99, step: 0.1, ph: '-2.4' },
      ],
      colHelp: ['이름', '출석', '지각', '결석', '잔여 PT(회)', '체중 변화(kg)', '결제 예정일', '미납 금액(원)', '한 줄 코멘트'],
      colTip: '예) 체중 변화는 감량이면 -2.4, 증가면 1.2처럼 적어 주세요. “2.4kg 감량”처럼 적어도 자동으로 음수 처리됩니다.',
    },
  };

  const STAGE_META = {
    d3: { label: 'D-3 사전 안내', note: '결제 3일 전, 부드러운 사전 알림' },
    day: { label: '당일 안내', note: '결제 당일, 오늘 납부 안내' },
    overdue: { label: '연체 정중 안내', note: '기한이 지난 미납, 관계 상하지 않게 정중하게' },
  };

  const TONE_META = {
    warm: { label: '따뜻·격려형', noteAcademy: '학부모님이 읽기 좋은 다정한 말투', notePt: '회원님이 읽기 좋은 다정한 말투' },
    clean: { label: '깔끔 요약형', noteAll: '한눈에 들어오는 짧은 정리형' },
  };

  const CARD_W = 1080;
  const CARD_H = 1350;
  const FONT_STACK = '"Pretendard","Apple SD Gothic Neo","Malgun Gothic","Noto Sans CJK KR","Noto Sans KR",sans-serif';

  /* ---------------- 유틸 ---------------- */
  const $ = (sel, root) => (root || document).querySelector(sel);
  const $$ = (sel, root) => Array.from((root || document).querySelectorAll(sel));
  const pad2 = (n) => String(n).padStart(2, '0');

  function num(v) {
    if (v === '' || v === null || v === undefined) return null;
    const n = Number(v);
    return Number.isFinite(n) ? n : null;
  }
  function n0(v) { const n = num(v); return n === null ? 0 : n; }
  function numStr(n) { return String(Math.round(n * 10) / 10); }
  function fmtWon(n) { return Math.round(n).toLocaleString('ko-KR') + '원'; }
  function toISO(d) { return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; }
  function isoAddDays(base, days) { return toISO(new Date(base.getFullYear(), base.getMonth(), base.getDate() + days)); }

  function parseYMD(v) {
    if (v === '' || v === null || v === undefined) return null;
    if (v instanceof Date && !isNaN(v.getTime())) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
    const s = String(v).trim();
    let m = s.match(/^(\d{4})[.\-/]\s*(\d{1,2})[.\-/]\s*(\d{1,2})/);
    if (m) { const d = new Date(+m[1], +m[2] - 1, +m[3]); return isNaN(d.getTime()) ? null : d; }
    m = s.match(/^(\d{4})년\s*(\d{1,2})월\s*(\d{1,2})일?/);
    if (m) { const d = new Date(+m[1], +m[2] - 1, +m[3]); return isNaN(d.getTime()) ? null : d; }
    m = s.match(/^(\d{1,2})[.\-/]\s*(\d{1,2})$/);
    if (m) { const d = new Date(new Date().getFullYear(), +m[1] - 1, +m[2]); return isNaN(d.getTime()) ? null : d; }
    return null;
  }

  const DAY_NAMES = ['일', '월', '화', '수', '목', '금', '토'];

  function fmtDateKR(v, withDay) {
    const d = parseYMD(v);
    if (!d) return '';
    let out = `${d.getFullYear()}년 ${d.getMonth() + 1}월 ${d.getDate()}일`;
    if (withDay !== false) out += ` (${DAY_NAMES[d.getDay()]})`;
    return out;
  }
  function fmtDateShort(v) {
    const d = parseYMD(v);
    return d ? `${d.getMonth() + 1}/${d.getDate()}` : '';
  }

  function diffDays(v) {
    const d = parseYMD(v);
    if (!d) return null;
    const t = new Date();
    const today = new Date(t.getFullYear(), t.getMonth(), t.getDate());
    return Math.round((d.getTime() - today.getTime()) / 86400000);
  }

  function ddayText(dd) {
    if (dd === null) return '';
    if (dd > 0) return `D-${dd}`;
    if (dd === 0) return '오늘';
    return `D+${-dd}`;
  }

  function monthLabelOf(ym) {
    const m = String(ym || '').match(/^(\d{4})-(\d{1,2})/);
    const t = new Date();
    if (!m) return `${t.getFullYear()}년 ${t.getMonth() + 1}월`;
    return `${+m[1]}년 ${+m[2]}월`;
  }

  function attendance(row) {
    const present = Math.max(0, Math.round(n0(row.present)));
    const late = Math.max(0, Math.round(n0(row.late)));
    const absent = Math.max(0, Math.round(n0(row.absent)));
    const total = present + late + absent;
    const rate = total > 0 ? Math.round((present / total) * 100) : null;
    return { present, late, absent, total, rate };
  }

  function weightText(w) {
    if (w === null) return '';
    if (w === 0) return '변화 없음';
    if (w < 0) return `${numStr(Math.abs(w))}kg 감량`;
    return `${numStr(w)}kg 증가`;
  }

  function weightSigned(w) {
    if (w === null) return '';
    return `${w > 0 ? '+' : ''}${numStr(w)}kg`;
  }

  /* ---------------- 상태 ---------------- */
  let seq = 0;
  const nextId = () => 'p' + (++seq);
  const bootNow = new Date();
  const defaultMonth = `${bootNow.getFullYear()}-${pad2(bootNow.getMonth() + 1)}`;

  const state = {
    mode: 'academy',
    data: { academy: [], pt: [] },
    selected: { academy: null, pt: null },
    settings: {
      academy: { org: TERMS.academy.orgDefault, staff: TERMS.academy.staffDefault, month: defaultMonth },
      pt: { org: TERMS.pt.orgDefault, staff: TERMS.pt.staffDefault, month: defaultMonth },
    },
    tone: 'warm',
    stage: 'd3',
    stageTouched: false,
  };

  let cardCanvas = null;

  function mk(o) {
    return Object.assign({
      id: nextId(), name: '', present: 0, late: 0, absent: 0,
      score: null, hw: null, remain: null, weight: null,
      dueDate: '', unpaid: 0, comment: '',
    }, o);
  }

  /* 가상 샘플 5명 — 실제 인물·실데이터와 무관한 데모용 */
  function sampleRows(mode) {
    const t = new Date();
    const d = (n) => isoAddDays(t, n);
    if (mode === 'academy') {
      return [
        mk({ name: '김하은', present: 11, late: 1, absent: 0, score: 94, hw: 98, dueDate: d(3), unpaid: 320000, comment: '함수 단원 이해도가 크게 올라 문제 풀이 속도가 빨라졌어요.' }),
        mk({ name: '박서준', present: 10, late: 1, absent: 1, score: 86, hw: 82, dueDate: d(0), unpaid: 350000, comment: '어려운 도형 문제에서도 끝까지 포기하지 않고 풀어내는 힘이 생겼어요.' }),
        mk({ name: '이지우', present: 12, late: 0, absent: 0, score: 97, hw: 100, dueDate: d(10), unpaid: 0, comment: '오답 노트를 스스로 정리하는 습관이 자리 잡았어요. 이번 달 최고 성장!' }),
        mk({ name: '최민준', present: 9, late: 0, absent: 3, score: 78, hw: 65, dueDate: d(-5), unpaid: 280000, comment: '결석이 잦았지만 보강을 통해 밀린 진도를 잘 따라오고 있어요.' }),
        mk({ name: '정서아', present: 11, late: 2, absent: 0, score: 90, hw: 91, dueDate: d(6), unpaid: 0, comment: '서술형 답안 작성이 한층 깔끔해졌어요. 다음 달도 이 흐름 그대로!' }),
      ];
    }
    return [
      mk({ name: '강민수', present: 11, late: 0, absent: 1, remain: 4, weight: -2.4, dueDate: d(3), unpaid: 330000, comment: '코어 안정성이 좋아져 스쿼트 자세가 훨씬 깔끔해졌어요.' }),
      mk({ name: '윤지아', present: 12, late: 1, absent: 0, remain: 7, weight: -1.6, dueDate: d(0), unpaid: 350000, comment: '체중 감량과 함께 상체 라인이 잡히고 있어요. 식단 관리도 최고!' }),
      mk({ name: '오세훈', present: 9, late: 1, absent: 2, remain: 2, weight: 0.8, dueDate: d(-5), unpaid: 240000, comment: '근육량이 오르며 체중이 소폭 늘었어요. 컨디션 회복에 집중할게요.' }),
      mk({ name: '한지민', present: 12, late: 0, absent: 0, remain: 10, weight: -3.1, dueDate: d(6), unpaid: 0, comment: '꾸준한 유산소 병행으로 체력이 눈에 띄게 좋아졌어요.' }),
      mk({ name: '배도윤', present: 10, late: 2, absent: 0, remain: 5, weight: -0.9, dueDate: d(10), unpaid: 0, comment: '허리 통증이 줄고 어깨 가동성이 좋아졌어요. 유지 잘 하고 있어요!' }),
    ];
  }

  /* ---------------- 문구 생성 : 월간 리포트 ---------------- */
  function buildReport(mode, row, tone, settings) {
    const T = TERMS[mode];
    const acad = mode === 'academy';
    const name = String(row.name || '').trim() || `${T.person} 이름 미입력`;
    const org = String(settings.org || '').trim() || T.orgDefault;
    const staff = String(settings.staff || '').trim() || T.staffDefault;
    const monthText = monthLabelOf(settings.month);
    const att = attendance(row);
    const comment = String(row.comment || '').trim();

    const attLineWarm = att.total > 0
      ? `출석 ${att.present}회 · 지각 ${att.late}회 · 결석 ${att.absent}회 (출석률 ${att.rate}%)`
      : '출결 기록 없음';
    const attLineClean = att.total > 0
      ? `출석 ${att.present}회 / 지각 ${att.late}회 / 결석 ${att.absent}회 (출석률 ${att.rate}%)`
      : '출결 기록 없음';

    const score = num(row.score);
    const hw = num(row.hw);
    const remain = num(row.remain);
    const w = num(row.weight);

    const warmBullets = [`• 출결: ${attLineWarm}`];
    let cleanMetric = '';

    if (acad) {
      if (score !== null) warmBullets.push(`• 성적: 평균 ${numStr(score)}점`);
      if (hw !== null) warmBullets.push(`• 숙제 달성률: ${numStr(hw)}%`);
      const bits = [];
      if (score !== null) bits.push(`평균 ${numStr(score)}점`);
      if (hw !== null) bits.push(`숙제 달성률 ${numStr(hw)}%`);
      cleanMetric = bits.join(' · ');
    } else {
      if (remain !== null) warmBullets.push(`• 잔여 PT: ${numStr(remain)}회 남음`);
      if (w !== null) warmBullets.push(`• 체중 변화: ${weightSigned(w)} (${weightText(w)})`);
      const bits = [];
      if (remain !== null) bits.push(`잔여 PT ${numStr(remain)}회`);
      if (w !== null) bits.push(`체중 ${weightSigned(w)} (${weightText(w)})`);
      cleanMetric = bits.join(' · ');
    }

    if (tone === 'clean') {
      const lines = [];
      lines.push(`[${org}] ${monthText} ${T.reportTitle}`);
      lines.push('');
      lines.push(`▪ ${T.person}: ${name}`);
      lines.push(`▪ 출결: ${attLineClean}`);
      if (cleanMetric) lines.push(`▪ ${acad ? '성적' : '인바디'}: ${cleanMetric}`);
      if (comment) lines.push(`▪ 코멘트: ${comment}`);
      lines.push('');
      lines.push('감사합니다.');
      lines.push(`${org} ${staff}`);
      return lines.join('\n');
    }

    // 따뜻·격려형
    const lines = [];
    lines.push(`안녕하세요, ${name} ${T.guardian}님! ${acad ? '🌱' : '💪'}`);
    lines.push(`${org} ${monthText} ${T.reportTitle}입니다.`);
    lines.push('');
    lines.push(`📊 이번 달 ${name} ${T.person}의 기록`);
    lines.push(...warmBullets);
    lines.push('');
    lines.push(`💬 ${T.commentLabel}`);
    lines.push(comment || '이번 달도 정말 수고 많았어요!');
    lines.push('');
    lines.push(acad
      ? '한 달 동안 정말 수고 많았어요! 궁금한 점은 편하게 연락 주세요 😊'
      : '한 달 동안 정말 수고 많았어요! 다음 달도 함께 힘내요 😊');
    lines.push(`— ${org} · ${staff}`);
    return lines.join('\n');
  }

  /* ---------------- 문구 생성 : 결제·미납 안내 ---------------- */
  function buildPayment(mode, row, stage, settings) {
    const T = TERMS[mode];
    const name = String(row.name || '').trim() || `${T.person} 이름 미입력`;
    const greet = `${name} ${T.guardian}님`;
    const org = String(settings.org || '').trim() || T.orgDefault;
    const staff = String(settings.staff || '').trim() || T.staffDefault;
    const monthText = monthLabelOf(settings.month);
    const pay = T.payNoun;
    const dueKR = parseYMD(row.dueDate) ? fmtDateKR(row.dueDate) : '결제 예정일 미입력';
    const dd = diffDays(row.dueDate);
    const unpaid = Math.max(0, num(row.unpaid) || 0);
    const amount = unpaid > 0 ? fmtWon(unpaid) : '금액 미입력';
    const lines = [];

    if (stage === 'd3') {
      lines.push(`안녕하세요, ${greet}! ${org}입니다 🌿`);
      lines.push('');
      lines.push(`${monthText} ${pay} 결제 예정일 안내드립니다.`);
      lines.push(`• 결제 예정일: ${dueKR}${dd !== null ? ` (${ddayText(dd)})` : ''}`);
      lines.push(`• 결제 예정 금액: ${amount}`);
      lines.push('');
      if (dd !== null) {
        if (dd > 0) lines.push(`결제 예정일이 ${dd}일 남았습니다.`);
        else if (dd === 0) lines.push('오늘은 결제 예정일입니다.');
        else lines.push(`결제 예정일이 ${-dd}일 지났습니다.`);
      }
      lines.push('기한 내 편하게 납부해 주시면 감사하겠습니다.');
      lines.push('이미 납부하셨다면 이 메시지는 넘겨주세요 🙏');
      lines.push('');
      lines.push(`— ${org} ${staff}`);
      return lines.join('\n');
    }

    if (stage === 'day') {
      lines.push(`안녕하세요, ${greet}! ${org}입니다.`);
      lines.push('');
      lines.push(`${monthText} ${pay} 납부 안내드립니다.`);
      lines.push(`• 결제 예정일: ${dueKR}${dd === 0 ? ' (오늘)' : dd !== null ? ` (${ddayText(dd)})` : ''}`);
      lines.push(`• 결제 금액: ${amount}`);
      lines.push('');
      lines.push('오늘 중으로 납부해 주시면 감사하겠습니다.');
      lines.push('이미 납부하셨다면 이 메시지는 넘겨주세요 🙏');
      lines.push('');
      lines.push(`— ${org} ${staff}`);
      return lines.join('\n');
    }

    // 연체 정중 안내
    lines.push(`안녕하세요, ${greet}. ${org}입니다.`);
    lines.push('');
    if (dd === null) {
      lines.push(`${monthText} ${pay}가 아직 미납 상태로 확인되어 정중히 안내드립니다.`);
    } else if (dd < 0) {
      lines.push(`${monthText} ${pay}가 결제 예정일을 ${-dd}일 지나 아직 미납 상태로 확인되어 정중히 안내드립니다.`);
    } else if (dd === 0) {
      lines.push(`${monthText} ${pay} 오늘이 결제 예정일이며, 아직 미납 상태로 확인되어 안내드립니다.`);
    } else {
      lines.push(`${monthText} ${pay}가 아직 납부되지 않아 미리 안내드립니다.`);
    }
    lines.push(`• 결제 예정일: ${dueKR}${dd !== null ? ` (${ddayText(dd)})` : ''}`);
    lines.push(`• 미납 금액: ${amount}`);
    lines.push('');
    lines.push('혹시 이미 납부하셨거나 납부 일정 조정이 필요하시면 편하게 연락 주세요.');
    lines.push('확인 후 바로 처리해 드리겠습니다. 감사합니다.');
    lines.push('');
    lines.push(`— ${org} ${staff}`);
    return lines.join('\n');
  }

  /* =========================================================
     Canvas 카드 이미지 (1080 × 1350)
     ========================================================= */
  function font(weight, size) { return `${weight} ${size}px ${FONT_STACK}`; }

  function rr(ctx, x, y, w, h, r) {
    const rad = Math.min(r, w / 2, h / 2);
    ctx.beginPath();
    if (typeof ctx.roundRect === 'function') { ctx.roundRect(x, y, w, h, rad); return; }
    ctx.moveTo(x + rad, y);
    ctx.arcTo(x + w, y, x + w, y + h, rad);
    ctx.arcTo(x + w, y + h, x, y + h, rad);
    ctx.arcTo(x, y + h, x, y, rad);
    ctx.arcTo(x, y, x + w, y, rad);
    ctx.closePath();
  }
  function circle(ctx, x, y, r) { ctx.beginPath(); ctx.arc(x, y, r, 0, Math.PI * 2); }

  function wrapLines(ctx, text, maxWidth, maxLines) {
    const lines = [];
    const paras = String(text).split('\n');
    for (const para of paras) {
      let line = '';
      const tokens = para.split(/(\s+)/);
      for (const tk of tokens) {
        if (!tk) continue;
        if (ctx.measureText(line + tk).width <= maxWidth) { line += tk; continue; }
        if (line.trim()) { lines.push(line.replace(/\s+$/, '')); line = ''; }
        const piece = tk.replace(/^\s+/, '');
        if (!piece) continue;
        let chunk = '';
        for (const ch of piece) {
          if (chunk && ctx.measureText(chunk + ch).width > maxWidth) { lines.push(chunk); chunk = ''; }
          chunk += ch;
        }
        line = chunk;
      }
      if (line.trim()) lines.push(line.replace(/\s+$/, ''));
    }
    let out = lines.filter((l) => l.length > 0);
    if (out.length > maxLines) {
      out = out.slice(0, maxLines);
      let last = out[maxLines - 1];
      while (last.length > 1 && ctx.measureText(last + '…').width > maxWidth) last = last.slice(0, -1);
      out[maxLines - 1] = last + '…';
    }
    return out.length ? out : [''];
  }

  function truncateToWidth(ctx, text, maxWidth) {
    let s = String(text);
    if (ctx.measureText(s).width <= maxWidth) return s;
    while (s.length > 1 && ctx.measureText(s + '…').width > maxWidth) s = s.slice(0, -1);
    return s + '…';
  }

  function buildTiles(mode, row, att) {
    const acad = mode === 'academy';
    const tiles = [];
    tiles.push({
      label: '출석률',
      value: att.rate === null ? '–' : String(att.rate),
      unit: att.rate === null ? '' : '%',
      sub: att.total > 0 ? `출석 ${att.present} · 지각 ${att.late} · 결석 ${att.absent}` : '출결 기록 없음',
      color: '#141413',
    });
    if (acad) {
      const score = num(row.score);
      const hw = num(row.hw);
      tiles.push({
        label: '평균 점수',
        value: score === null ? '–' : numStr(score),
        unit: score === null ? '' : '점',
        sub: score === null ? '점수를 입력해 주세요' : '',
        color: '#141413',
      });
      tiles.push({
        label: '숙제 달성률',
        value: hw === null ? '–' : numStr(hw),
        unit: hw === null ? '' : '%',
        sub: hw === null ? '달성률을 입력해 주세요' : '',
        color: '#141413',
      });
    } else {
      const remain = num(row.remain);
      const w = num(row.weight);
      tiles.push({
        label: '잔여 PT',
        value: remain === null ? '–' : numStr(remain),
        unit: remain === null ? '' : '회',
        sub: remain === null ? '잔여 회차를 입력해 주세요' : '남은 수업',
        color: '#141413',
      });
      tiles.push({
        label: '체중 변화',
        value: w === null ? '–' : `${w > 0 ? '+' : ''}${numStr(w)}`,
        unit: w === null ? '' : 'kg',
        sub: w === null ? '체중 변화를 입력해 주세요' : weightText(w),
        color: '#141413',
      });
    }
    return tiles;
  }

  function drawCard(mode, row, settings) {
    const canvas = document.createElement('canvas');
    canvas.width = CARD_W;
    canvas.height = CARD_H;
    const ctx = canvas.getContext('2d');
    const T = TERMS[mode];
    const acad = mode === 'academy';
    const name = String(row.name || '').trim() || `${T.person} 이름 미입력`;
    const org = String(settings.org || '').trim() || T.orgDefault;
    const staff = String(settings.staff || '').trim() || T.staffDefault;
    const monthText = monthLabelOf(settings.month);
    const comment = String(row.comment || '').trim() || '이번 달도 정말 수고 많았어요!';
    const att = attendance(row);

    // 1) 배경
    const bg = ctx.createLinearGradient(0, 0, 0, CARD_H);
    bg.addColorStop(0, '#E8E6DC');
    bg.addColorStop(0.42, '#F5F4ED');
    bg.addColorStop(1, '#FAF9F5');
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, CARD_W, CARD_H);
    ctx.fillStyle = 'rgba(20,20,19,0.06)'; circle(ctx, 1020, 90, 260); ctx.fill();
    ctx.fillStyle = 'rgba(20,20,19,0.04)'; circle(ctx, 40, 1300, 230); ctx.fill();

    // 2) 메인 카드
    const CX = 44, CY = 44, CW = CARD_W - 88, CH = CARD_H - 88, CR = 46;
    ctx.save();
    ctx.shadowColor = 'rgba(20,20,19,0.16)';
    ctx.shadowBlur = 40;
    ctx.shadowOffsetY = 18;
    ctx.fillStyle = '#FAF9F5';
    rr(ctx, CX, CY, CW, CH, CR);
    ctx.fill();
    ctx.restore();

    // 3) 헤더 (카드 모서리에 맞춰 클립)
    const HH = 340;
    ctx.save();
    rr(ctx, CX, CY, CW, CH, CR);
    ctx.clip();

    const hg = ctx.createLinearGradient(CX, CY, CX + CW, CY + HH);
    hg.addColorStop(0, '#141413');
    hg.addColorStop(1, '#30302E');
    ctx.fillStyle = hg;
    ctx.fillRect(CX, CY, CW, HH);
    ctx.fillStyle = 'rgba(255,255,255,0.10)'; circle(ctx, CX + CW - 60, CY + 26, 190); ctx.fill();
    ctx.fillStyle = 'rgba(255,255,255,0.08)'; circle(ctx, CX + CW - 250, CY + 330, 120); ctx.fill();

    // 월간 리포트 pill
    const pillText = `${monthText} · ${T.reportTitle}`;
    ctx.font = font(700, 28);
    const pw = ctx.measureText(pillText).width + 48;
    ctx.fillStyle = 'rgba(255,255,255,0.20)';
    rr(ctx, CX + 52, CY + 44, pw, 54, 27);
    ctx.fill();
    ctx.fillStyle = '#FFFFFF';
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    ctx.fillText(pillText, CX + 52 + 24, CY + 44 + 28);

    // 이름
    let nameSize = 88;
    ctx.font = font(800, nameSize);
    while (ctx.measureText(name).width > 620 && nameSize > 44) {
      nameSize -= 4;
      ctx.font = font(800, nameSize);
    }
    const nameW = ctx.measureText(name).width;
    ctx.textBaseline = 'alphabetic';
    ctx.fillStyle = '#FFFFFF';
    ctx.fillText(name, CX + 52, CY + 212);

    // 학생/회원 태그
    ctx.font = font(700, 30);
    const tag = T.person;
    const tw = ctx.measureText(tag).width + 32;
    const tagX = CX + 52 + nameW + 20;
    ctx.fillStyle = 'rgba(255,255,255,0.22)';
    rr(ctx, tagX, CY + 212 - 56, tw, 48, 24);
    ctx.fill();
    ctx.fillStyle = '#FFFFFF';
    ctx.textBaseline = 'middle';
    ctx.fillText(tag, tagX + 16, CY + 212 - 32);

    // 기관 · 담당자
    ctx.font = font(600, 30);
    ctx.fillStyle = 'rgba(255,255,255,0.90)';
    ctx.fillText(truncateToWidth(ctx, `${org} · ${staff}`, CW - 220), CX + 52, CY + 278);

    // 오른쪽 이모지 배지
    ctx.fillStyle = 'rgba(255,255,255,0.18)';
    circle(ctx, CX + CW - 116, CY + 178, 76);
    ctx.fill();
    ctx.font = `62px ${FONT_STACK}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(T.emoji, CX + CW - 116, CY + 184);
    ctx.textAlign = 'left';

    ctx.restore();

    // 4) 본문
    const PAD = 52;
    const bodyX = CX + PAD;
    const bodyW = CW - PAD * 2;
    let y = CY + HH + 56;

    ctx.fillStyle = '#5E5D59';
    ctx.font = font(700, 27);
    ctx.textAlign = 'left';
    ctx.textBaseline = 'alphabetic';
    ctx.fillText('이번 달 한눈에', bodyX, y);
    y += 26;

    // 지표 타일 3개
    const tiles = buildTiles(mode, row, att);
    const gap = 18;
    const tileW = (bodyW - gap * 2) / 3;
    const tileH = 236;
    tiles.forEach((tile, i) => {
      const tx = bodyX + i * (tileW + gap);
      ctx.fillStyle = i === 0 ? '#E8E6DC' : '#F5F4ED';
      rr(ctx, tx, y, tileW, tileH, 28);
      ctx.fill();
      ctx.lineWidth = 2;
      ctx.strokeStyle = i === 0 ? '#C2C0B6' : '#DEDCD1';
      rr(ctx, tx, y, tileW, tileH, 28);
      ctx.stroke();

      ctx.fillStyle = '#5E5D59';
      ctx.font = font(700, 24);
      ctx.textBaseline = 'alphabetic';
      ctx.fillText(tile.label, tx + 24, y + 52);

      // 값 + 단위
      let vSize = 64;
      ctx.font = font(800, vSize);
      while (ctx.measureText(tile.value).width > tileW - 96 && vSize > 34) {
        vSize -= 4;
        ctx.font = font(800, vSize);
      }
      ctx.fillStyle = tile.color;
      ctx.fillText(tile.value, tx + 24, y + 138);
      const vw = ctx.measureText(tile.value).width;
      if (tile.unit) {
        ctx.font = font(700, 30);
        ctx.fillStyle = '#5E5D59';
        ctx.fillText(tile.unit, tx + 24 + vw + 6, y + 138);
      }
      if (tile.sub) {
        ctx.fillStyle = '#87867F';
        ctx.font = font(500, 20);
        const subLines = wrapLines(ctx, tile.sub, tileW - 44, 2);
        subLines.forEach((ln, k) => ctx.fillText(ln, tx + 24, y + 182 + k * 26));
      }
    });
    y += tileH + 38;

    // 5) 한마디 박스
    const commentH = 296;
    ctx.fillStyle = '#E8E6DC';
    rr(ctx, bodyX, y, bodyW, commentH, 30);
    ctx.fill();
    ctx.fillStyle = '#141413';
    rr(ctx, bodyX, y + 28, 10, commentH - 56, 5);
    ctx.fill();

    ctx.fillStyle = '#5E5D59';
    ctx.font = font(700, 27);
    ctx.textBaseline = 'alphabetic';
    ctx.fillText(`💬 ${T.commentLabel}`, bodyX + 44, y + 58);

    ctx.fillStyle = '#141413';
    ctx.font = font(500, 35);
    const cLines = wrapLines(ctx, comment, bodyW - 92, 3);
    cLines.forEach((ln, i) => ctx.fillText(ln, bodyX + 44, y + 122 + i * 52));

    y += commentH + 64;

    // 6) 마무리 인사
    ctx.fillStyle = '#141413';
    ctx.font = font(700, 33);
    ctx.textAlign = 'center';
    ctx.fillText(acad ? '한 달 동안 정말 수고 많았어요! 🌱' : '한 달 동안 정말 수고 많았어요! 💪', CX + CW / 2, y);
    ctx.textAlign = 'left';

    // 7) 푸터
    const fy = CY + CH - 54;
    ctx.strokeStyle = '#DEDCD1';
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(bodyX, fy - 42);
    ctx.lineTo(CX + CW - PAD, fy - 42);
    ctx.stroke();

    ctx.fillStyle = '#87867F';
    ctx.font = font(600, 24);
    ctx.fillText(truncateToWidth(ctx, org, bodyW * 0.42), bodyX, fy);
    ctx.textAlign = 'right';
    ctx.font = font(500, 22);
    ctx.fillText('🔒 서버 전송 없이 브라우저에서 생성', CX + CW - PAD, fy);
    ctx.textAlign = 'left';

    return canvas;
  }

  /* =========================================================
     DOM 렌더링
     ========================================================= */
  function currentSettings() { return state.settings[state.mode]; }
  function currentRows() { return state.data[state.mode]; }
  function currentRow() {
    const rows = currentRows();
    const id = state.selected[state.mode];
    return rows.find((r) => r.id === id) || null;
  }
  function currentTerms() { return TERMS[state.mode]; }

  function recommendStage(row) {
    const dd = diffDays(row && row.dueDate);
    if (dd === null) return state.stage;
    if (dd > 0) return 'd3';
    if (dd === 0) return 'day';
    return 'overdue';
  }

  function syncModeUI() {
    const T = currentTerms();
    $$('.mode-btn').forEach((b) => {
      const on = b.dataset.mode === state.mode;
      b.classList.toggle('active', on);
      b.setAttribute('aria-selected', on ? 'true' : 'false');
    });
    $('#orgLabel').textContent = T.orgLabel;
    $('#staffLabel').textContent = T.staffLabel;
    $('#orgInput').placeholder = `예: ${T.orgDefault}`;
    $('#staffInput').placeholder = `예: ${T.staffDefault}`;
    $('#modePersonWord').textContent = T.person;
    $('#addBtnLabel').textContent = `${T.person} 추가`;
    $('#selectTitleText').textContent = T.selectTitle;
    $('#reportHeadingText').textContent = T.reportHeading;
    $('#payHeadingText').textContent = T.payHeading;
    $('#kmongLink').href = KMONG_GIG_URL;

    // 설정 값
    const s = currentSettings();
    $('#orgInput').value = s.org;
    $('#staffInput').value = s.staff;
    $('#monthInput').value = s.month;

    // 열 도움말
    const help = $('#colsHelpBody');
    help.textContent = '';
    T.colHelp.forEach((c) => {
      const code = document.createElement('code');
      code.textContent = c;
      help.appendChild(code);
    });
    const tip = document.createElement('p');
    tip.className = 'cols-tip';
    tip.textContent = `${T.colTip} 열 순서는 달라도 되고, '학생명·과제 달성률·납부예정일' 같은 비슷한 이름도 자동으로 인식해요.`;
    help.appendChild(tip);

    syncToneUI();
    syncStageUI();
  }

  function syncToneUI() {
    const T = currentTerms();
    $$('#toneSeg button').forEach((b) => b.classList.toggle('active', b.dataset.tone === state.tone));
    $('#toneNote').textContent = state.tone === 'clean'
      ? TONE_META.clean.noteAll
      : (state.mode === 'academy' ? TONE_META.warm.noteAcademy : TONE_META.warm.notePt);
  }

  function syncStageUI() {
    $$('#stageSeg button').forEach((b) => b.classList.toggle('active', b.dataset.stage === state.stage));
    $('#stageNote').textContent = STAGE_META[state.stage].note;
  }

  /* ---------------- 명단 표 ---------------- */
  function buildRowEl(row) {
    const mode = state.mode;
    const T = TERMS[mode];
    const tr = document.createElement('tr');
    tr.dataset.id = row.id;
    if (row.id === state.selected[mode]) tr.classList.add('selected');

    // 선택 라디오
    const tdPick = document.createElement('td');
    tdPick.className = 'col-pick';
    tdPick.dataset.label = '리포트 대상';
    const radio = document.createElement('input');
    radio.type = 'radio';
    radio.className = 'pick-radio';
    radio.name = `pick-${mode}`;
    radio.value = row.id;
    radio.checked = row.id === state.selected[mode];
    radio.setAttribute('aria-label', `${row.name || T.person} 선택`);
    tdPick.appendChild(radio);
    tr.appendChild(tdPick);

    // 이름
    tr.appendChild(makeCell('이름', 'name', textInput(row.name, '이름', 'name-input', '이름')));

    // 출석/지각/결석
    tr.appendChild(makeCell('출석', 'present', numInputCell(row.present, { min: 0, max: 99, step: 1, ph: '11', cls: 'num-input' })));
    tr.appendChild(makeCell('지각', 'late', numInputCell(row.late, { min: 0, max: 99, step: 1, ph: '0', cls: 'num-input' })));
    tr.appendChild(makeCell('결석', 'absent', numInputCell(row.absent, { min: 0, max: 99, step: 1, ph: '0', cls: 'num-input' })));

    // 핵심 지표 2개
    const numericCells = {
      score: { min: 0, max: 100, step: 1, ph: '94', cls: 'num-input' },
      hw: { min: 0, max: 100, step: 1, ph: '98', cls: 'num-input' },
      remain: { min: 0, max: 999, step: 1, ph: '4', cls: 'num-input' },
      weight: { min: -99, max: 99, step: 0.1, ph: '-2.4', cls: 'num-input' },
    };
    T.metrics.forEach((m) => {
      tr.appendChild(makeCell(m.label, m.field, numInputCell(row[m.field], numericCells[m.field])));
    });

    // 결제 예정일
    const tdDate = makeCell('결제 예정일', 'dueDate', textInput(row.dueDate, '', 'date-input', '결제 예정일', 'date'));
    tr.appendChild(tdDate);

    // 미납 금액
    tr.appendChild(makeCell('미납 금액(원)', 'unpaid', numInputCell(row.unpaid, { min: 0, step: 1000, ph: '0', cls: 'num-input money-input' })));

    // 한 줄 코멘트
    const tdComment = makeCell('한 줄 코멘트', 'comment', textInput(row.comment, '예: 이번 달 많이 성장했어요!', 'comment-input', '한 줄 코멘트'));
    tr.appendChild(tdComment);

    // 삭제
    const tdDel = document.createElement('td');
    tdDel.className = 'col-del';
    tdDel.dataset.label = '';
    const del = document.createElement('button');
    del.type = 'button';
    del.className = 'row-del';
    del.dataset.action = 'del';
    del.setAttribute('aria-label', '이 줄 삭제');
    const sx = document.createElement('span'); sx.className = 'del-x'; sx.textContent = '×';
    const sw = document.createElement('span'); sw.className = 'del-word'; sw.textContent = '삭제';
    del.appendChild(sx); del.appendChild(sw);
    tdDel.appendChild(del);
    tr.appendChild(tdDel);

    return tr;
  }

  function makeCell(label, field, inputEl) {
    const td = document.createElement('td');
    td.dataset.label = label;
    inputEl.dataset.field = field;
    td.appendChild(inputEl);
    return td;
  }

  function textInput(value, ph, cls, ariaLabel, type) {
    const inp = document.createElement('input');
    inp.type = type || 'text';
    inp.className = `cell-input ${cls || ''}`.trim();
    inp.value = value === null || value === undefined ? '' : String(value);
    inp.placeholder = ph || '';
    if (ariaLabel) inp.setAttribute('aria-label', ariaLabel);
    inp.autocomplete = 'off';
    return inp;
  }

  function numInputCell(value, opt) {
    const inp = document.createElement('input');
    inp.type = 'number';
    inp.className = `cell-input ${opt.cls || ''}`.trim();
    inp.inputMode = 'decimal';
    if (opt.min !== undefined) inp.min = String(opt.min);
    if (opt.max !== undefined) inp.max = String(opt.max);
    if (opt.step !== undefined) inp.step = String(opt.step);
    inp.placeholder = opt.ph || '';
    inp.value = value === null || value === undefined ? '' : String(value);
    inp.autocomplete = 'off';
    return inp;
  }

  function renderTable() {
    const T = currentTerms();
    const rows = currentRows();

    // 헤더
    const thead = $('#peopleHead');
    thead.textContent = '';
    const trh = document.createElement('tr');
    const heads = ['선택', '이름', '출석', '지각', '결석', T.metrics[0].label, T.metrics[1].label, '결제 예정일', '미납 금액(원)', '한 줄 코멘트', ''];
    heads.forEach((h, i) => {
      const th = document.createElement('th');
      th.textContent = h;
      if (i === 0) th.style.textAlign = 'center';
      if (i === heads.length - 1) th.setAttribute('aria-label', '삭제');
      trh.appendChild(th);
    });
    thead.appendChild(trh);

    // 바디
    const tbody = $('#peopleBody');
    tbody.textContent = '';
    rows.forEach((row) => tbody.appendChild(buildRowEl(row)));

    $('#peopleTable').style.display = rows.length > 0 ? '' : 'none';
    $('#emptyState').hidden = rows.length > 0;
  }

  /* ---------------- 선택 칩 ---------------- */
  function renderChips() {
    const T = currentTerms();
    const wrap = $('#chips');
    wrap.textContent = '';
    const rows = currentRows();
    if (!rows.length) {
      const p = document.createElement('span');
      p.className = 'chips-empty';
      p.textContent = `명단에 ${T.person}을 추가하면 여기에서 골라볼 수 있어요.`;
      wrap.appendChild(p);
      return;
    }
    rows.forEach((row) => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'chip-person' + (row.id === state.selected[state.mode] ? ' active' : '');
      btn.dataset.id = row.id;
      const nm = document.createElement('span');
      nm.textContent = String(row.name || '').trim() || `${T.person} 이름 없음`;
      btn.appendChild(nm);

      const dd = diffDays(row.dueDate);
      if (dd !== null) {
        const b = document.createElement('span');
        b.className = 'chip-badge';
        b.textContent = ddayText(dd);
        btn.appendChild(b);
      }
      if (Math.max(0, num(row.unpaid) || 0) > 0) {
        const b2 = document.createElement('span');
        b2.className = 'chip-badge unpaid';
        b2.textContent = '미납';
        btn.appendChild(b2);
      }
      btn.addEventListener('click', () => selectPerson(row.id, { autoStage: true }));
      wrap.appendChild(btn);
    });
  }

  /* ---------------- 출력 갱신 ---------------- */
  function fitTextarea(ta) {
    if (!ta) return;
    ta.style.height = 'auto';
    const minH = parseFloat(window.getComputedStyle(ta).minHeight) || 0;
    ta.style.height = Math.max(minH, ta.scrollHeight + 4) + 'px';
  }
  function refitTextareas() {
    fitTextarea($('#reportText'));
    fitTextarea($('#payText'));
  }

  function refreshOutputs() {
    const row = currentRow();
    const T = currentTerms();
    const s = currentSettings();

    renderChips();

    const copyReportBtn = $('#copyReportBtn');
    const copyPayBtn = $('#copyPayBtn');
    const savePngBtn = $('#savePngBtn');

    if (!row) {
      $('#reportText').value = '명단에 학생·회원을 추가하거나 샘플을 불러오면 월간 리포트 문구가 여기에 자동으로 만들어집니다.';
      $('#payText').value = '명단에 학생·회원을 추가하면 결제·미납 안내 문구가 여기에 자동으로 만들어집니다.';
      refitTextareas();
      $('#reportMeta').textContent = '';
      $('#payMeta').textContent = '';
      $('#payStatus').textContent = '결제 예정일을 입력하면 D-day가 자동 계산돼요';
      $('#payStatus').className = 'pay-status';
      $('#payWarn').hidden = true;
      copyReportBtn.disabled = true;
      copyPayBtn.disabled = true;
      savePngBtn.disabled = true;
      $('#cardPreview').hidden = true;
      $('#cardEmpty').hidden = false;
      $('#cardEmpty').textContent = '명단을 입력하면 카드 이미지가 여기에 자동으로 만들어져요.';
      $('#cardMeta').textContent = '';
      cardCanvas = null;
      return;
    }

    // 1) 월간 리포트 문구
    const reportText = buildReport(state.mode, row, state.tone, s);
    $('#reportText').value = reportText;
    const toneLabel = TONE_META[state.tone].label;
    $('#reportMeta').textContent = `${String(row.name || '').trim() || T.person} · ${toneLabel} · ${reportText.length.toLocaleString('ko-KR')}자`;
    copyReportBtn.disabled = false;

    // 2) 결제·미납 안내 문구
    const payText = buildPayment(state.mode, row, state.stage, s);
    $('#payText').value = payText;
    refitTextareas();
    const unpaid = Math.max(0, num(row.unpaid) || 0);
    const dd = diffDays(row.dueDate);
    $('#payMeta').textContent = `${T.payNoun} · ${STAGE_META[state.stage].label} · ${unpaid > 0 ? fmtWon(unpaid) : '금액 미입력'}`;
    copyPayBtn.disabled = false;

    const statusEl = $('#payStatus');
    statusEl.className = 'pay-status';
    if (dd === null) {
      statusEl.textContent = '결제 예정일을 입력하면 D-day가 자동 계산돼요';
    } else if (dd > 0) {
      statusEl.textContent = `오늘 기준 ${ddayText(dd)} · 결제 예정일 ${fmtDateShort(row.dueDate)}`;
      statusEl.classList.add('ok');
    } else if (dd === 0) {
      statusEl.textContent = `오늘이 결제 예정일이에요 (${fmtDateShort(row.dueDate)})`;
      statusEl.classList.add('today');
    } else {
      statusEl.textContent = `오늘 기준 ${ddayText(dd)} · 결제 예정일 ${fmtDateShort(row.dueDate)}`;
      statusEl.classList.add('overdue');
    }

    const warns = [];
    if (unpaid <= 0) warns.push('미납·결제 예정 금액이 0원으로 입력돼 있어요. 금액을 입력하면 안내 문구에 바로 반영됩니다.');
    if (dd === null) warns.push('결제 예정일이 비어 있어요. 명단 표에서 날짜를 입력하면 D-day와 날짜가 채워집니다.');
    if (state.stage === 'overdue' && dd !== null && dd >= 0) warns.push('결제 예정일이 아직 지나지 않았어요. 지금은 D-3 사전 안내나 당일 안내가 더 자연스럽습니다.');
    const warnEl = $('#payWarn');
    if (warns.length) { warnEl.textContent = '⚠️ ' + warns.join(' '); warnEl.hidden = false; }
    else { warnEl.hidden = true; warnEl.textContent = ''; }

    // 3) 카드 이미지
    try {
      cardCanvas = drawCard(state.mode, row, s);
      const url = cardCanvas.toDataURL('image/png');
      const img = $('#cardPreview');
      img.src = url;
      img.hidden = false;
      img.alt = `${String(row.name || T.person).trim()} ${monthLabelOf(s.month)} ${T.reportTitle} 카드 미리보기`;
      $('#cardEmpty').hidden = true;
      $('#cardMeta').textContent = `${String(row.name || '').trim() || T.person} · 1080×1350 PNG`;
      savePngBtn.disabled = false;
    } catch (e) {
      cardCanvas = null;
      $('#cardPreview').hidden = true;
      $('#cardEmpty').hidden = false;
      $('#cardEmpty').textContent = '카드 이미지를 만들지 못했어요. 브라우저를 새로고침한 뒤 다시 시도해 주세요.';
      savePngBtn.disabled = true;
    }
  }

  let refreshTimer = null;
  function scheduleRefresh() {
    clearTimeout(refreshTimer);
    refreshTimer = setTimeout(refreshOutputs, 110);
  }

  /* ---------------- 선택 ---------------- */
  function selectPerson(id, opt) {
    const options = opt || {};
    const rows = currentRows();
    if (!rows.some((r) => r.id === id)) id = rows.length ? rows[0].id : null;
    state.selected[state.mode] = id;

    $$('#peopleBody tr').forEach((tr) => {
      const on = tr.dataset.id === id;
      tr.classList.toggle('selected', on);
      const radio = $('.pick-radio', tr);
      if (radio) radio.checked = on;
    });

    if (options.autoStage !== false) {
      const row = currentRow();
      state.stageTouched = false;
      if (row) state.stage = recommendStage(row);
      syncStageUI();
    }
    refreshOutputs();
  }

  /* ---------------- 토스트 / 복사 / 다운로드 ---------------- */
  let toastTimer = null;
  function toast(msg) {
    const el = $('#toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.remove('show'), 2400);
  }

  function flashButton(btn, text) {
    const label = $('.btn-label', btn);
    if (!label) return;
    if (!btn.dataset.origLabel) btn.dataset.origLabel = label.textContent;
    label.textContent = text;
    clearTimeout(btn._flashTimer);
    btn._flashTimer = setTimeout(() => { label.textContent = btn.dataset.origLabel; }, 1600);
  }

  async function copyFromTextarea(ta, btn) {
    const text = ta.value;
    if (!text || btn.disabled) return;
    let ok = false;
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
        ok = true;
      }
    } catch (e) { ok = false; }
    if (!ok) {
      try {
        const wasReadonly = ta.hasAttribute('readonly');
        if (wasReadonly) ta.removeAttribute('readonly');
        ta.focus();
        ta.select();
        ta.setSelectionRange(0, text.length);
        ok = document.execCommand('copy');
        if (wasReadonly) ta.setAttribute('readonly', 'readonly');
        ta.blur();
        if (window.getSelection) window.getSelection().removeAllRanges();
      } catch (e2) { ok = false; }
    }
    if (ok) {
      flashButton(btn, '✓ 복사됐어요!');
      toast('복사 완료! 카톡에 바로 붙여넣으세요.');
    } else {
      toast('복사에 실패했어요. 문구를 길게 눌러 직접 복사해 주세요.');
    }
  }

  function safeFileName(s) {
    return String(s || '').trim().replace(/[\\/:*?"<>|]/g, '').replace(/\s+/g, '_') || '리포트';
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  }

  function savePng() {
    const row = currentRow();
    if (!row || !cardCanvas) return;
    const T = currentTerms();
    const s = currentSettings();
    const fname = `월간리포트_${safeFileName(row.name || T.person)}_${s.month || defaultMonth}.png`;
    if (typeof cardCanvas.toBlob !== 'function') {
      const a = document.createElement('a');
      a.href = cardCanvas.toDataURL('image/png');
      a.download = fname;
      document.body.appendChild(a); a.click(); a.remove();
      toast('PNG 카드가 저장됐어요! 카톡에 바로 보내보세요.');
      return;
    }
    cardCanvas.toBlob((blob) => {
      if (!blob) { toast('이미지 저장에 실패했어요. 다시 시도해 주세요.'); return; }
      downloadBlob(blob, fname);
      const btn = $('#savePngBtn');
      flashButton(btn, '✓ 저장됐어요!');
      toast('PNG 카드가 저장됐어요! 카톡에 바로 보내보세요.');
    }, 'image/png');
  }

  /* =========================================================
     CSV / 엑셀 가져오기·양식 내보내기
     ========================================================= */
  const FIELD_ALIASES = {
    name: ['이름', '성명', '학생명', '회원명', '학생이름', '회원이름', 'name'],
    present: ['출석', '출석횟수', '출석수', '참석', 'attend'],
    late: ['지각', '지각횟수', '지각수'],
    absent: ['결석', '결석횟수', '결석수'],
    score: ['평균점수', '점수', '성적', '평균', '시험점수', 'score'],
    hw: ['숙제달성률', '숙제', '과제달성률', '과제', '달성률', '숙제이행률', 'hw'],
    remain: ['잔여pt', '잔여회차', '잔여pt회차', 'pt잔여회차', '잔여', '남은회차', 'remain'],
    weight: ['체중변화', '체중변화kg', '체중변화량', '체중', '체중차이', 'weight'],
    dueDate: ['결제예정일', '납부예정일', '결제일', '납기일', '예정일', 'duedate'],
    unpaid: ['미납금액', '미납액', '미납', '미수금', '결제예정금액', '금액', 'unpaid'],
    comment: ['코멘트', '한줄코멘트', '메모', '비고', 'comment'],
  };

  function normHeader(h) {
    return String(h == null ? '' : h)
      .replace(/\(.*?\)/g, '')
      .replace(/[\s_\-/·:\[\]{}]/g, '')
      .toLowerCase();
  }

  const HEADER_LOOKUP = (function () {
    const map = new Map();
    Object.keys(FIELD_ALIASES).forEach((field) => {
      FIELD_ALIASES[field].forEach((alias) => map.set(normHeader(alias), field));
    });
    return map;
  })();

  function decodeCsv(buf) {
    let text;
    try {
      text = new TextDecoder('utf-8', { fatal: true }).decode(buf);
    } catch (e) {
      try { text = new TextDecoder('euc-kr').decode(buf); }
      catch (e2) { text = new TextDecoder('utf-8').decode(buf); }
    }
    if (text.charCodeAt(0) === 0xFEFF) text = text.slice(1);
    return text;
  }

  function parseNumCell(v) {
    if (v === '' || v === null || v === undefined) return null;
    if (typeof v === 'number' && Number.isFinite(v)) return v;
    const s = String(v).replace(/[−–]/g, '-').replace(/,/g, '').replace(/\s/g, '');
    const m = s.match(/-?\d+(\.\d+)?/);
    return m ? Number(m[0]) : null;
  }

  function parseWeightCell(v) {
    let n = parseNumCell(v);
    if (n === null) return null;
    const s = String(v);
    if ((s.indexOf('감량') >= 0 || s.indexOf('감소') >= 0) && n > 0) n = -n;
    if ((s.indexOf('증가') >= 0 || s.indexOf('증량') >= 0) && n < 0) n = -n;
    return Math.round(n * 10) / 10;
  }

  function parseDateCell(v) {
    if (v === '' || v === null || v === undefined) return '';
    if (v instanceof Date && !isNaN(v.getTime())) return toISO(v);
    if (typeof v === 'number' && v > 20000 && v < 80000) {
      const dt = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000);
      return `${dt.getUTCFullYear()}-${pad2(dt.getUTCMonth() + 1)}-${pad2(dt.getUTCDate())}`;
    }
    const str = String(v).trim();
    const s = str.replace(/년|월/g, '-').replace(/일/g, '').replace(/\./g, '-').replace(/\//g, '-');
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return `${m[1]}-${pad2(+m[2])}-${pad2(+m[3])}`;
    m = str.match(/^(\d{1,2})[.\-/](\d{1,2})$/);
    if (m) return `${new Date().getFullYear()}-${pad2(+m[1])}-${pad2(+m[2])}`;
    return '';
  }

  function mapSheetRows(json) {
    if (!json || !json.length) return { rows: [], detected: [], error: '파일에 읽을 수 있는 행이 없어요. 첫 줄에 열 이름(헤더)이 있는지 확인해 주세요.' };
    const detected = Object.keys(json[0] || {});
    const mappedCols = detected.map((k) => HEADER_LOOKUP.get(normHeader(k)) || null);
    if (mappedCols.indexOf('name') < 0) {
      return {
        rows: [],
        detected,
        error: `'이름' 열을 찾지 못했어요. 첫 줄(헤더)에 '이름' 열이 있는지 확인해 주세요. 감지된 열: ${detected.slice(0, 12).join(', ') || '(없음)'}`,
      };
    }
    const rows = [];
    json.forEach((raw) => {
      if (!raw || typeof raw !== 'object') return;
      const m = {};
      detected.forEach((k, i) => {
        const f = mappedCols[i];
        if (f && !(f in m)) m[f] = raw[k];
      });
      const name = String(m.name == null ? '' : m.name).trim();
      if (!name) return; // 이름 없는 빈 줄은 건너뜀
      const scoreRaw = parseNumCell(m.score);
      const hwRaw = parseNumCell(m.hw);
      const remainRaw = parseNumCell(m.remain);
      rows.push(mk({
        name: name.slice(0, 30),
        present: Math.max(0, Math.round(parseNumCell(m.present) || 0)),
        late: Math.max(0, Math.round(parseNumCell(m.late) || 0)),
        absent: Math.max(0, Math.round(parseNumCell(m.absent) || 0)),
        score: scoreRaw === null ? null : Math.round(scoreRaw * 10) / 10,
        hw: hwRaw === null ? null : Math.round(hwRaw * 10) / 10,
        remain: remainRaw === null ? null : Math.max(0, Math.round(remainRaw)),
        weight: parseWeightCell(m.weight),
        dueDate: parseDateCell(m.dueDate),
        unpaid: Math.max(0, Math.round(parseNumCell(m.unpaid) || 0)),
        comment: String(m.comment == null ? '' : m.comment).trim().slice(0, 200),
      }));
    });
    return { rows, detected, error: null };
  }

  function showUploadMsg(type, text) {
    const el = $('#uploadMsg');
    el.className = `upload-msg ${type}`;
    el.textContent = text;
    el.hidden = false;
  }
  function clearUploadMsg() {
    const el = $('#uploadMsg');
    el.hidden = true;
    el.textContent = '';
    el.className = 'upload-msg';
  }

  async function handleFile(file) {
    if (!file) return;
    clearUploadMsg();
    if (!window.XLSX) {
      showUploadMsg('err', '엑셀·CSV 읽기 모듈을 불러오지 못했어요. 페이지를 새로고침한 뒤 다시 시도해 주세요.');
      return;
    }
    try {
      const buf = await file.arrayBuffer();
      const lower = String(file.name || '').toLowerCase();
      let json;
      if (lower.endsWith('.csv') || file.type === 'text/csv') {
        const text = decodeCsv(buf);
        const wb = XLSX.read(text, { type: 'string' });
        const ws = wb.Sheets[wb.SheetNames[0]];
        json = ws ? XLSX.utils.sheet_to_json(ws, { defval: '', raw: true }) : [];
      } else {
        const wb = XLSX.read(buf, { type: 'array', cellDates: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        json = ws ? XLSX.utils.sheet_to_json(ws, { defval: '', raw: true }) : [];
      }
      const result = mapSheetRows(json);
      if (result.error) {
        showUploadMsg('err', `❌ ${result.error}`);
        return;
      }
      if (!result.rows.length) {
        showUploadMsg('err', "❌ '이름'이 채워진 행이 없어요. 명단을 확인한 뒤 다시 올려 주세요.");
        return;
      }
      const mode = state.mode;
      state.data[mode] = result.rows;
      state.selected[mode] = result.rows[0].id;
      renderTable();
      selectPerson(result.rows[0].id, { autoStage: true });
      showUploadMsg('ok', `✅ ${result.rows.length}명을 불러왔어요 — ${file.name} · 파일은 이 브라우저 안에서만 읽었고 어디에도 저장되지 않았습니다.`);
      toast(`${result.rows.length}명 명단을 불러왔어요!`);
    } catch (e) {
      showUploadMsg('err', '❌ 파일을 읽지 못했어요. CSV(UTF-8/EUC-KR) 또는 엑셀(.xlsx) 파일인지 확인해 주세요.');
    }
  }

  function csvCell(v) {
    const s = String(v == null ? '' : v);
    return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
  }

  function downloadTemplate() {
    const T = currentTerms();
    const headers = ['이름', '출석', '지각', '결석', ...T.metrics.map((m) => m.label), '결제 예정일', '미납 금액(원)', '한 줄 코멘트'];
    const csv = '\uFEFF' + headers.map(csvCell).join(',') + '\r\n';
    downloadBlob(new Blob([csv], { type: 'text/csv;charset=utf-8' }), `${T.templateWord}_월간리포트_입력양식.csv`);
    toast('CSV 입력 양식을 내려받았어요. 엑셀로 열어 작성해 보세요.');
  }

  function addRow() {
    const row = mk({ name: '' });
    currentRows().push(row);
    state.selected[state.mode] = row.id;
    renderTable();
    selectPerson(row.id, { autoStage: false });
    // 새 줄 이름 칸으로 포커스
    const tr = $(`#peopleBody tr[data-id="${row.id}"]`);
    const nameInp = tr && $('input[data-field="name"]', tr);
    if (nameInp) nameInp.focus();
    toast(`빈 ${currentTerms().person} 줄을 추가했어요. 이름부터 입력해 보세요.`);
  }

  function deleteRow(id) {
    const rows = currentRows();
    const idx = rows.findIndex((r) => r.id === id);
    if (idx < 0) return;
    const removed = rows.splice(idx, 1)[0];
    if (state.selected[state.mode] === id) {
      const next = rows[Math.min(idx, rows.length - 1)];
      state.selected[state.mode] = next ? next.id : null;
      state.stageTouched = false;
      if (next) state.stage = recommendStage(next);
      syncStageUI();
    }
    renderTable();
    refreshOutputs();
    toast(`'${removed.name || currentTerms().person}' 줄을 삭제했어요.`);
  }

  function loadSample() {
    const mode = state.mode;
    state.data[mode] = sampleRows(mode);
    state.selected[mode] = state.data[mode][0].id;
    state.stageTouched = false;
    state.stage = recommendStage(state.data[mode][0]);
    syncStageUI();
    clearUploadMsg();
    renderTable();
    selectPerson(state.data[mode][0].id, { autoStage: true });
    toast(`✨ 가상 샘플 ${state.data[mode].length}명을 불러왔어요.`);
  }

  function setMode(mode) {
    if (!TERMS[mode] || state.mode === mode) return;
    state.mode = mode;
    clearUploadMsg();
    syncModeUI();
    renderTable();
    const rows = currentRows();
    const sel = rows.some((r) => r.id === state.selected[mode]) ? state.selected[mode] : (rows[0] ? rows[0].id : null);
    selectPerson(sel, { autoStage: true });
    toast(mode === 'academy' ? '🎓 학원·공부방 모드로 전환했어요' : '💪 PT·필라테스 모드로 전환했어요');
  }

  /* =========================================================
     이벤트 연결
     ========================================================= */
  function bindEvents() {
    // 업종 전환
    $$('.mode-btn').forEach((btn) => btn.addEventListener('click', () => setMode(btn.dataset.mode)));

    // 설정 입력
    $('#orgInput').addEventListener('input', (e) => {
      currentSettings().org = e.target.value;
      scheduleRefresh();
    });
    $('#staffInput').addEventListener('input', (e) => {
      currentSettings().staff = e.target.value;
      scheduleRefresh();
    });
    $('#monthInput').addEventListener('input', (e) => {
      currentSettings().month = e.target.value || defaultMonth;
      scheduleRefresh();
    });

    // 명단 툴바
    $('#fileInput').addEventListener('change', (e) => {
      const file = e.target.files && e.target.files[0];
      handleFile(file).finally(() => { e.target.value = ''; });
    });
    $('#tplBtn').addEventListener('click', downloadTemplate);
    $('#sampleBtn').addEventListener('click', loadSample);
    $('#addBtn').addEventListener('click', addRow);

    // 명단 표 이벤트 (위임)
    const tbody = $('#peopleBody');
    tbody.addEventListener('input', (e) => {
      const inp = e.target.closest('input.cell-input');
      if (!inp) return;
      const tr = inp.closest('tr');
      const row = currentRows().find((r) => r.id === tr.dataset.id);
      if (!row) return;
      const field = inp.dataset.field;
      const raw = inp.value;
      switch (field) {
        case 'name': row.name = raw.slice(0, 30); updateRowA11y(row, tr); break;
        case 'comment': row.comment = raw.slice(0, 200); break;
        case 'dueDate': row.dueDate = raw; break;
        case 'present': case 'late': case 'absent':
          row[field] = raw === '' ? 0 : Math.max(0, Math.round(Number(raw) || 0));
          break;
        case 'unpaid':
          row.unpaid = raw === '' ? 0 : Math.max(0, Math.round(Number(raw) || 0));
          break;
        default: {
          // 지표 (score, hw, remain, weight)
          if (raw === '') row[field] = null;
          else {
            const n = Number(raw);
            row[field] = Number.isFinite(n) ? n : null;
          }
        }
      }
      if (field === 'dueDate' && row.id === state.selected[state.mode] && !state.stageTouched) {
        const rec = recommendStage(row);
        if (rec !== state.stage) { state.stage = rec; syncStageUI(); }
      }
      scheduleRefresh();
    });
    tbody.addEventListener('change', (e) => {
      const radio = e.target.closest('input.pick-radio');
      if (radio) { selectPerson(radio.value, { autoStage: true }); return; }
      // 날짜·숫자 입력 확정 후 표시 정리(값 범위 보정)
      const inp = e.target.closest('input.cell-input');
      if (inp && inp.type === 'date') scheduleRefresh();
    });
    tbody.addEventListener('click', (e) => {
      const tr = e.target.closest('tr');
      if (!tr) return;
      const delBtn = e.target.closest('button[data-action="del"]');
      if (delBtn) { e.stopPropagation(); deleteRow(tr.dataset.id); return; }
      if (e.target.closest('input.pick-radio')) return; // change 이벤트에서 처리
      if (tr.dataset.id !== state.selected[state.mode]) selectPerson(tr.dataset.id, { autoStage: true });
    });
    tbody.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && e.target.matches('input.cell-input')) {
        e.preventDefault();
        e.target.blur();
      }
    });

    // 톤 / 단계
    $('#toneSeg').addEventListener('click', (e) => {
      const b = e.target.closest('button[data-tone]');
      if (!b) return;
      state.tone = b.dataset.tone;
      syncToneUI();
      refreshOutputs();
    });
    $('#stageSeg').addEventListener('click', (e) => {
      const b = e.target.closest('button[data-stage]');
      if (!b) return;
      state.stage = b.dataset.stage;
      state.stageTouched = true;
      syncStageUI();
      refreshOutputs();
    });

    // 복사 / 저장
    $('#copyReportBtn').addEventListener('click', () => copyFromTextarea($('#reportText'), $('#copyReportBtn')));
    $('#copyPayBtn').addEventListener('click', () => copyFromTextarea($('#payText'), $('#copyPayBtn')));
    $('#savePngBtn').addEventListener('click', savePng);

    // 창 크기 변경 시 문구 상자 높이 재계산
    let resizeTimer = null;
    window.addEventListener('resize', () => {
      clearTimeout(resizeTimer);
      resizeTimer = setTimeout(refitTextareas, 160);
    });
  }

  function updateRowA11y(row, tr) {
    const radio = $('.pick-radio', tr);
    if (radio) radio.setAttribute('aria-label', `${row.name || currentTerms().person} 선택`);
  }

  /* ---------------- 시작 ---------------- */
  function init() {
    state.data.academy = sampleRows('academy');
    state.data.pt = sampleRows('pt');
    state.selected.academy = state.data.academy[0].id;
    state.selected.pt = state.data.pt[0].id;

    bindEvents();
    syncModeUI();
    renderTable();
    state.stage = recommendStage(state.data.academy[0]);
    state.stageTouched = false;
    syncStageUI();
    selectPerson(state.data.academy[0].id, { autoStage: true });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();
