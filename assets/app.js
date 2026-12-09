/* Ôn thi UDCNTT nâng cao – SPA thuần JS, dữ liệu trong window.DATA */
(function () {
  'use strict';
  const D = window.DATA;
  const $app = document.getElementById('app');
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const LETTERS = 'ABCDEFGH';
  const store = {
    get(k, d) { try { return JSON.parse(localStorage.getItem('udcntt.' + k)) ?? d; } catch (e) { return d; } },
    set(k, v) { try { localStorage.setItem('udcntt.' + k, JSON.stringify(v)); } catch (e) { } }
  };
  const shuffle = a => { a = a.slice(); for (let i = a.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [a[i], a[j]] = [a[j], a[i]]; } return a; };
  const modOf = t => t[0]; // w/x/p
  const MODNAME = { w: 'Word', x: 'Excel', p: 'PowerPoint' };
  const MODKEY = { w: 'word', x: 'excel', p: 'powerpoint' };
  const KEYMOD = { word: 'w', excel: 'x', powerpoint: 'p' };
  const extOf = f => (f.split('.').pop() || '').toLowerCase();
  const fileLink = (f, label) => `<a href="${esc(f)}" target="_blank" rel="noopener"><span class="ext ${extOf(f)}">${extOf(f).toUpperCase()}</span>${esc(label)}</a>`;
  const Q = {}; // id -> question
  D.quiz.pool.forEach(q => Q[q.id] = q);
  Object.entries(D.quiz.examQs).forEach(([id, q]) => { if (!Q[id]) Q[id] = q; });
  const topicCount = {};
  D.quiz.pool.forEach(q => topicCount[q.t] = (topicCount[q.t] || 0) + 1);

  function setNav(sec) {
    document.querySelectorAll('#nav a').forEach(a => a.classList.toggle('on', a.dataset.sec === sec));
    document.body.classList.remove('nav-open');
  }
  function render(html, sec) { $app.innerHTML = html; setNav(sec); }

  /* ---------------- Trang chủ ---------------- */
  function home() {
    const nq = D.quiz.pool.length, ne = D.quiz.exams.length, np = D.practice.length;
    render(`
    <section class="hero">
      <div class="eyebrow">Thông tư 03/2014/TT-BTTTT · Word · Excel · PowerPoint</div>
      <h1>Ôn thi chứng chỉ Ứng dụng CNTT nâng cao</h1>
      <p>Tài liệu gốc được số hóa, hệ thống kiến thức theo chủ đề, ngân hàng trắc nghiệm có chấm điểm và hướng dẫn giải từng bước cho toàn bộ đề thực hành.</p>
      <div class="kv"><div><b>${nq}</b>câu trắc nghiệm</div><div><b>${ne}</b>đề trắc nghiệm</div><div><b>${np}</b>đề thực hành có lời giải</div><div><b>24</b>bài luyện thêm</div></div>
    </section>
    <div class="grid">
      <a class="card" href="#/tai-lieu"><div class="num">01</div><h3>Tài liệu gốc</h3><p>Đề cương, hướng dẫn thực hành, đề thi thử, 15 đề trắc nghiệm và ngân hàng câu hỏi có đáp án.</p></a>
      <a class="card" href="#/ly-thuyet"><div class="num">02</div><h3>Lý thuyết & trắc nghiệm</h3><p>Kiến thức theo chủ đề, ý hay thi được đánh dấu. Luyện theo đề, trộn đề, theo chủ đề và câu hay sai.</p></a>
      <a class="card" href="#/thuc-hanh"><div class="num">03</div><h3>Thực hành nâng cao</h3><p>11 đề thi thật kèm ảnh đề, bài mẫu và hướng dẫn từng bước. Ôn theo đề hoặc theo dạng bài.</p></a>
      <a class="card" href="#/luyen-them"><div class="num">04</div><h3>Bài luyện thêm</h3><p>10 đề Excel, 10 đề PowerPoint, 4 đề Word cơ bản kèm hướng dẫn giải.</p></a>
    </div>
    <div class="section-title">Cấu trúc bài thi</div>
    <div class="rich">
      <ul>
        <li><strong>Lý thuyết</strong>: trắc nghiệm trên máy, câu hỏi lấy từ ngân hàng khoảng 450 câu (mỗi mô đun 150 câu). Làm hết các đề ở phần 02 và ôn lại mục <em>Câu hay sai</em>.</li>
        <li><strong>Thực hành 60 phút, 3 câu</strong>: Câu 1 Word, Câu 2 Excel, Câu 3 PowerPoint. Lưu bài đúng thư mục và tên file theo đề, ví dụ <code>E:\\ThiCC\\sbd_cau1.docx</code>, <code>sbd_cau2.xlsx</code>, <code>sbd_cau3.pptx</code> (sbd là số báo danh).</li>
        <li>Excel gần như đề nào cũng có: <strong>tách mã bằng LEFT/RIGHT/MID → tra bảng bằng VLOOKUP/HLOOKUP → IF lồng → SUMIF</strong>, kèm kẻ khung, font Times New Roman 13 và <strong>định dạng trang in (A4, Landscape, lề, căn giữa Horizontally)</strong>.</li>
        <li>PowerPoint gần như cố định: <strong>Slide Master (font, căn 2 bên, màu nền) + Header & Footer (số trang, ngày Vietnamese, trừ slide đầu) + Animation/Transition khác nhau + biểu đồ</strong>.</li>
        <li>Word xoay quanh: <strong>WordArt, Drop Cap, cột, Style/Heading, mục lục, Caption, Cross-reference, Bookmark, Hyperlink, Footnote, trộn thư, mật khẩu</strong>.</li>
      </ul>
    </div>`, '');
  }

  /* ---------------- Phần 1: Tài liệu gốc ---------------- */
  function taiLieu(parts) {
    const [sub, id] = parts;
    if (sub === 'doc') {
      const d = D.docs.find(x => x.id === id); if (!d) return notFound();
      return render(`<div class="crumb"><a href="#/tai-lieu">Tài liệu gốc</a> › ${esc(d.title)}</div>
        <div class="row" style="justify-content:space-between"><h1>${esc(d.title)}</h1><a class="btn ghost sm" href="${esc(d.file)}" download>Tải file gốc</a></div>
        <article class="doc">${d.html}</article>`, 'tai-lieu');
    }
    if (sub === 'de') {
      const n = +id, e = D.quiz.exams[n]; if (!e) return notFound();
      const items = e.qs.map((qid, i) => { const q = Q[qid]; return `<div class="bank-item"><b>Câu ${i + 1}.</b> ${esc(q.q)}<ol type="A">${q.o.map((o, k) => `<li class="${k === q.a ? 'a' : ''}">${esc(o)}${k === q.a ? ' ✓' : ''}</li>`).join('')}</ol><span class="pill ${modOf(q.t)}">${esc(D.quiz.topics[q.t])}</span></div>`; }).join('');
      return render(`<div class="crumb"><a href="#/tai-lieu">Tài liệu gốc</a> › Bộ đề trắc nghiệm › ${esc(e.name)}</div>
        <div class="row" style="justify-content:space-between"><h1>${esc(e.name)} – trắc nghiệm (có đáp án)</h1><a class="btn" href="#/ly-thuyet/trac-nghiem?exam=${n}">Làm đề này</a></div>
        <div class="rich">${items}</div>`, 'tai-lieu');
    }
    if (sub === 'ngan-hang') return bankView();
    const ex = D.quiz.exams.map((e, i) => `<a class="pill" href="#/tai-lieu/de/${i}">${esc(e.name)}</a>`).join('');
    const pr = D.practice.map(p => `<a class="pill" href="#/thuc-hanh/de/${p.id}">${esc(p.name)}</a>`).join('');
    render(`<h1>Tài liệu gốc</h1><p class="sub">Toàn bộ tài liệu trong bộ ôn thi, đọc trực tiếp trên web hoặc tải file gốc.</p>
      <div class="grid">
        <div class="card"><h3>Đề cương & hướng dẫn</h3><div class="files" style="margin-top:10px">${D.docs.map(d => `<a href="#/tai-lieu/doc/${d.id}"><span class="ext ${extOf(d.file)}">${extOf(d.file).toUpperCase()}</span>${esc(d.title)}</a>`).join('')}</div></div>
        <div class="card"><h3>Lý thuyết</h3><p style="margin:6px 0 10px">Ngân hàng 450 câu (Word/Excel/PowerPoint mỗi phần 150 câu) và 15 đề trắc nghiệm trực tuyến.</p>
          <div class="files"><a href="#/tai-lieu/ngan-hang"><span class="ext docx">WEB</span>Tra cứu ngân hàng câu hỏi + đáp án</a>${D.theoryFiles.map(f => fileLink(f.file, f.title)).join('')}</div></div>
      </div>
      <div class="rich" style="margin-top:18px"><h2>Bộ 15 đề trắc nghiệm (bản số hóa, có đáp án)</h2><div>${ex}</div></div>
      <div class="rich"><h2>11 đề thi thực hành nâng cao</h2><p class="muted">Ảnh chụp đề, PDF và bài mẫu (Word/Excel/PowerPoint) của từng đề.</p><div>${pr}</div></div>
      <div class="rich"><h2>Bài tập luyện thêm</h2><div>${D.extra.map(e => `<a class="pill" href="#/luyen-them/${e.key}">${esc(e.name)}</a>`).join('')}</div></div>`, 'tai-lieu');
  }

  function bankView() {
    render(`<div class="crumb"><a href="#/tai-lieu">Tài liệu gốc</a> › Ngân hàng câu hỏi</div>
      <h1>Ngân hàng câu hỏi lý thuyết</h1><p class="sub">${D.quiz.pool.length} câu (450 câu ngân hàng + ${D.quiz.pool.length - 450} câu chỉ có trong 15 đề). Đáp án đúng tô xanh.</p>
      <div class="row" style="margin-bottom:12px"><input type="search" id="bq" placeholder="Tìm câu hỏi, ví dụ: VLOOKUP, Slide Master, footnote…">
      <select id="bt"><option value="">Tất cả chủ đề</option>${Object.entries(D.quiz.topics).map(([k, v]) => `<option value="${k}">${esc(v)} (${topicCount[k] || 0})</option>`).join('')}</select></div>
      <div id="bl" class="rich"></div>`, 'tai-lieu');
    const draw = () => {
      const s = document.getElementById('bq').value.trim().toLowerCase(), t = document.getElementById('bt').value;
      const list = D.quiz.pool.filter(q => (!t || q.t === t) && (!s || (q.q + ' ' + q.o.join(' ')).toLowerCase().includes(s)));
      document.getElementById('bl').innerHTML = `<p class="muted">${list.length} câu</p>` + list.slice(0, 300).map(q => `<div class="bank-item"><div>${esc(q.q)}</div><div class="a">✓ ${esc(q.o[q.a])}</div><div class="qmeta">${esc(D.quiz.topics[q.t])}${q.src ? ' · ' + esc(q.src) : ''}</div></div>`).join('') + (list.length > 300 ? '<p class="muted">… lọc thêm để xem các câu còn lại</p>' : '');
    };
    document.getElementById('bq').oninput = draw; document.getElementById('bt').onchange = draw; draw();
  }

  /* ---------------- Phần 2: Lý thuyết ---------------- */
  function lyThuyet(parts, query) {
    const [sub, mod] = parts;
    if (sub === 'kien-thuc') return kienThuc(mod || 'word', query);
    if (sub === 'trac-nghiem') return quizSetup(query);
    if (sub === 'lam-bai') return quizRun();
    const wrong = Object.keys(store.get('wrong', {})).length;
    render(`<h1>Lý thuyết & trắc nghiệm</h1><p class="sub">Đọc hệ thống kiến thức trước, sau đó luyện trắc nghiệm để nhớ.</p>
      <div class="section-title" style="margin-top:0">Hệ thống kiến thức</div>
      <div class="grid">${['word', 'excel', 'powerpoint'].map(m => { const k = KEYMOD[m]; return `<a class="card mod-${k}" href="#/ly-thuyet/kien-thuc/${m}"><h3>${MODNAME[k]}</h3><p>${D.theory[m].map(s => esc(s.title.replace(/^\d+\.\s*/, ''))).join(' · ')}</p></a>`; }).join('')}</div>
      <div class="section-title">Luyện trắc nghiệm</div>
      <div class="grid">
        <a class="card" href="#/ly-thuyet/trac-nghiem?mode=exam"><h3>Theo đề</h3><p>15 đề × 30 câu như đề thi trực tuyến.</p></a>
        <a class="card" href="#/ly-thuyet/trac-nghiem?mode=mix"><h3>Trộn đề</h3><p>Rút ngẫu nhiên từ ${D.quiz.pool.length} câu, chọn số câu và mô đun.</p></a>
        <a class="card" href="#/ly-thuyet/trac-nghiem?mode=topic"><h3>Theo chủ đề</h3><p>Chọn chủ đề vừa học để ôn đúng phần đó.</p></a>
        <a class="card" href="#/ly-thuyet/trac-nghiem?mode=wrong"><h3>Câu hay sai</h3><p>${wrong ? wrong + ' câu bạn từng làm sai.' : 'Chưa có – làm vài đề trước nhé.'}</p></a>
      </div>`, 'ly-thuyet');
  }

  function kienThuc(m, query) {
    const secs = D.theory[m]; if (!secs) return notFound();
    const k = KEYMOD[m];
    const side = `<div class="hd">Mô đun</div>${['word', 'excel', 'powerpoint'].map(x => `<a href="#/ly-thuyet/kien-thuc/${x}" class="${x === m ? 'on' : ''}">${MODNAME[KEYMOD[x]]}</a>`).join('')}
      <div class="hd">Chủ đề</div>${secs.map((s, i) => `<a href="#/ly-thuyet/kien-thuc/${m}?s=${i}" data-s="${i}">${esc(s.title)}</a>`).join('')}`;
    const body = secs.map((s, i) => `<section class="rich" id="sec-${i}"><h2>${esc(s.title)}</h2>${s.html}
      ${s.topic ? `<div class="sec-actions row"><a class="btn sm" href="#/ly-thuyet/trac-nghiem?mode=topic&t=${s.topic}&go=1">Luyện ${topicCount[s.topic] || 0} câu chủ đề này</a></div>` : ''}</section>`).join('');
    render(`<div class="crumb"><a href="#/ly-thuyet">Lý thuyết</a> › Hệ thống kiến thức › ${MODNAME[k]}</div>
      <h1>Hệ thống kiến thức – ${MODNAME[k]}</h1><p class="legend">Chữ <strong>đậm có gạch vàng</strong> = ý xuất hiện trong ngân hàng câu hỏi / đề thi. Dấu → là chuỗi thao tác bấm lần lượt. Khung <em>Lưu ý</em> đỏ là chỗ đáp án ngân hàng khác thực tế.</p>
      <div class="layout"><aside class="side">${side}</aside><div>${body}</div></div>`, 'ly-thuyet');
    if (query.s) { const el = document.getElementById('sec-' + query.s); if (el) setTimeout(() => el.scrollIntoView(), 0); }
  }

  /* ---------- Trắc nghiệm ---------- */
  let QS = null; // quiz session
  function quizSetup(query) {
    let mode = query.mode || (query.exam != null ? 'exam' : 'exam');
    const best = store.get('best', {});
    const wrongMap = store.get('wrong', {});
    const state = { mode, practice: store.get('practiceMode', true), shuffleOpt: true, n: 30, mods: { w: true, x: true, p: true }, topics: new Set(query.t ? [query.t] : []) };
    const draw = () => {
      const m = state.mode;
      let panel = '';
      if (m === 'exam') panel = `<p class="muted">Chọn một đề (30 câu). Viền màu cho biết điểm cao nhất của bạn.</p><div class="grid" style="grid-template-columns:repeat(auto-fill,minmax(140px,1fr));gap:10px">${D.quiz.exams.map((e, i) => { const b = best[e.name]; return `<button class="exam-btn ${b == null ? '' : b >= 24 ? 'good' : b >= 15 ? 'mid' : 'low'}" data-exam="${i}">${esc(e.name)}<small>${b != null ? 'Cao nhất ' + b + '/30' : '30 câu'}</small></button>`; }).join('')}</div>`;
      if (m === 'mix') panel = `<p class="muted">Rút ngẫu nhiên từ toàn bộ câu hỏi.</p><div class="row" style="margin-bottom:12px">${['w', 'x', 'p'].map(k => `<label class="pill ${k}" style="padding:6px 12px;font-size:14px;cursor:pointer;background:#fff;border-color:var(--line2)"><input type="checkbox" data-mod="${k}" ${state.mods[k] ? 'checked' : ''}> ${MODNAME[k]}</label>`).join('')}</div>
        <div class="row">Số câu: <div class="seg">${[20, 30, 50, 100].map(n => `<button data-n="${n}" class="${state.n === n ? 'on' : ''}">${n}</button>`).join('')}</div></div>`;
      if (m === 'topic') panel = `<p class="muted">Chọn một hoặc nhiều chủ đề.</p><div class="grid" style="grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:4px 16px">${['w', 'x', 'p'].map(k => `<div class="checks"><div class="hd" style="font-weight:600;margin:6px 8px">${MODNAME[k]}</div>${Object.entries(D.quiz.topics).filter(([t]) => t[0] === k).map(([t, v]) => `<label><input type="checkbox" data-topic="${t}" ${state.topics.has(t) ? 'checked' : ''}> ${esc(v.split(' · ')[1])}<span class="cnt">${topicCount[t] || 0} câu</span></label>`).join('')}</div>`).join('')}</div>
        <div class="row" style="margin-top:10px">Số câu tối đa: <div class="seg">${[20, 30, 50, 999].map(n => `<button data-n="${n}" class="${state.n === n ? 'on' : ''}">${n === 999 ? 'Tất cả' : n}</button>`).join('')}</div></div>`;
      if (m === 'wrong') { const ids = Object.keys(wrongMap); panel = ids.length ? `<p>Bạn có <b>${ids.length}</b> câu từng làm sai. Làm lại – câu nào trả lời đúng sẽ được gỡ khỏi danh sách.</p><button class="btn ghost sm" id="clearWrong">Xóa danh sách</button>` : '<p class="muted">Chưa có câu sai nào được ghi lại.</p>'; }
      $app.querySelector('#panel').innerHTML = panel;
      $app.querySelectorAll('.tabs button').forEach(b => b.classList.toggle('on', b.dataset.mode === m));
      $app.querySelector('#start').style.display = m === 'exam' ? 'none' : '';
      bind();
    };
    const bind = () => {
      $app.querySelectorAll('[data-exam]').forEach(b => b.onclick = () => start({ kind: 'exam', exam: +b.dataset.exam }));
      $app.querySelectorAll('[data-mod]').forEach(c => c.onchange = () => state.mods[c.dataset.mod] = c.checked);
      $app.querySelectorAll('[data-n]').forEach(b => b.onclick = () => { state.n = +b.dataset.n; draw(); });
      $app.querySelectorAll('[data-topic]').forEach(c => c.onchange = () => { c.checked ? state.topics.add(c.dataset.topic) : state.topics.delete(c.dataset.topic); });
      const cw = $app.querySelector('#clearWrong'); if (cw) cw.onclick = () => { store.set('wrong', {}); Object.keys(wrongMap).forEach(k => delete wrongMap[k]); draw(); };
    };
    const start = (opt) => {
      let ids, title;
      if (opt.kind === 'exam') { const e = D.quiz.exams[opt.exam]; ids = e.qs.slice(); title = e.name; }
      else if (state.mode === 'mix') { const pool = D.quiz.pool.filter(q => state.mods[modOf(q.t)]); if (!pool.length) return alert('Chọn ít nhất một mô đun'); ids = shuffle(pool).slice(0, state.n).map(q => q.id); title = 'Trộn đề ' + ids.length + ' câu'; }
      else if (state.mode === 'topic') { if (!state.topics.size) return alert('Chọn ít nhất một chủ đề'); ids = shuffle(D.quiz.pool.filter(q => state.topics.has(q.t))).slice(0, state.n).map(q => q.id); title = 'Chủ đề: ' + [...state.topics].map(t => D.quiz.topics[t]).join(', '); }
      else { ids = shuffle(Object.keys(store.get('wrong', {})).filter(id => Q[id])); if (!ids.length) return; title = 'Ôn câu hay sai'; }
      QS = { title, ids, examName: opt.kind === 'exam' ? title : null, practice: state.practice, ans: {}, cur: 0, done: false, t0: Date.now(), limit: state.practice ? 0 : ids.length * 60,
        order: ids.map(id => { const n = Q[id].o.length; return state.shuffleOpt ? shuffle([...Array(n).keys()]) : [...Array(n).keys()]; }) };
      location.hash = '#/ly-thuyet/lam-bai';
    };
    render(`<div class="crumb"><a href="#/ly-thuyet">Lý thuyết</a> › Luyện trắc nghiệm</div><h1>Luyện trắc nghiệm</h1>
      <div class="row" style="margin:6px 0 14px">Chế độ: <div class="seg" id="pm"><button data-p="1" class="${state.practice ? 'on' : ''}">Luyện tập – hiện đáp án ngay</button><button data-p="0" class="${!state.practice ? 'on' : ''}">Thi thử – tính giờ, nộp bài</button></div>
      <label style="font-size:14px"><input type="checkbox" id="so" checked> Đảo thứ tự đáp án</label></div>
      <div class="tabs">${[['exam', 'Theo đề'], ['mix', 'Trộn đề'], ['topic', 'Theo chủ đề'], ['wrong', 'Câu hay sai']].map(([k, v]) => `<button data-mode="${k}">${v}</button>`).join('')}</div>
      <div class="card"><div id="panel"></div><div style="margin-top:16px"><button class="btn" id="start">Bắt đầu</button></div></div>`, 'ly-thuyet');
    $app.querySelectorAll('.tabs button').forEach(b => b.onclick = () => { state.mode = b.dataset.mode; draw(); });
    $app.querySelectorAll('#pm button').forEach(b => b.onclick = () => { state.practice = b.dataset.p === '1'; store.set('practiceMode', state.practice); $app.querySelectorAll('#pm button').forEach(x => x.classList.toggle('on', x === b)); });
    $app.querySelector('#so').onchange = e => state.shuffleOpt = e.target.checked;
    $app.querySelector('#start').onclick = () => start({ kind: state.mode });
    draw();
    if (query.exam != null) start({ kind: 'exam', exam: +query.exam });
    else if (query.go && state.topics.size) start({ kind: 'topic' });
  }

  let timerId = null;
  function quizRun() {
    if (!QS) { location.hash = '#/ly-thuyet/trac-nghiem'; return; }
    clearInterval(timerId);
    if (QS.done) return quizResult();
    const draw = () => {
      const i = QS.cur, id = QS.ids[i], q = Q[id], ord = QS.order[i], chosen = QS.ans[id];
      const reveal = QS.practice && chosen != null;
      const opts = ord.map((k, j) => { let cls = ''; if (reveal) { if (k === q.a) cls = 'ok'; else if (k === chosen) cls = 'bad'; } else if (k === chosen) cls = 'sel'; return `<button class="opt ${cls}" data-k="${k}" ${reveal ? 'disabled' : ''}><span class="k">${LETTERS[j]}</span>${esc(q.o[k])}</button>`; }).join('');
      const nav = QS.ids.map((qid, j) => { const a = QS.ans[qid]; let c = ''; if (a != null) c = QS.practice ? (a === Q[qid].a ? 'ok' : 'bad') : 'ans'; return `<button class="${c} ${j === i ? 'cur' : ''}" data-j="${j}">${j + 1}</button>`; }).join('');
      const answered = Object.keys(QS.ans).length;
      const mk = MODKEY[modOf(q.t)], th = D.theory[mk].findIndex(s => s.topic === q.t);
      render(`<div class="crumb"><a href="#/ly-thuyet/trac-nghiem">Luyện trắc nghiệm</a> › ${esc(QS.title)}</div>
      <div class="quizwrap"><div class="qbox">
        <div class="qmeta">Câu ${i + 1}/${QS.ids.length} · <span class="pill ${modOf(q.t)}">${esc(D.quiz.topics[q.t])}</span></div>
        <div class="qtext">${esc(q.q)}</div>${opts}
        ${reveal ? `<div class="row" style="margin-top:8px"><span class="verdict ${chosen === q.a ? 'ok' : 'bad'}">${chosen === q.a ? 'Chính xác.' : 'Chưa đúng. Đáp án đúng được tô xanh.'}</span>${th >= 0 ? `<a class="btn ghost sm" target="_blank" href="#/ly-thuyet/kien-thuc/${mk}?s=${th}">Xem lý thuyết chủ đề này</a>` : ''}</div>` : ''}
        <div class="row" style="margin-top:16px;justify-content:space-between"><button class="btn ghost" id="prev" ${i === 0 ? 'disabled' : ''}>← Câu trước</button><button class="btn ${i === QS.ids.length - 1 ? 'ghost' : ''}" id="next" ${i === QS.ids.length - 1 ? 'disabled' : ''}>Câu sau →</button></div>
      </div>
      <aside class="card"><div class="row" style="justify-content:space-between"><b>${answered}/${QS.ids.length} đã làm</b>${QS.limit ? '<span class="timer" id="timer"></span>' : ''}</div>
        <div class="bar" style="margin:8px 0 12px"><i style="width:${answered / QS.ids.length * 100}%"></i></div>
        <div class="navgrid">${nav}</div>
        <button class="btn" id="submit" style="width:100%;margin-top:14px">${QS.practice ? 'Kết thúc & xem kết quả' : 'Nộp bài'}</button>
        <p class="qmeta" style="margin-top:8px">Phím tắt: 1–4 hoặc A–D chọn đáp án, ←/→ chuyển câu.</p></aside></div>`, 'ly-thuyet');
      $app.querySelectorAll('.opt').forEach(b => b.onclick = () => choose(+b.dataset.k));
      $app.querySelectorAll('[data-j]').forEach(b => b.onclick = () => { QS.cur = +b.dataset.j; draw(); });
      $app.querySelector('#prev').onclick = () => { QS.cur--; draw(); };
      $app.querySelector('#next').onclick = () => { QS.cur++; draw(); };
      $app.querySelector('#submit').onclick = () => { const left = QS.ids.length - Object.keys(QS.ans).length; if (left && !confirm(`Còn ${left} câu chưa làm. Nộp bài?`)) return; finish(); };
      tick();
    };
    const choose = k => {
      const id = QS.ids[QS.cur];
      if (QS.practice && QS.ans[id] != null) return;
      QS.ans[id] = k;
      if (QS.practice) record(id, k);
      else if (QS.cur < QS.ids.length - 1) { draw(); setTimeout(() => { QS.cur++; draw(); }, 150); return; }
      draw();
    };
    const tick = () => {
      const el = document.getElementById('timer'); if (!el) return;
      const left = QS.limit - Math.floor((Date.now() - QS.t0) / 1000);
      if (left <= 0) { finish(); return; }
      el.textContent = String(Math.floor(left / 60)).padStart(2, '0') + ':' + String(left % 60).padStart(2, '0');
      el.classList.toggle('low', left < 120);
    };
    if (QS.limit) timerId = setInterval(tick, 1000);
    document.onkeydown = e => {
      if (!location.hash.startsWith('#/ly-thuyet/lam-bai') || !QS || QS.done || e.target.tagName === 'INPUT') return;
      const ord = QS.order[QS.cur];
      let j = '1234'.indexOf(e.key); if (j < 0) j = 'abcd'.indexOf(e.key.toLowerCase());
      if (j >= 0 && j < ord.length) choose(ord[j]);
      else if (e.key === 'ArrowRight' && QS.cur < QS.ids.length - 1) { QS.cur++; draw(); }
      else if (e.key === 'ArrowLeft' && QS.cur > 0) { QS.cur--; draw(); }
    };
    draw();
  }
  function record(id, k) {
    const w = store.get('wrong', {});
    if (k === Q[id].a) delete w[id]; else w[id] = (w[id] || 0) + 1;
    store.set('wrong', w);
  }
  function finish() {
    clearInterval(timerId);
    if (!QS.practice) Object.entries(QS.ans).forEach(([id, k]) => record(id, k));
    QS.done = true; QS.t1 = Date.now();
    const sc = QS.ids.filter(id => QS.ans[id] === Q[id].a).length;
    if (QS.examName) { const b = store.get('best', {}); b[QS.examName] = Math.max(b[QS.examName] || 0, sc); store.set('best', b); }
    quizResult();
  }
  function quizResult() {
    const ids = QS.ids, sc = ids.filter(id => QS.ans[id] === Q[id].a).length, pct = Math.round(sc / ids.length * 100);
    const byT = {}; ids.forEach(id => { const t = Q[id].t; byT[t] = byT[t] || [0, 0]; byT[t][1]++; if (QS.ans[id] === Q[id].a) byT[t][0]++; });
    const mins = Math.round((QS.t1 - QS.t0) / 60000);
    const rows = Object.entries(byT).sort((a, b) => a[1][0] / a[1][1] - b[1][0] / b[1][1]).map(([t, [o, n]]) => { const mk = MODKEY[t[0]], th = D.theory[mk].findIndex(s => s.topic === t); return `<div class="topic-row"><a href="#/ly-thuyet/kien-thuc/${mk}?s=${th}">${esc(D.quiz.topics[t])}</a><b>${o}/${n}</b><div class="bar"><i style="width:${o / n * 100}%;background:${o / n >= .8 ? 'var(--ok)' : o / n >= .5 ? '#eab308' : 'var(--bad)'}"></i></div></div>`; }).join('');
    const review = only => ids.map((id, i) => { const q = Q[id], a = QS.ans[id], ok = a === q.a; if (only && ok) return ''; return `<div class="item"><b>Câu ${i + 1}.</b> ${esc(q.q)}<div class="ans-ok">✓ ${esc(q.o[q.a])}</div>${!ok ? `<div class="ans-bad">✗ Bạn chọn: ${a == null ? '<i>bỏ trống</i>' : esc(q.o[a])}</div>` : ''}</div>`; }).join('') || '<p class="muted">Không có câu sai.</p>';
    render(`<div class="crumb"><a href="#/ly-thuyet/trac-nghiem">Luyện trắc nghiệm</a> › Kết quả</div>
      <div class="grid" style="grid-template-columns:minmax(240px,320px) 1fr;align-items:start">
        <div class="card" style="text-align:center"><div class="muted">${esc(QS.title)}</div><div class="score">${sc}/${ids.length}</div><div>${pct}% · ${mins} phút</div>
          <p style="margin:10px 0">${pct >= 80 ? 'Rất tốt. Giữ nhịp này.' : pct >= 50 ? 'Khá. Ôn thêm các chủ đề yếu bên cạnh.' : 'Cần ôn lại lý thuyết các chủ đề bên cạnh.'}</p>
          <div class="row" style="justify-content:center"><button class="btn" id="again">Làm lại</button><a class="btn ghost" href="#/ly-thuyet/trac-nghiem">Đề khác</a></div></div>
        <div class="card"><h3 style="margin-top:0">Kết quả theo chủ đề</h3>${rows}</div></div>
      <div class="rich review" style="margin-top:18px"><div class="row" style="justify-content:space-between"><h2 style="border:0;margin:0">Xem lại bài</h2><div class="seg"><button class="on" data-r="1">Chỉ câu sai</button><button data-r="0">Tất cả</button></div></div><div id="rv">${review(true)}</div></div>`, 'ly-thuyet');
    $app.querySelectorAll('[data-r]').forEach(b => b.onclick = () => { $app.querySelectorAll('[data-r]').forEach(x => x.classList.toggle('on', x === b)); document.getElementById('rv').innerHTML = review(b.dataset.r === '1'); });
    $app.querySelector('#again').onclick = () => { QS = Object.assign(QS, { ans: {}, cur: 0, done: false, t0: Date.now() }); quizRun(); };
  }

  /* ---------------- Phần 3: Thực hành ---------------- */
  const TAGMOD = t => t[0] === 'w' ? 'w' : t[0] === 'x' ? 'x' : 'p';
  function thucHanh(parts) {
    const [sub, id] = parts;
    if (sub === 'de') return practiceExam(id);
    if (sub === 'dang') return practiceTag(id);
    const tagCount = {};
    D.practice.forEach(p => p.sections.forEach(s => s.tags.forEach(t => tagCount[t] = (tagCount[t] || 0) + 1)));
    const tagBlock = k => Object.keys(D.tags).filter(t => t[0] === k && tagCount[t]).sort((a, b) => tagCount[b] - tagCount[a]).map(t => `<a class="pill ${k}" href="#/thuc-hanh/dang/${t}">${esc(D.tags[t])} · ${tagCount[t]}</a>`).join('');
    const prog = store.get('steps', {});
    render(`<h1>Thực hành nâng cao</h1><p class="sub">11 đề thi thật, đã số hóa toàn bộ đề bài. Mỗi đề gồm Câu 1 Word, Câu 2 Excel, Câu 3 PowerPoint; mỗi câu có đề bài trước, hướng dẫn giải từng bước sau, kèm ảnh đề gốc và bài mẫu.</p>
      <div class="tabs"><a class="on" href="#/thuc-hanh">Ôn theo đề</a><a href="#/thuc-hanh#dang" onclick="document.getElementById('dang').scrollIntoView();return false">Ôn theo dạng bài</a></div>
      <div class="grid">${D.practice.map(p => { const done = Object.keys(prog).filter(k => k.startsWith(p.id + ':')).reduce((s, k) => s + prog[k].length, 0); return `<a class="card" href="#/thuc-hanh/de/${p.id}"><div class="qmeta">${esc(p.code ? 'Đợt ' + p.code : '')}</div><h3>${esc(p.name)}</h3><p>${esc(p.title)}</p><div style="margin-top:8px">${p.samples.length ? `<span class="pill">${p.samples.length} bài mẫu</span>` : ''}<span class="pill">${p.images.length} ảnh đề</span>${done ? `<span class="pill x">${done} bước đã làm</span>` : ''}</div></a>`; }).join('')}</div>
      <section id="dang" class="rich" style="margin-top:26px"><h2>Ôn theo dạng bài</h2><p class="muted">Bấm một dạng để xem cùng lúc mọi câu có dạng đó trong 11 đề (số = số câu).</p>
        <h3>Word</h3><div>${tagBlock('w')}</div><h3>Excel</h3><div>${tagBlock('x')}</div><h3>PowerPoint</h3><div>${tagBlock('p')}</div></section>`, 'thuc-hanh');
  }

  function sectionHTML(ownerId, idx, s, withTags) {
    return `<div class="rich" data-own="${ownerId}:${idx}">${s.title ? `<h2>${esc(s.title)}</h2>` : ''}${withTags && s.tags.length ? `<div style="margin:-4px 0 10px">${s.tags.map(t => `<a class="pill ${TAGMOD(t)}" href="#/thuc-hanh/dang/${t}">${esc(D.tags[t] || t)}</a>`).join('')}</div>` : ''}${s.html}</div>`;
  }
  function activateSteps() {
    const prog = store.get('steps', {});
    $app.querySelectorAll('[data-own]').forEach(box => {
      const key = box.dataset.own;
      box.querySelectorAll(':scope > ol').forEach((ol, oi) => {
        ol.classList.add('steps');
        [...ol.children].forEach((li, i) => {
          const k = oi + '.' + i;
          if ((prog[key] || []).includes(k)) li.classList.add('done');
          li.title = 'Bấm để đánh dấu đã làm xong bước này';
          li.addEventListener('click', e => {
            if (e.target.closest('a')) return;
            if (window.getSelection && String(window.getSelection())) return;
            li.classList.toggle('done');
            const p = store.get('steps', {}); const arr = new Set(p[key] || []);
            li.classList.contains('done') ? arr.add(k) : arr.delete(k);
            p[key] = [...arr]; if (!p[key].length) delete p[key]; store.set('steps', p);
          });
        });
      });
    });
  }
  function gallery(imgs) {
    return `<div class="gallery">${imgs.map((src, i) => `<img loading="lazy" src="${esc(src)}" alt="Ảnh đề ${i + 1}" data-gi="${i}">`).join('')}</div>`;
  }
  function bindGallery(imgs) {
    $app.querySelectorAll('[data-gi]').forEach(im => im.onclick = () => openLightbox(imgs, +im.dataset.gi));
  }
  function openLightbox(imgs, i) {
    const lb = document.getElementById('lightbox');
    const show = () => { lb.innerHTML = `<img src="${esc(imgs[i])}" alt=""><button class="nav prev">‹</button><button class="nav next">›</button><button class="close">×</button><div class="count">${i + 1} / ${imgs.length} · <a style="color:#93c5fd" href="${esc(imgs[i])}" target="_blank">mở ảnh gốc</a></div>`;
      lb.querySelector('.prev').onclick = e => { e.stopPropagation(); i = (i - 1 + imgs.length) % imgs.length; show(); };
      lb.querySelector('.next').onclick = e => { e.stopPropagation(); i = (i + 1) % imgs.length; show(); };
      lb.querySelector('.close').onclick = close; lb.querySelector('img').onclick = e => e.stopPropagation(); };
    const close = () => { lb.hidden = true; document.removeEventListener('keydown', key); };
    const key = e => { if (e.key === 'Escape') close(); if (e.key === 'ArrowRight') { i = (i + 1) % imgs.length; show(); } if (e.key === 'ArrowLeft') { i = (i - 1 + imgs.length) % imgs.length; show(); } };
    lb.onclick = close; document.addEventListener('keydown', key); lb.hidden = false; show();
  }

  const keyOf = t => (t.split(/\s+[–-]\s+/)[0] || t).trim();
  const MODLBL = { 'Câu 1': ['w', 'Word'], 'Câu 2': ['x', 'Excel'], 'Câu 3': ['p', 'PowerPoint'] };
  const stripReq = h => h.replace(/<p><strong>Đề yêu cầu:<\/strong>[\s\S]*?<\/p>\s*/, '');
  function examFor(p, s) { return (p.exam || []).find(e => keyOf(e.title) === keyOf(s.title)); }
  function cauBlock(p, k, s, withTags) {
    const ex = examFor(p, s), key = keyOf(s.title), m = MODLBL[key];
    const gTitle = s.title.replace(/^[^–-]*[–-]\s*/, '');
    return `<section class="cau" id="${p.id}-${k}">
      <div class="cau-head"><span class="cau-no">${esc(key)}</span>${m ? `<span class="pill ${m[0]}">${m[1]}</span>` : ''}<h2>${esc(ex ? ex.title.replace(/^[^–-]*[–-]\s*/, '') : gTitle)}</h2></div>
      <div class="split${ex ? '' : ' noexam'}">
        ${ex ? `<div class="col-exam"><button class="btn ghost sm show-exam" type="button">Xem đề ${esc(key)}</button><div class="rich exam-box"><div class="box-lbl">Đề bài <span class="hint">· bấm vào một yêu cầu để nhảy tới bước giải</span></div>${ex.html}</div></div>` : ''}
        <div class="col-guide"><div class="locked-note">Lời giải đang ẩn trong chế độ tự luyện.</div><details class="sec guide" open><summary><span><span class="box-lbl">Hướng dẫn giải</span> ${esc(gTitle)}</span></summary>
        ${sectionHTML(p.id, k, Object.assign({}, s, { title: '', html: stripReq(s.html) }), withTags)}</details></div>
      </div>
    </section>`;
  }
  const STOP = new Set(['theo', 'trên', 'trong', 'được', 'người', 'dụng', 'định', 'dạng', 'công', 'thức', 'tính', 'nhập', 'cho', 'các', 'của', 'đến', 'không', 'nhau', 'khác', 'mỗi']);
  const SYN = [[/master slide|slide master/, ['slide master']], [/hoạt hình/, ['animation']], [/chuyển slide|hiệu ứng chuyển/, ['transition']],
    [/đánh số trang|số trang/, ['slide number', 'số trang', 'page number']], [/ngày tạo|vietnamese/, ['vietnamese', 'date']], [/biểu đồ/, ['chart']],
    [/căn chỉnh 2 bên|căn chỉnh hai bên/, ['justify']], [/màu nền|nền/, ['background']], [/smartart/, ['smartart']], [/footer/, ['footer']],
    [/mật khẩu/, ['password', 'mật khẩu']], [/mục lục/, ['table of contents', 'mục lục']], [/chữ nghệ thuật|wordart/, ['wordart']],
    [/đường viền/, ['border']], [/nền mờ/, ['watermark']], [/trộn thư|danh sach|danhsach/, ['mail merge', 'mailings']]];
  function linkReqs() {
    const norm = t => t.toLowerCase().replace(/\s+/g, ' ');
    $app.querySelectorAll('section.cau').forEach(sec => {
      const box = sec.querySelector('.exam-box'); if (!box) return;
      const steps = [...sec.querySelectorAll('.col-guide ol.steps > li')];
      const btn = sec.querySelector('.show-exam');
      if (btn) btn.onclick = () => { const open = sec.classList.toggle('exam-open'); btn.textContent = (open ? 'Ẩn đề ' : 'Xem đề ') + sec.querySelector('.cau-no').textContent; };
      const reqs = box.querySelectorAll(':scope > ol > li');
      reqs.forEach(li => {
        const kws = [...li.querySelectorAll(':scope > strong, :scope > p > strong, :scope > ul strong')].map(b => norm(b.textContent).replace(/[“”"]/g, '').trim()).filter(k => k.length >= 2);
        const full = norm(li.textContent);
        const syn = []; SYN.forEach(([re, w]) => { if (re.test(full)) syn.push(...w); });
        const toks = [...new Set(kws.join(' ').split(/[^\p{L}\p{N}+$:]+/u).filter(w => w.length >= 4 && !STOP.has(w)))];
        let best = null, bs = 0;
        steps.forEach(st => { const t = norm(st.textContent); let sc = 0;
          kws.forEach(k => { if (t.includes(k)) sc += 3; });
          toks.forEach(w => { if (t.includes(w)) sc += 1; });
          syn.forEach(w => { if (t.includes(w)) sc += 2; });
          if (sc > bs) { bs = sc; best = st; } });
        if (bs < 2) best = null;
        if (!best) return;
        li.classList.add('req-link'); li.title = 'Xem bước giải tương ứng';
        li.addEventListener('click', e => {
          e.stopPropagation();
          if ($app.querySelector('#t-hd.self-on')) return;
          const d = best.closest('details'); if (d) d.open = true;
          if (window.innerWidth < 900) { sec.classList.remove('exam-open'); if (btn) btn.textContent = 'Xem đề ' + sec.querySelector('.cau-no').textContent; }
          best.scrollIntoView({ behavior: 'smooth', block: 'center' });
          best.classList.remove('flash'); void best.offsetWidth; best.classList.add('flash');
        });
      });
    });
  }
  let selfTimer = null;
  function selfPractice(p) {
    const bar = document.getElementById('selfbar'), hd = document.getElementById('t-hd');
    const st = store.get('self', {});
    const draw = () => {
      clearInterval(selfTimer);
      const cur = st[p.id];
      hd.classList.toggle('self-on', !!(cur && !cur.done));
      if (!cur) {
        bar.className = 'selfbar';
        bar.innerHTML = `<div><b>Tự luyện như thi thật</b><span class="muted"> · Ẩn toàn bộ lời giải, đếm ngược 60 phút. Lời giải mở khi hết giờ hoặc khi bạn bỏ cuộc.</span></div><button class="btn sm" id="selfStart">Bắt đầu 60 phút</button>`;
        bar.querySelector('#selfStart').onclick = () => { st[p.id] = { t0: Date.now() }; store.set('self', st); draw(); window.scrollTo({ top: bar.getBoundingClientRect().top + scrollY - 70 }); };
      } else if (!cur.done) {
        bar.className = 'selfbar on';
        bar.innerHTML = `<div><b>Đang tự luyện</b><span class="muted"> · Làm bài trên máy theo đề bên dưới, lưu file đúng tên.</span></div><div class="row"><span class="timer" id="selfClock"></span><button class="btn ghost sm" id="selfGive">Bỏ cuộc, xem lời giải</button></div>`;
        bar.querySelector('#selfGive').onclick = () => { if (!confirm('Dừng tự luyện và mở lời giải?')) return; cur.done = true; cur.end = Date.now(); store.set('self', st); draw(); };
        const tick = () => {
          const left = 3600 - Math.floor((Date.now() - cur.t0) / 1000);
          const el = document.getElementById('selfClock'); if (!el) { clearInterval(selfTimer); return; }
          if (left <= 0) { cur.done = true; cur.end = cur.t0 + 3600000; store.set('self', st); draw(); return; }
          el.textContent = String(Math.floor(left / 60)).padStart(2, '0') + ':' + String(left % 60).padStart(2, '0');
          el.classList.toggle('low', left < 300);
        };
        tick(); selfTimer = setInterval(tick, 1000);
      } else {
        const mins = Math.max(1, Math.round(((cur.end || Date.now()) - cur.t0) / 60000));
        bar.className = 'selfbar done';
        bar.innerHTML = `<div><b>${mins >= 60 ? 'Hết giờ' : 'Đã dừng sau ' + mins + ' phút'}</b><span class="muted"> · Lời giải đã mở. Đối chiếu từng bước và bấm để đánh dấu bước bạn làm đúng.</span></div><button class="btn ghost sm" id="selfReset">Luyện lại từ đầu</button>`;
        bar.querySelector('#selfReset').onclick = () => { delete st[p.id]; store.set('self', st); draw(); };
      }
    };
    draw();
  }
  function practiceExam(id) {
    const p = D.practice.find(x => x.id === id); if (!p) return notFound();
    const i = D.practice.indexOf(p), prev = D.practice[i - 1], next = D.practice[i + 1];
    const files = [...p.pdfs.map(f => fileLink(f, 'Đề thi (PDF)')), ...p.samples.map(s => fileLink(s.file, s.name))].join('');
    const note = (p.exam || []).find(e => e.title === 'Ghi chú');
    const jump = p.sections.map((s, k) => `<a href="#/thuc-hanh/de/${p.id}" data-jump="${p.id}-${k}">${esc(keyOf(s.title))}${MODLBL[keyOf(s.title)] ? ' · ' + MODLBL[keyOf(s.title)][1] : ''}</a>`).join('');
    render(`<div class="crumb"><a href="#/thuc-hanh">Thực hành nâng cao</a> › ${esc(p.name)}</div>
      <h1>${esc(p.name)} – ${esc(p.title)}</h1><p class="sub">${p.code ? 'Đợt thi ' + esc(p.code) + ' · ' : ''}60 phút · 3 câu. Đề bài và lời giải đặt cạnh nhau. Bấm một yêu cầu trong đề để nhảy tới bước giải; bấm một bước để đánh dấu đã xong.</p>
      <div class="tabs" id="pt"><button data-t="hd" class="on">Đề thi & hướng dẫn</button><button data-t="de">Ảnh đề gốc (${p.images.length})</button><button data-t="mau">Bài mẫu & tải về (${p.samples.length + p.pdfs.length})</button></div>
      <div id="t-hd">
        ${note ? `<div class="exam-note"><div class="box-lbl">Ghi chú của đề</div>${note.html}</div>` : ''}
        <div id="selfbar" class="selfbar"></div>
        <nav class="jump">${jump}</nav>
        ${p.sections.map((s, k) => cauBlock(p, k, s, true)).join('')}</div>
      <div id="t-de" hidden><p class="muted" style="margin-top:0">Ảnh chụp đề thi gốc, dùng để đối chiếu với bản số hóa.</p>${p.images.length ? gallery(p.images) : '<p class="muted">Không có ảnh.</p>'}${p.pdfs.length ? `<div class="files" style="margin-top:14px">${p.pdfs.map(f => fileLink(f, 'Mở đề thi dạng PDF')).join('')}</div>` : ''}</div>
      <div id="t-mau" hidden><div class="files">${files || '<p class="muted">Đề này không có bài mẫu.</p>'}</div><p class="muted" style="font-size:14px">Bài mẫu do người soạn tài liệu làm; có chỗ chưa đúng đề – phần hướng dẫn đã ghi chú các lỗi đó.</p></div>
      <div class="row" style="justify-content:space-between;margin-top:18px">${prev ? `<a class="btn ghost" href="#/thuc-hanh/de/${prev.id}">← ${esc(prev.name)}</a>` : '<span></span>'}${next ? `<a class="btn ghost" href="#/thuc-hanh/de/${next.id}">${esc(next.name)} →</a>` : ''}</div>`, 'thuc-hanh');
    $app.querySelectorAll('#pt button').forEach(b => b.onclick = () => { $app.querySelectorAll('#pt button').forEach(x => x.classList.toggle('on', x === b)); ['hd', 'de', 'mau'].forEach(t => document.getElementById('t-' + t).hidden = t !== b.dataset.t); });
    $app.querySelectorAll('[data-jump]').forEach(a => a.onclick = e => { e.preventDefault(); const el = document.getElementById(a.dataset.jump); if (el) el.scrollIntoView({ behavior: 'smooth' }); });
    bindGallery(p.images); activateSteps(); linkReqs(); selfPractice(p);
  }

  function practiceTag(tag) {
    const name = D.tags[tag]; if (!name) return notFound();
    const hits = [];
    D.practice.forEach(p => p.sections.forEach((s, k) => { if (s.tags.includes(tag)) hits.push({ p, s, k }); }));
    const others = Object.keys(D.tags).filter(t => t[0] === tag[0] && t !== tag);
    render(`<div class="crumb"><a href="#/thuc-hanh">Thực hành nâng cao</a> › Theo dạng bài</div>
      <h1>Dạng bài: ${esc(name)}</h1><p class="sub">${hits.length} câu trong 11 đề có dạng này. Mở từng câu để xem hướng dẫn – các bước liên quan nằm trong phần "Các bước".</p>
      ${hits.map(({ p, s, k }) => `<details class="sec"><summary>${esc(p.name)} · ${esc(s.title)}</summary><div class="tag-body">${cauBlock(p, k, s, true)}<a href="#/thuc-hanh/de/${p.id}">Mở toàn bộ ${esc(p.name)} (ảnh đề, bài mẫu) →</a></div></details>`).join('')}
      <div class="rich"><h2>Dạng khác cùng phần mềm</h2>${others.map(t => `<a class="pill ${TAGMOD(t)}" href="#/thuc-hanh/dang/${t}">${esc(D.tags[t])}</a>`).join('')}</div>`, 'thuc-hanh');
    activateSteps(); linkReqs();
    const first = $app.querySelector('details.sec'); if (first) first.open = true;
  }

  /* ---------------- Phần 4: Luyện thêm ---------------- */
  function luyenThem(parts) {
    const key = parts[0] || 'excel';
    const e = D.extra.find(x => x.key === key); if (!e) return notFound();
    const secByN = {}; e.sections.forEach((s, k) => { const m = s.title.match(/Đề\s*0?(\d+)/); if (m) secByN[+m[1]] = [s, k]; });
    const items = e.items.map(it => { const [s, k] = secByN[it.n] || []; return `<details class="sec" id="d${it.n}"><summary>Đề ${String(it.n).padStart(2, '0')}${s ? ' – ' + esc(s.title.replace(/^Đề\s*\d+\s*[–-]\s*/, '')) : ''}</summary>
      <div style="padding:0 18px"><div class="files row">${fileLink(it.pdf, 'Xem đề (PDF)')}${it.sample ? fileLink(it.sample, 'Bài mẫu (Excel)') : ''}</div></div>
      ${s ? sectionHTML('x' + key, k, Object.assign({}, s, { title: 'Hướng dẫn giải' }), false) : ''}</details>`; }).join('');
    render(`<h1>Bài luyện thêm</h1><p class="sub">Đề trình độ A (cơ bản) để luyện tay trước khi làm đề nâng cao. Mở đề PDF bên cạnh, làm theo hướng dẫn.</p>
      <div class="tabs">${D.extra.map(x => `<a href="#/luyen-them/${x.key}" class="${x.key === key ? 'on' : ''}">${esc(x.name)}</a>`).join('')}</div>
      ${sectionHTML('x' + key, 'intro', e.intro, false)}${items}`, 'luyen-them');
    activateSteps();
  }

  function notFound() { render('<h1>Không tìm thấy trang</h1><p><a href="#/">Về trang chủ</a></p>', ''); }

  function route() {
    const h = location.hash.replace(/^#\/?/, '');
    const [path, qs] = h.split('?');
    const parts = path.split('/').filter(Boolean).map(decodeURIComponent);
    const query = Object.fromEntries(new URLSearchParams(qs || ''));
    document.onkeydown = null;
    if (!location.hash.startsWith('#/ly-thuyet/lam-bai')) clearInterval(timerId);
    clearInterval(selfTimer);
    const top = parts.shift();
    if (!top) home();
    else if (top === 'tai-lieu') taiLieu(parts);
    else if (top === 'ly-thuyet') lyThuyet(parts, query);
    else if (top === 'thuc-hanh') thucHanh(parts);
    else if (top === 'luyen-them') luyenThem(parts);
    else notFound();
    if (!query.s) window.scrollTo(0, 0);
  }
  window.addEventListener('hashchange', route);
  route();
})();
