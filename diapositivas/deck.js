/* Motor de diapositivas 3D — equipo LCA. JavaScript puro, funciona abriendo el .html (sin servidor ni internet). */
(function () {
  'use strict';
  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
  const el = (tag, cls, html) => { const e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; };
  const hex = (n, w) => n.toString(16).toUpperCase().padStart(w || 2, '0') + 'h';

  /* ---------- Escena 3D: cajas, cables, paquetes y pasos ---------- */
  function scene(host, def) {
    const W = def.w || 1200, H = def.h || 520;
    host.innerHTML = '';
    const root = el('div', 'scene');
    const view = el('div', 'view3d');
    const world = el('div', 'world');
    const say = el('div', 'say panel');
    const num = el('div', 'num'), txt = el('div', 'txt');
    const btnPrev = el('button', '', '◀'), btnNext = el('button', 'pri', 'Paso ▶'), btnAuto = el('button', '', 'Auto');
    say.append(num, txt, btnPrev, btnNext, btnAuto);
    view.append(world, el('div', 'hint', 'arrastra para girar · rueda = zoom · clic en un bloque · doble clic = centrar'));
    root.append(view, say);
    host.append(root);
    world.style.width = W + 'px'; world.style.height = H + 'px';

    const nodes = {}, wires = [];
    (def.wires || []).forEach(w => {
      const [a, b, color, id] = w;
      const d = el('div', 'wire'); d.style.setProperty('--c', color || '#35d6ff');
      world.append(d); wires.push({ a, b, id: id || a + '-' + b, el: d });
    });
    (def.labels || []).forEach(l => {
      const d = el('div', 'zlabel', l.t);
      d.style.cssText = `left:${l.x}px;top:${l.y}px;transform:translateZ(${l.z || 30}px);--c:${l.c || '#9db2d8'}`;
      world.append(d);
    });
    def.nodes.forEach(n => {
      const d = el('div', 'node');
      const depth = n.d || 34;
      d.style.cssText = `left:${n.x}px;top:${n.y}px;width:${n.w}px;height:${n.h}px;--c:${n.c || '#35d6ff'};--d:${depth}px;--fs:${n.fs || 21}px`;
      ['top', 'bottom', 'left', 'right'].forEach(f => d.append(el('div', 'face ' + f)));
      const front = el('div', 'face front', `<div class="t">${n.t || ''}</div><div class="s">${n.s || ''}</div>`);
      d.append(front); world.append(d);
      nodes[n.id] = { def: n, el: d, sub: front.lastChild, depth };
      d.addEventListener('click', () => {
        if (moved) return;
        if (n.info) { txt.innerHTML = n.info; }
        d.classList.toggle('lit');
      });
    });
    const center = id => { const n = nodes[id].def; return [n.x + n.w / 2, n.y + n.h / 2]; };
    wires.forEach(w => {
      const [x1, y1] = center(w.a), [x2, y2] = center(w.b);
      w.el.style.left = x1 + 'px'; w.el.style.top = (y1 - 2) + 'px';
      w.el.style.width = Math.hypot(x2 - x1, y2 - y1) + 'px';
      w.el.style.transform = `translateZ(12px) rotate(${Math.atan2(y2 - y1, x2 - x1)}rad)`;
    });

    /* camara */
    const home = { rx: def.rx != null ? def.rx : 22, ry: def.ry != null ? def.ry : -12, z: 1 };
    let cam = Object.assign({}, home), drag = null, moved = false, fit = 1, sway = 0;
    function apply() {
      const sw = Math.sin(sway) * 2.2;
      world.style.transform = `translate(-50%,-50%) scale(${fit * cam.z}) rotateX(${cam.rx}deg) rotateY(${cam.ry + (drag ? 0 : sw)}deg)`;
    }
    function resize() { if (view.clientWidth) fit = Math.min(view.clientWidth / (W + 90), view.clientHeight / (H + 40)); apply(); }
    view.addEventListener('pointerdown', e => { drag = { x: e.clientX, y: e.clientY, rx: cam.rx, ry: cam.ry }; moved = false; });
    window.addEventListener('pointermove', e => {
      if (!drag) return;
      const dx = e.clientX - drag.x, dy = e.clientY - drag.y;
      if (Math.abs(dx) + Math.abs(dy) > 5) moved = true;
      cam.ry = Math.max(-65, Math.min(65, drag.ry + dx * .25));
      cam.rx = Math.max(-30, Math.min(70, drag.rx - dy * .25));
      apply();
    });
    window.addEventListener('pointerup', () => { drag = null; });
    view.addEventListener('wheel', e => { e.preventDefault(); cam.z = Math.max(.5, Math.min(2.2, cam.z * (e.deltaY < 0 ? 1.08 : .92))); apply(); }, { passive: false });
    view.addEventListener('dblclick', () => { cam = Object.assign({}, home); apply(); });
    const swayTimer = setInterval(() => { if (root.offsetParent && !drag) { sway += .035; apply(); } }, 60);

    /* paquetes */
    let token = 0;
    function fly(path, label, tk) {
      const p = el('div', 'packet', label || '');
      world.append(p);
      const pts = path.map(id => { const n = nodes[id]; const [x, y] = center(id); return [x, y, n.depth + 56]; });
      const frames = pts.map(([x, y, z]) => ({ transform: `translate3d(${x}px,${y}px,${z}px)` }));
      if (frames.length < 2) frames.push(frames[0]);
      const a = p.animate(frames, { duration: 520 * (frames.length - 1) + 250, easing: 'ease-in-out', fill: 'forwards' });
      a.onfinish = () => setTimeout(() => p.remove(), 450);
      if (tk !== token) p.remove();
    }

    /* pasos */
    const steps = def.steps || [];
    let i = -1;
    function render(animate) {
      const tk = ++token;
      $$('.packet', world).forEach(p => p.remove());
      Object.values(nodes).forEach(n => { n.el.classList.remove('lit'); n.sub.textContent = n.def.s || ''; });
      wires.forEach(w => w.el.classList.remove('lit'));
      for (let k = 0; k <= i; k++) Object.entries(steps[k].set || {}).forEach(([id, v]) => { nodes[id].sub.textContent = v; });
      const s = steps[i];
      num.textContent = s ? (s.tag || (i + 1) + '/' + steps.length) : '▶';
      txt.innerHTML = s ? s.say : (def.intro || 'Pulsa <b>Paso ▶</b> (o la flecha derecha) para empezar.');
      if (!s) return;
      (s.on || []).forEach(id => nodes[id] && nodes[id].el.classList.add('lit'));
      (s.wires || []).forEach(id => wires.filter(w => w.id === id).forEach(w => w.el.classList.add('lit')));
      if (animate && s.path) fly(s.path, s.pk, tk);
      if (animate && s.path2) fly(s.path2, s.pk2, tk);
    }
    let auto = null;
    const stopAuto = () => { clearInterval(auto); auto = null; btnAuto.textContent = 'Auto'; };
    const api = {
      next() { if (i >= steps.length - 1) return false; i++; render(true); return true; },
      prev() { if (i < 0) return false; i--; render(false); return true; },
      enter() { i = -1; cam = Object.assign({}, home); render(false); resize(); requestAnimationFrame(resize); },
      leave() { stopAuto(); },
      resize
    };
    btnNext.onclick = () => { if (!api.next()) { i = -1; render(false); } };
    btnPrev.onclick = () => api.prev();
    btnAuto.onclick = () => {
      if (auto) return stopAuto();
      btnAuto.textContent = 'Parar';
      if (!api.next()) { i = -1; api.next(); }
      auto = setInterval(() => { if (!api.next()) stopAuto(); }, 2300);
    };
    window.addEventListener('resize', resize);
    new ResizeObserver(resize).observe(view);
    window.addEventListener('beforeunload', () => clearInterval(swayTimer));
    if (!steps.length) { btnNext.style.display = btnPrev.style.display = btnAuto.style.display = 'none'; }
    render(false);
    return api;
  }

  /* ---------- Plantillas ---------- */
  function cover(o) {
    return {
      cover: true, notes: o.notes,
      html: `<div class="cube">${['LCA', 'LCA', '8b', '8b', '', ''].map(t => `<div>${t}</div>`).join('')}</div>
        <div class="kicker">${o.kicker}</div><h1>${o.title}</h1>
        <p class="big">${o.sub || ''}</p>
        <div class="meta">Universidad Católica Boliviana “San Pablo” · Sede Santa Cruz<br>
        SIS-131 Arquitectura de Computadoras · Docente: Ing. Paulo César Loayza Carrasco<br><b>Equipo LCA</b></div>`
    };
  }
  const flips = list => `<div class="flips">${list.map(c => `<div class="flip" style="--c:${c.c || '#35d6ff'}"><div class="in">
      <div class="f"><big>${c.t}</big><span>${c.s}</span></div><div class="k"><p>${c.k}</p></div></div></div>`).join('')}</div>`;

  /* ---------- Presentacion ---------- */
  function start(deck) {
    document.body.innerHTML = '';
    const space = el('canvas'); space.id = 'space';
    const viewport = el('div'); viewport.id = 'viewport';
    const stage = el('div'); stage.id = 'stage';
    viewport.append(stage);
    const bar = el('div'); bar.id = 'bar';
    const hud = el('div'); hud.id = 'hud';
    const camBox = el('div', '', '<video autoplay muted playsinline></video>'); camBox.id = 'cam';
    const help = el('div'); help.id = 'help';
    document.body.append(space, viewport, bar, camBox, hud, help);

    const mode = location.hash.startsWith('#practica') ? 'practica' : 'teoria';
    const list = deck[mode];
    document.title = `Par ${deck.par} · ${mode === 'teoria' ? 'Teoría' : 'Práctica'}`;

    const slides = list.map(s => {
      const d = el('section', 'slide' + (s.cover ? ' cover' : ''));
      d.innerHTML = s.cover ? s.html
        : `<div class="kicker">${s.kicker || `Par ${deck.par} · ${mode === 'teoria' ? 'Teoría' : 'Práctica en el simulador'}`}</div>
           <h2>${s.title}</h2><div class="body">${s.html || ''}</div>`;
      stage.append(d);
      return { def: s, el: d, ctl: null, step: 0 };
    });

    let cur = -1, warp = 0, notesWin = null;

    function initSlide(s) {
      if (s.ctl) return;
      const body = $('.body', s.el) || s.el;
      if (s.def.scene) s.ctl = scene(body, s.def.scene);
      else if (s.def.init) s.ctl = s.def.init(body) || {};
      else s.ctl = {};
      $$('.flip', s.el).forEach(f => f.addEventListener('click', () => f.classList.toggle('turned')));
    }
    const frags = s => $$('[data-step]', s.el).sort((a, b) => a.dataset.step - b.dataset.step);

    function show(n, dir) {
      n = Math.max(0, Math.min(slides.length - 1, n));
      if (n === cur) return;
      const old = slides[cur], s = slides[n];
      dir = dir || (n > cur ? 1 : -1);
      cur = n;
      slides.forEach(x => { x.el.classList.remove('on', 'leaving'); x.el.getAnimations().forEach(a => a.cancel()); });
      s.el.classList.add('on');
      initSlide(s);
      s.step = 0;
      frags(s).forEach(f => f.classList.remove('shown'));
      if (s.ctl.enter) s.ctl.enter();
      if (old) {
        if (old.ctl.leave) old.ctl.leave();
        old.el.classList.add('leaving');
        const kind = n % 3;
        const T = [
          /* cubo */ [`translateZ(-800px) rotateY(${-90 * dir}deg) translateZ(800px)`, `translateZ(-800px) rotateY(${90 * dir}deg) translateZ(800px)`],
          /* vuelo */ [dir > 0 ? 'translateZ(900px)' : 'translateZ(-2200px)', dir > 0 ? 'translateZ(-2200px) rotateZ(-5deg)' : 'translateZ(900px)'],
          /* giro */ [`translateY(${-760 * dir}px) translateZ(-600px) rotateX(${-65 * dir}deg)`, `translateY(${760 * dir}px) translateZ(-600px) rotateX(${65 * dir}deg)`]
        ][kind];
        const opt = { duration: 950, easing: 'cubic-bezier(.65,0,.25,1)' };
        old.el.animate([{ transform: 'none', opacity: 1 }, { transform: T[0], opacity: 0 }], Object.assign({ fill: 'forwards' }, opt))
          .onfinish = () => old.el.classList.remove('leaving');
        s.el.animate([{ transform: T[1], opacity: 0 }, { transform: 'none', opacity: 1 }], opt);
        warp = dir;
      }
      bar.style.width = (100 * (n + 1) / slides.length) + '%';
      $('.pos', hud).textContent = `${n + 1} / ${slides.length}`;
      try { history.replaceState(null, '', `#${mode}/${n + 1}`); } catch (e) { /* visor incrustado: sin historial */ }
      notes();
    }

    function next() {
      const s = slides[cur], f = frags(s);
      if (s.step < f.length) { const v = f[s.step].dataset.step; f.filter(x => x.dataset.step === v).forEach(x => { x.classList.add('shown'); s.step++; }); return; }
      if (s.ctl.next && s.ctl.next()) return;
      show(cur + 1, 1);
    }
    function prev() {
      const s = slides[cur];
      if (s.ctl.prev && s.ctl.prev()) return;
      if (s.step > 0) { const f = frags(s); const v = f[s.step - 1].dataset.step; while (s.step > 0 && f[s.step - 1].dataset.step === v) f[--s.step].classList.remove('shown'); return; }
      show(cur - 1, -1);
    }

    function notes() {
      if (!notesWin || notesWin.closed) return;
      const s = slides[cur].def, nx = slides[cur + 1];
      notesWin.document.body.innerHTML = `<h3>${cur + 1}/${slides.length} · ${s.title || 'Portada'}</h3>
        <p style="font-size:24px;line-height:1.5">${s.notes || '(sin notas)'}</p>
        <p style="color:#888">Sigue: ${nx ? nx.def.title || 'Portada' : 'fin'}</p>`;
    }
    function openNotes() {
      notesWin = window.open('', 'notas', 'width=640,height=520');
      if (!notesWin) return alert('El navegador bloqueó la ventana de notas. Permite ventanas emergentes.');
      notesWin.document.title = 'Notas del expositor';
      notesWin.document.body.style.cssText = 'font-family:Segoe UI,sans-serif;background:#111;color:#eee;padding:20px';
      notesWin.document.addEventListener('keydown', onKey);
      notes();
    }
    async function toggleCam() {
      const v = $('video', camBox);
      if (v.srcObject) { v.srcObject.getTracks().forEach(t => t.stop()); v.srcObject = null; camBox.style.display = 'none'; return; }
      try { v.srcObject = await navigator.mediaDevices.getUserMedia({ video: true }); camBox.style.display = 'block'; }
      catch (e) { alert('No se pudo abrir la cámara: ' + e.message); }
    }
    let cd = null;
    camBox.addEventListener('pointerdown', e => { const r = camBox.getBoundingClientRect(); cd = [e.clientX - r.left, e.clientY - r.top]; camBox.setPointerCapture(e.pointerId); });
    camBox.addEventListener('pointermove', e => { if (cd) { camBox.style.left = (e.clientX - cd[0]) + 'px'; camBox.style.top = (e.clientY - cd[1]) + 'px'; camBox.style.right = camBox.style.bottom = 'auto'; } });
    camBox.addEventListener('pointerup', () => { cd = null; });

    const fullscreen = () => document.fullscreenElement ? document.exitFullscreen() : document.documentElement.requestFullscreen();
    const toggleHelp = () => { help.style.display = help.style.display === 'flex' ? 'none' : 'flex'; };

    const mk = (label, fn, title) => { const b = el('button', '', label); b.title = title || ''; b.onclick = () => { fn(); b.blur(); }; hud.append(b); };
    const menu = el('a', 'btn', 'Menú'); menu.href = 'index.html'; hud.append(menu);
    mk('◀', prev, 'Anterior'); hud.append(el('span', 'pos')); mk('▶', next, 'Siguiente');
    mk(mode === 'teoria' ? 'Ir a práctica' : 'Ir a teoría', () => {
      if (mode === 'practica' && [1, 5, 6, 7].includes(deck.par)) { location.href = `par${deck.par}-dron.html`; return; }   /* la teoria de estos pares es el vuelo 3D */
      location.hash = mode === 'teoria' ? 'practica' : 'teoria'; location.reload();
    });
    mk('Cámara (C)', toggleCam); mk('Notas (N)', openNotes); mk('Pantalla (F)', fullscreen); mk('?', toggleHelp);

    help.innerHTML = `<div class="panel"><h3>Atajos</h3>
      <p><kbd>→</kbd> <kbd>Espacio</kbd> siguiente paso o diapositiva</p><p><kbd>←</kbd> anterior</p>
      <p><kbd>PgDn</kbd> <kbd>PgUp</kbd> saltar de diapositiva</p><p><kbd>Inicio</kbd> portada</p>
      <p><kbd>F</kbd> pantalla completa · <kbd>C</kbd> tu cámara (arrástrala) · <kbd>N</kbd> notas en otra ventana · <kbd>G</kbd> guion de voz en off</p>
      <p><kbd>H</kbd> esta ayuda. La barra se oculta sola para grabar limpio.</p></div>`;
    help.onclick = toggleHelp;

    function onKey(e) {
      const t = e.target.tagName;
      if (t === 'INPUT' || t === 'SELECT' || t === 'TEXTAREA' || e.ctrlKey || e.metaKey || e.altKey) return;
      const k = e.key.toLowerCase();
      if (k === 'arrowright' || k === ' ') { e.preventDefault(); next(); }
      else if (k === 'arrowleft') { e.preventDefault(); prev(); }
      else if (k === 'pagedown') { e.preventDefault(); show(cur + 1, 1); }
      else if (k === 'pageup') { e.preventDefault(); show(cur - 1, -1); }
      else if (k === 'home') show(0, -1);
      else if (k === 'f') fullscreen();
      else if (k === 'c') toggleCam();
      else if (k === 'n') openNotes();
      else if (k === 'h' || k === '?') toggleHelp();
    }
    document.addEventListener('keydown', onKey);
    document.addEventListener('click', e => { if (e.target.tagName === 'BUTTON') e.target.blur(); });

    let idle;
    const wake = () => { document.body.classList.remove('idle'); clearTimeout(idle); idle = setTimeout(() => document.body.classList.add('idle'), 2500); };
    document.addEventListener('mousemove', wake); wake();

    const fit = () => { stage.style.transform = `scale(${Math.min(innerWidth / 1600, innerHeight / 900)})`; };
    window.addEventListener('resize', fit); fit();

    stars(space, () => warp, v => { warp = v; });
    const startAt = parseInt(location.hash.split('/')[1], 10);
    show(startAt ? startAt - 1 : 0);
  }

  /* fondo: campo de estrellas en perspectiva que acelera en cada transicion */
  function stars(cv, getWarp, setWarp) {
    const g = cv.getContext('2d');
    const pts = Array.from({ length: 260 }, () => ({ x: Math.random() * 2 - 1, y: Math.random() * 2 - 1, z: Math.random() }));
    let off = 0;
    (function frame() {
      const w = cv.width !== innerWidth ? (cv.width = innerWidth) : cv.width;
      const h = cv.height !== innerHeight ? (cv.height = innerHeight) : cv.height;
      g.clearRect(0, 0, w, h);
      const warp = getWarp(), speed = .0006 + Math.abs(warp) * .02;
      setWarp(Math.abs(warp) < .02 ? 0 : warp * .95);
      /* rejilla del suelo */
      off = (off + speed * 6) % 1;
      g.strokeStyle = '#1b3a7733'; g.lineWidth = 1;
      const hz = h * .62;
      for (let i = 0; i < 14; i++) { const t = (i + off) / 14, y = hz + (h - hz) * t * t; g.beginPath(); g.moveTo(0, y); g.lineTo(w, y); g.stroke(); }
      for (let i = -12; i <= 12; i++) { g.beginPath(); g.moveTo(w / 2 + i * 40, hz); g.lineTo(w / 2 + i * 260, h); g.stroke(); }
      pts.forEach(p => {
        p.z -= speed * (warp < 0 ? -1 : 1);
        if (p.z <= .02) p.z = 1; if (p.z > 1) p.z = .03;
        const x = w / 2 + p.x / p.z * w * .28, y = h / 2 + p.y / p.z * h * .28, r = (1 - p.z) * 2.2;
        g.fillStyle = `rgba(150,200,255,${(1 - p.z) * .75})`;
        g.fillRect(x, y, r, r * (1 + Math.abs(warp) * 5));
      });
      requestAnimationFrame(frame);
    })();
  }

  /* Captura de una hoja de Excel con los botones numerados: cada flecha (→) resalta uno y muestra qué hace y qué decir.
     Los datos están en botones.js (window.BOTONES). */
  function botones(par, parte) {
    const D = (window.BOTONES || {})[par], list = D && D[parte];
    const nombre = parte === 'barra' ? 'Dónde pulsar' : 'Qué señalar';
    if (!list) return { title: nombre, html: '<div class="panel"><p class="big">Falta botones.js</p></div>', notes: '' };
    return {
      title: `${nombre} · ${D.hoja}`,
      notes: list.map((x, i) => `${i + 1}. ${x.b}: ${x.di}`).join('<br>'),
      init(host) {
        const pct = (v, t) => (100 * v / t).toFixed(3) + '%';
        host.innerHTML = `<div class="shotrow"><div class="shotbox"><img src="${D.img}" alt="${D.hoja}">${list.map((x, i) =>
          `<div class="pin" style="left:${pct(x.r[0], D.w)};top:${pct(x.r[1], D.h)};width:${pct(x.r[2], D.w)};height:${pct(x.r[3], D.h)}"><b>${i + 1}</b></div>`).join('')}</div>
          <div class="shotside"><ol class="shotlist">${list.map((x, i) => `<li><span>${i + 1}</span>${x.b}</li>`).join('')}</ol>
          <div class="panel shotcard"></div></div></div>`;
        const pins = $$('.pin', host), items = $$('.shotlist li', host), card = $('.shotcard', host);
        let i = -1;
        const draw = () => {
          pins.forEach((p, k) => p.classList.toggle('act', k === i));
          items.forEach((p, k) => p.classList.toggle('act', k === i));
          const x = list[i];
          card.innerHTML = x
            ? `<h3>${i + 1}. ${x.b}</h3><p><b class="lbl">Qué hace</b> ${x.hace}</p><p class="say2"><b class="lbl">Qué decir</b> “${x.di}”</p>`
            : `<p class="big">${list.length} ${parte === 'barra' ? 'botones' : 'zonas'}. Pulsa <b>→</b> para ir uno por uno.</p>`;
        };
        draw();
        return {
          enter() { i = -1; draw(); },
          next() { if (i >= list.length - 1) return false; i++; draw(); return true; },
          prev() { if (i < 0) return false; i--; draw(); return true; }
        };
      }
    };
  }

  /* El guion de voz del video práctico (guiones.js): cada flecha (→) muestra qué hacer y qué decir en ese paso. */
  function guion(par) {
    const G = (window.GUIONES || {})[par], list = G && G.practica;
    if (!list) return { title: 'Guion', html: '<div class="panel"><p class="big">Falta guiones.js</p></div>', notes: '' };
    return {
      title: 'Qué decir en cada paso',
      notes: list.map((x, i) => `${i + 1}. ${x.t}: ${x.v}`).join('<br>'),
      init(host) {
        host.innerHTML = `<div class="shotrow"><ol class="shotlist" style="width:520px;flex:none">${list.map((x, i) =>
          `<li><span>${i + 1}</span>${x.t}</li>`).join('')}</ol><div class="shotside"><div class="panel shotcard" style="min-height:420px"></div></div></div>`;
        const items = $$('.shotlist li', host), card = $('.shotcard', host);
        let i = -1;
        const draw = () => {
          items.forEach((p, k) => p.classList.toggle('act', k === i));
          const x = list[i];
          card.innerHTML = x
            ? `<h3>${i + 1}. ${x.t}</h3><p><b class="lbl">Qué hacer en Excel</b> ${x.a}</p><p class="say2"><b class="lbl">Qué decir</b> “${x.v}”</p>`
            : `<p class="big">${list.length} pasos. Pulsa <b>→</b> para ver qué hacer y qué decir en cada uno.</p>`;
        };
        draw();
        return {
          enter() { i = -1; draw(); },
          next() { if (i >= list.length - 1) return false; i++; draw(); return true; },
          prev() { if (i < 0) return false; i--; draw(); return true; }
        };
      }
    };
  }

  window.Deck = { start, scene, cover, flips, botones, guion, el, $, $$, hex };
})();
