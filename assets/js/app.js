(function () {
  'use strict';

  var DECK = window.AMBER_DECK;
  if (!DECK) return;

  var doc = document;
  var app = doc.getElementById('app');
  var stage = doc.getElementById('stage');
  var prevBtn = doc.getElementById('btnPrev');
  var nextBtn = doc.getElementById('btnNext');
  var overviewBtn = doc.getElementById('btnOverview');
  var fullscreenBtn = doc.getElementById('btnFullscreen');
  var overview = doc.getElementById('overview');
  var overviewGrid = doc.getElementById('overviewGrid');
  var overviewClose = doc.getElementById('overviewClose');
  var counterCur = doc.getElementById('counterCur');
  var counterTotal = doc.getElementById('counterTotal');
  var progressFill = doc.getElementById('progressFill');
  var toastEl = doc.getElementById('toast');
  var boot = doc.getElementById('boot');
  var finePointer = window.matchMedia && window.matchMedia('(hover: hover) and (pointer: fine)').matches;

  var total = DECK.pageCount;
  var index = -1;
  var slideEls = [];
  var videoSlides = {};
  var videoShells = {};
  var overviewCards = [];
  var overviewBuilt = false;
  var idleTimer = 0;
  var hintTimer = 0;
  var toastTimer = 0;
  var swipe = null;
  var activeTouchPointers = 0;
  var suppressClickUntil = 0;
  var lastTouchAt = 0;
  var lastNavAt = 0;
  var lastFocusNavAt = 0;

  function pad(n) { return n < 10 ? '0' + n : String(n); }
  function clamp(n, lo, hi) { return Math.max(lo, Math.min(hi, n)); }
  function rectToStyle(el, x, y, w, h, baseW, baseH) {
    el.style.left = (x / baseW * 100).toFixed(5) + '%';
    el.style.top = (y / baseH * 100).toFixed(5) + '%';
    el.style.width = (w / baseW * 100).toFixed(5) + '%';
    el.style.height = (h / baseH * 100).toFixed(5) + '%';
  }

  /* ---------- build slide DOM (only 480px placeholders are referenced up front) ---------- */
  DECK.slides.forEach(function (s, i) {
    var sec = doc.createElement('section');
    sec.className = 'slide';
    sec.dataset.index = String(i);
    sec.setAttribute('role', 'group');
    sec.setAttribute('aria-roledescription', '幻灯片');
    sec.setAttribute('aria-label', '第 ' + (i + 1) + ' 页，共 ' + total + ' 页：' + s.title);
    sec.setAttribute('aria-hidden', 'true');

    var img = doc.createElement('img');
    img.className = 'still';
    img.alt = s.title;
    img.dataset.full = s.src;
    img.decoding = 'async';
    img.draggable = false;
    img.width = DECK.width;
    img.height = DECK.height;
    sec.appendChild(img);
    stage.appendChild(sec);
    slideEls.push(sec);
  });

  /* ---------- video overlays at the exact original PowerPoint geometry ---------- */
  var overlayAdded = {};
  DECK.videos.forEach(function (v) {
    videoSlides[v.slide - 1] = true;
    var sec = slideEls[v.slide - 1];
    var shell = doc.createElement('div');
    shell.className = 'video-shell';
    shell.dataset.videoId = v.id;
    rectToStyle(shell, v.rect.x, v.rect.y, v.rect.w, v.rect.h, DECK.slideWidth, DECK.slideHeight);

    var video = doc.createElement('video');
    video.dataset.videoId = v.id;
    video.src = v.src;
    video.dataset.poster = v.poster;
    video.preload = 'none';
    video.playsInline = true;
    video.setAttribute('playsinline', '');
    video.setAttribute('webkit-playsinline', '');
    video.setAttribute('x5-playsinline', '');
    video.setAttribute('x5-video-player-type', 'h5-page');
    video.setAttribute('controlsList', 'nodownload');
    video.disablePictureInPicture = true;
    video.setAttribute('aria-label', '视频：' + v.label);
    video.tabIndex = -1;

    var hit = doc.createElement('button');
    hit.type = 'button';
    hit.className = 'video-hit';
    hit.setAttribute('aria-label', '播放视频：' + v.label);
    hit.title = '播放视频：' + v.label;
    hit.addEventListener('click', function (ev) {
      if (Date.now() < suppressClickUntil) return;
      ev.stopPropagation();
      startVideo(v, shell, ev.detail === 0);
    });

    video.addEventListener('error', function () {
      if (shell.classList.contains('is-active')) {
        resetShell(shell);
        sec.classList.remove('video-active');
        showToast('视频加载失败。请使用最新版 Chrome、Edge 或 Safari 打开本页面。');
      }
    });
    video.addEventListener('ended', function () {
      try { video.pause(); } catch (e) {}
    });
    video.addEventListener('playing', function () {
      shell.classList.remove('is-loading');
    });
    video.addEventListener('waiting', function () {
      if (shell.classList.contains('is-active')) shell.classList.add('is-loading');
    });

    var loader = doc.createElement('div');
    loader.className = 'video-loader';
    loader.setAttribute('aria-hidden', 'true');
    loader.textContent = '视频加载中…';

    shell.appendChild(video);
    shell.appendChild(hit);
    shell.appendChild(loader);
    sec.appendChild(shell);
    videoShells[v.id] = { shell: shell, video: video, hit: hit, data: v, slide: sec };

    if (v.overlay && !overlayAdded[v.slide]) {
      overlayAdded[v.slide] = true;
      var layer = doc.createElement('img');
      layer.className = 'title-overlay';
      layer.src = v.overlay;
      layer.alt = '';
      layer.draggable = false;
      layer.setAttribute('aria-hidden', 'true');
      rectToStyle(layer, v.overlayRect.x, v.overlayRect.y, v.overlayRect.w, v.overlayRect.h, DECK.width, DECK.height);
      sec.appendChild(layer);
    }
  });

  /* ---------- overview dialog ---------- */
  function buildOverview() {
    DECK.slides.forEach(function (s, i) {
      var card = doc.createElement('button');
      card.type = 'button';
      card.className = 'overview-card';
      card.dataset.index = String(i);
      card.setAttribute('aria-label', '第 ' + (i + 1) + ' 页：' + s.title);
      var im = doc.createElement('img');
      im.src = s.thumb;
      im.alt = '';
      im.loading = 'lazy';
      im.decoding = 'async';
      im.draggable = false;
      var meta = doc.createElement('span');
      meta.className = 'ov-meta';
      var num = doc.createElement('span');
      num.className = 'ov-num';
      num.textContent = pad(i + 1);
      var title = doc.createElement('span');
      title.className = 'ov-title';
      title.textContent = s.title;
      meta.appendChild(num);
      meta.appendChild(title);
      card.appendChild(im);
      card.appendChild(meta);
      card.addEventListener('click', function () {
        goTo(i);
        closeOverview();
      });
      overviewGrid.appendChild(card);
      overviewCards.push(card);
    });
  }

  function syncOverview() {
    overviewCards.forEach(function (card, i) {
      if (i === index) card.setAttribute('aria-current', 'page');
      else card.removeAttribute('aria-current');
    });
  }

  function openOverview() {
    if (overview.open) return;
    if (!overviewBuilt) { buildOverview(); overviewBuilt = true; }
    syncOverview();
    if (typeof overview.showModal === 'function') overview.showModal();
    else overview.setAttribute('open', '');
    doc.body.classList.add('overview-open');
    wakeUI(15000);
    if (overviewCards[index]) {
      requestAnimationFrame(function () {
        try { overviewCards[index].scrollIntoView({ block: 'nearest' }); } catch (e) {}
      });
    }
  }

  function closeOverview() {
    if (overview.open && typeof overview.close === 'function') overview.close();
    else if (overview.open) overview.removeAttribute('open');
    doc.body.classList.remove('overview-open');
    wakeUI(3600);
  }

  overviewClose.addEventListener('click', closeOverview);
  overview.addEventListener('click', function (e) {
    if (e.target === overview) closeOverview();
  });
  overview.addEventListener('close', function () {
    doc.body.classList.remove('overview-open');
    wakeUI(3600);
  });

  /* ---------- progressive, lazy full-resolution image loading ---------- */
  function loadStill(i) {
    var sec = slideEls[i];
    var img = sec && sec.querySelector('.still');
    if (!img || img.dataset.fullLoaded === '1' || img.dataset.loading === '1') return;
    img.dataset.loading = '1';
    var pre = new Image();
    pre.decoding = 'async';
    pre.onload = function () {
      img.src = pre.src;
      img.dataset.fullLoaded = '1';
      img.dataset.loading = '';
      sec.classList.add('still-ready');
    };
    pre.onerror = function () {
      img.dataset.loading = '';
      showToast('第 ' + (i + 1) + ' 页图片未能载入，请确认 assets/slides 文件夹完整。');
    };
    pre.src = DECK.slides[i].src;
  }

  function prefetchAround(i) {
    window.setTimeout(function () {
      [i + 1, i - 1].forEach(function (j) {
        if (j < 0 || j >= total) return;
        var pre = new Image();
        pre.decoding = 'async';
        pre.src = DECK.slides[j].src;
      });
    }, 160);
  }

  function primeVideosOnSlide(i) {
    var sec = slideEls[i];
    if (!sec) return;
    Array.prototype.forEach.call(sec.querySelectorAll('video'), function (video) {
      if (video.dataset.primed === '1') return;
      video.dataset.primed = '1';
      if (video.dataset.poster && !video.getAttribute('poster')) video.poster = video.dataset.poster;
      // Start buffering as soon as a video slide is opened so the first click
      // is as close to instant as the visitor's connection allows.
      video.preload = 'auto';
      try { video.load(); } catch (e) {}
    });
  }

  /* ---------- video state ---------- */
  function resetShell(shell) {
    var video = shell.querySelector('video');
    if (video) {
      try { video.pause(); } catch (e) {}
      try { video.currentTime = 0; } catch (e2) {}
      video.controls = false;
      video.removeAttribute('controls');
      video.tabIndex = -1;
    }
    shell.classList.remove('is-active', 'is-loading');
  }

  function resetVideosOnSlide(i) {
    var sec = slideEls[i];
    if (!sec) return;
    Array.prototype.forEach.call(sec.querySelectorAll('.video-shell'), function (shell) {
      resetShell(shell);
      var video = shell.querySelector('video');
      if (video) {
        // Abort buffering for pages we have left, so it cannot compete with
        // the video the visitor is about to play next.
        video.preload = 'none';
        try { video.load(); } catch (e) {}
        delete video.dataset.primed;
      }
    });
    sec.classList.remove('video-active');
  }

  function startVideo(v, shell, focusVideo) {
    var sec = slideEls[v.slide - 1];
    if (!sec || index !== v.slide - 1) return;
    if (shell.classList.contains('is-active')) return;

    // Only one video runs at a time on a given page.
    Array.prototype.forEach.call(sec.querySelectorAll('.video-shell.is-active'), function (other) {
      if (other !== shell) resetShell(other);
    });
    sec.classList.add('video-active');
    shell.classList.add('is-active', 'is-loading');
    var video = shell.querySelector('video');
    video.controls = true;
    video.tabIndex = 0;
    if (focusVideo) {
      try { video.focus({ preventScroll: true }); } catch (e) { try { video.focus(); } catch (e2) {} }
    }

    var promise;
    try { promise = video.play(); } catch (err) { promise = Promise.reject(err); }
    if (promise && typeof promise.catch === 'function') {
      promise.catch(function (err) {
        // AbortError can be fired when navigating away while loading; ignore in that case.
        if (index !== v.slide - 1 || !shell.classList.contains('is-active')) return;
        resetShell(shell);
        sec.classList.remove('video-active');
        if (video.error) showToast('视频加载失败。请使用最新版 Chrome、Edge 或 Safari 播放。');
        else showToast('视频未能开始播放，请再点击一次播放按钮。');
        wakeUI();
      });
    }
  }

  /* ---------- navigation ---------- */
  function writeHash(i) {
    var hash = '#slide=' + (i + 1);
    if (location.hash === hash) return;
    try { history.replaceState(null, '', hash); }
    catch (e) { try { location.hash = hash; } catch (e2) {} }
  }

  function updateChrome() {
    counterCur.textContent = pad(index + 1);
    counterTotal.textContent = pad(total);
    prevBtn.disabled = index <= 0;
    nextBtn.disabled = index >= total - 1;
    prevBtn.setAttribute('aria-disabled', String(index <= 0));
    nextBtn.setAttribute('aria-disabled', String(index >= total - 1));
    progressFill.style.width = ((index + 1) / total * 100).toFixed(3) + '%';
    doc.title = DECK.title + ' ' + DECK.subtitle + ' · ' + pad(index + 1) + '/' + pad(total);
    syncOverview();
  }

  function readHashIndex() {
    var raw = location.hash.replace(/^#/, '');
    var m = /^(?:slide=)?(\d+)$/i.exec(raw);
    if (!m) return -1;
    var n = parseInt(m[1], 10) - 1;
    return (n >= 0 && n < total) ? n : -1;
  }

  function goTo(next, opts) {
    opts = opts || {};
    next = clamp(Number(next) || 0, 0, total - 1);
    if (next === index && !opts.force) return;
    var old = index;
    if (old >= 0) {
      resetVideosOnSlide(old);
      slideEls[old].classList.remove('active');
      slideEls[old].setAttribute('aria-hidden', 'true');
    }
    index = next;
    var sec = slideEls[index];
    sec.classList.add('active');
    sec.classList.remove('still-ready');
    var activeStill = sec.querySelector('.still');
    if (!activeStill.getAttribute('src')) activeStill.src = DECK.slides[index].thumb;
    if (activeStill.dataset.fullLoaded === '1') sec.classList.add('still-ready');
    sec.setAttribute('aria-hidden', 'false');
    loadStill(index);
    primeVideosOnSlide(index);
    // Warm the next video slide (looking up to two pages ahead, through a
    // section/title page). It gives the next clip time to buffer before the
    // visitor even arrives, so pressing play feels immediate.
    for (var look = index + 1; look <= index + 2 && look < total; look++) {
      if (videoSlides[look]) { primeVideosOnSlide(look); break; }
    }
    prefetchAround(index);
    updateChrome();
    writeHash(index);
    wakeUI(opts.initial ? 4600 : 3400);
    if (boot && !boot.classList.contains('hidden')) boot.classList.add('hidden');
  }

  function goNext() {
    var now = Date.now();
    if (index >= total - 1) { showToast('已经是最后一页'); return; }
    if (now - lastNavAt < 130) return;
    lastNavAt = now;
    goTo(index + 1);
  }

  function goPrev() {
    var now = Date.now();
    if (index <= 0) { showToast('已经是第一页'); return; }
    if (now - lastNavAt < 130) return;
    lastNavAt = now;
    goTo(index - 1);
  }

  prevBtn.addEventListener('click', function () { lastNavAt = 0; goPrev(); });
  nextBtn.addEventListener('click', function () { lastNavAt = 0; goNext(); });
  overviewBtn.addEventListener('click', openOverview);

  /* ---------- fullscreen ---------- */
  function toggleFullscreen() {
    var root = doc.documentElement;
    if (!root.requestFullscreen) {
      showToast('当前浏览器不支持网页全屏，可使用浏览器的全屏菜单。');
      return;
    }
    if (doc.fullscreenElement) {
      var p = doc.exitFullscreen && doc.exitFullscreen();
      if (p && p.catch) p.catch(function () {});
    } else {
      var q = root.requestFullscreen();
      if (q && q.catch) q.catch(function () { showToast('无法进入全屏，请使用浏览器的全屏菜单。'); });
    }
  }
  if (fullscreenBtn) {
    fullscreenBtn.addEventListener('click', toggleFullscreen);
    if (!doc.documentElement.requestFullscreen) fullscreenBtn.style.display = 'none';
  }
  doc.addEventListener('fullscreenchange', function () {
    if (fullscreenBtn) {
      fullscreenBtn.setAttribute('aria-pressed', String(!!doc.fullscreenElement));
      fullscreenBtn.title = doc.fullscreenElement ? '退出全屏（F）' : '全屏（F）';
    }
    fitStage();
    wakeUI();
  });

  /* ---------- stage sizing (strict 16:9; portrait phones get black letterbox) ---------- */
  function fitStage() {
    var vw = window.innerWidth;
    var vh = window.innerHeight;
    // Use the layout viewport (not visualViewport) here. When the visitor
    // pinch-zooms to read dense slides, the visual viewport shrinks; keeping
    // the layout width stable is what lets the zoomed image stay enlarged.
    var w = Math.min(vw, vh * 16 / 9);
    var h = w * 9 / 16;
    stage.style.width = w + 'px';
    stage.style.height = h + 'px';
  }
  window.addEventListener('resize', fitStage);
  window.addEventListener('orientationchange', function () { window.setTimeout(fitStage, 120); });

  /* ---------- auto-hiding chrome ---------- */
  function wakeUI(ms) {
    if (!app) return;
    app.classList.remove('ui-idle');
    window.clearTimeout(idleTimer);
    idleTimer = window.setTimeout(function () {
      var pill = doc.querySelector('.control-pill');
      if (overview.open) { wakeUI(8000); return; }
      if (pill && pill.matches(':hover')) { wakeUI(1400); return; }
      if (doc.activeElement && pill && pill.contains(doc.activeElement)) { wakeUI(1800); return; }
      app.classList.add('ui-idle');
    }, ms || 3200);
  }

  window.addEventListener('pointermove', function () { wakeUI(); }, { passive: true });
  window.addEventListener('pointerdown', function () { wakeUI(4200); }, { passive: true });
  doc.addEventListener('focusin', function () { wakeUI(4800); });

  /* ---------- click, keyboard and swipe ---------- */
  stage.addEventListener('click', function (e) {
    if (Date.now() < suppressClickUntil) return;
    if (Date.now() - lastTouchAt < 900) return;
    if (e.detail > 1) return;
    if (e.button !== undefined && e.button !== 0) return;
    if (e.target.closest && e.target.closest('button, a, video, .video-shell.is-active')) return;
    var r = stage.getBoundingClientRect();
    var x = e.clientX - r.left;
    if (x < r.width * 0.22) { lastNavAt = 0; goPrev(); }
    else { lastNavAt = 0; goNext(); }
  }, false);

  stage.addEventListener('pointerdown', function (e) {
    if (e.pointerType === 'touch') {
      activeTouchPointers += 1;
      // A second finger starts a native pinch-zoom; never treat it as a swipe.
      if (activeTouchPointers === 1 && !(e.target.closest && e.target.closest('.video-shell.is-active'))) {
        swipe = { id: e.pointerId, x: e.clientX, y: e.clientY, t: Date.now() };
      } else {
        swipe = null;
      }
    }
  }, { passive: true });
  stage.addEventListener('pointerup', function (e) {
    if (e.pointerType === 'touch') activeTouchPointers = Math.max(0, activeTouchPointers - 1);
    if (!swipe || e.pointerId !== swipe.id) return;
    var dx = e.clientX - swipe.x;
    var dy = e.clientY - swipe.y;
    var dt = Date.now() - swipe.t;
    swipe = null;
    lastTouchAt = Date.now();
    if (Math.abs(dx) >= 46 && Math.abs(dx) > Math.abs(dy) * 1.25 && dt < 900) {
      suppressClickUntil = Date.now() + 500;
      lastNavAt = 0;
      if (dx < 0) goNext(); else goPrev();
    }
  }, { passive: true });
  stage.addEventListener('pointercancel', function (e) {
    if (e.pointerType === 'touch') activeTouchPointers = Math.max(0, activeTouchPointers - 1);
    swipe = null;
  }, { passive: true });

  doc.addEventListener('keydown', function (e) {
    wakeUI(4500);
    if (overview.open) return;
    var t = e.target;
    if (t && t.closest && t.closest('button, a, input, textarea, select, [contenteditable="true"]')) {
      if (e.key === ' ' || e.key === 'Enter') return;
    }
    if (e.defaultPrevented || e.ctrlKey || e.metaKey || e.altKey) return;
    var k = e.key;
    // Native video controls own their keyboard interaction; PageUp/PageDown remain deck shortcuts.
    if (t && t.tagName === 'VIDEO') {
      if (k === 'PageDown') { e.preventDefault(); lastNavAt = 0; goNext(); return; }
      if (k === 'PageUp') { e.preventDefault(); lastNavAt = 0; goPrev(); return; }
      if (k === 'Escape') { try { t.blur(); } catch (e3) {} return; }
      if (k === ' ' || k.indexOf('Arrow') === 0 || k === 'Home' || k === 'End') return;
    }
    if (k === 'ArrowRight' || k === 'ArrowDown' || k === 'PageDown' || k === ' ') {
      e.preventDefault(); lastNavAt = 0; goNext();
    } else if (k === 'ArrowLeft' || k === 'ArrowUp' || k === 'PageUp') {
      e.preventDefault(); lastNavAt = 0; goPrev();
    } else if (k === 'Home') {
      e.preventDefault(); goTo(0);
    } else if (k === 'End') {
      e.preventDefault(); goTo(total - 1);
    } else if (k === 'f' || k === 'F') {
      e.preventDefault(); toggleFullscreen();
    } else if (k === 'o' || k === 'O') {
      e.preventDefault(); openOverview();
    }
  });

  window.addEventListener('hashchange', function () {
    var i = readHashIndex();
    if (i >= 0 && i !== index) goTo(i);
  });

  doc.addEventListener('visibilitychange', function () {
    if (!doc.hidden) return;
    if (index >= 0) {
      Array.prototype.forEach.call(slideEls[index].querySelectorAll('.video-shell.is-active video'), function (v) {
        try { v.pause(); } catch (e) {}
      });
    }
  });

  /* ---------- toast ---------- */
  function showToast(msg) {
    if (!toastEl) return;
    toastEl.textContent = msg;
    toastEl.classList.add('show');
    window.clearTimeout(toastTimer);
    toastTimer = window.setTimeout(function () { toastEl.classList.remove('show'); }, 3200);
  }

  /* ---------- public hook used by automated checks & for console users ---------- */
  window.ABaoH5 = {
    version: '1.0.0',
    get index() { return index; },
    get total() { return total; },
    goTo: function (oneBased) { goTo(Number(oneBased) - 1); },
    next: goNext,
    prev: goPrev,
    openOverview: openOverview,
    closeOverview: closeOverview,
    play: function (videoId) {
      var rec = videoShells[videoId];
      if (rec) startVideo(rec.data, rec.shell, false);
    },
    state: function () {
      return {
        index: index,
        page: index + 1,
        total: total,
        activeVideos: Object.keys(videoShells).filter(function (id) { return videoShells[id].shell.classList.contains('is-active'); }),
        video: Object.keys(videoShells).reduce(function (out, id) {
          var v = videoShells[id].video;
          out[id] = {
            readyState: v.readyState, networkState: v.networkState, paused: v.paused,
            ended: v.ended, duration: isFinite(v.duration) ? v.duration : null,
            currentTime: v.currentTime, error: v.error ? v.error.code : null,
            naturalWidth: v.videoWidth, naturalHeight: v.videoHeight
          };
          return out;
        }, {})
      };
    }
  };

  counterTotal.textContent = pad(total);
  fitStage();
  var initial = readHashIndex();
  if (initial < 0) initial = 0;
  goTo(initial, { initial: true, force: true });
  window.setTimeout(function () { fitStage(); }, 0);
})();
