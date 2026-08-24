// ==UserScript==
// @name         Есмет · Сборщик КМ + названия → Excel
// @namespace    esmet.kmcollector
// @version      3.0
// @description  Проходит по всем GTIN на странице "КМ на хранении", собирает коды идентификации вместе с названиями лекарств и выгружает Excel: 1 столбец — код, 2 столбец — название
// @match        *://edo.markirovka.kz/*
// @match        *://*.markirovka.kz/*
// @grant        none
// @require      https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js
// @run-at       document-idle
// ==/UserScript==

(function () {
    'use strict';

    var PROGRESS_KEY = 'kmc_progress_v1';
    var POS_KEY = 'kmc_panel_pos_v1';
    var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };
    var rand = function (min, max) { return Math.floor(min + Math.random() * (max - min)); };

    /* =====================================================================
       ОЖИДАНИЕ
       ===================================================================== */
    function waitFor(checkFn, timeout, interval) {
        timeout = timeout || 10000; interval = interval || 200;
        return new Promise(function (resolve) {
            var start = Date.now();
            var t = setInterval(function () {
                var val;
                try { val = checkFn(); } catch (e) { val = null; }
                if (val) { clearInterval(t); resolve(val); }
                else if (Date.now() - start > timeout) { clearInterval(t); resolve(null); }
            }, interval);
        });
    }

    /* =====================================================================
       ПАГИНАЦИЯ (одинаково для списка и карточки)
       ===================================================================== */
    function pageStartOf(rootSelector) {
        var root = document.querySelector(rootSelector);
        if (!root) return null;
        var info = root.querySelector('.page-info');
        if (!info) return null;
        var m = info.textContent.trim().match(/(\d+)-(\d+)/);
        return m ? parseInt(m[1], 10) : null;
    }
    function clickNextOf(rootSelector) {
        var root = document.querySelector(rootSelector);
        if (!root) return false;
        var btns = Array.prototype.slice.call(root.querySelectorAll('app-pagination .page-link'));
        var nextBtn = btns.filter(function (b) { return b.querySelector('.uil-angle-right-b'); })[0];
        if (nextBtn && !nextBtn.disabled) { nextBtn.click(); return true; }
        return false;
    }
    function clickPrevOf(rootSelector) {
        var root = document.querySelector(rootSelector);
        if (!root) return false;
        var btns = Array.prototype.slice.call(root.querySelectorAll('app-pagination .page-link'));
        var prevBtn = btns.filter(function (b) { return b.querySelector('.uil-angle-left-b'); })[0];
        if (prevBtn && !prevBtn.disabled) { prevBtn.click(); return true; }
        return false;
    }

    /* =====================================================================
       НАЗВАНИЕ ЛЕКАРСТВА — с запасными вариантами
       ===================================================================== */
    var NAME_HEAD = /наимен|назван|товар|препарат|лекарств|продукц|tovar|name/i;
    var NOT_NAME = /^[\d\s.,:/-]*$/;   // числа, даты, пустое

    function nameColumnIndex(table) {
        if (!table) return -1;
        var headRow = table.querySelector('thead tr');
        if (!headRow) return -1;
        var cells = Array.prototype.slice.call(headRow.children);
        for (var i = 0; i < cells.length; i++) {
            if (NAME_HEAD.test((cells[i].innerText || '').trim())) return i;
        }
        return -1;
    }

    function pickName(tr) {
        // 1) штатный столбец
        var el = tr.querySelector('td.name');
        var v = el ? (el.textContent || '').trim() : '';
        if (v) return v;

        // 2) столбец по заголовку таблицы
        var table = tr.closest ? tr.closest('table') : null;
        var idx = nameColumnIndex(table);
        if (idx >= 0 && tr.children[idx]) {
            v = (tr.children[idx].textContent || '').trim();
            if (v && !NOT_NAME.test(v)) return v;
        }

        // 3) самая длинная осмысленная ячейка (не код, не число)
        var best = '';
        Array.prototype.slice.call(tr.children).forEach(function (td) {
            if (td.classList.contains('gtin') || td.classList.contains('action')) return;
            var t = (td.textContent || '').trim();
            if (t.length > best.length && t.length > 4 && !NOT_NAME.test(t) && !/^\d{8,}$/.test(t)) best = t;
        });
        return best;
    }

    // название из заголовка карточки: "04870... — Аспирин 500мг"
    function nameFromTranscript(gtin) {
        var root = document.querySelector('app-gtin-transcript');
        if (!root) return '';
        var t = root.querySelector('.title');
        if (!t) return '';
        var txt = (t.textContent || '').replace(/\s+/g, ' ').trim();
        txt = txt.replace(gtin, '').replace(/^[\s—–\-:,]+/, '').trim();
        return txt.length > 3 ? txt : '';
    }

    /* =====================================================================
       СПИСОК GTIN
       ===================================================================== */
    function getListRows() {
        var root = document.querySelector('app-gtin-info');
        if (!root) return [];
        var trs = Array.prototype.slice.call(root.querySelectorAll('table tbody tr'));
        return trs.map(function (tr) {
            var gtinEl = tr.querySelector('td.gtin');
            var gtin = gtinEl ? (gtinEl.textContent || '').trim() : '';
            var btn = tr.querySelector('td.action .itemBtn');
            return { gtin: gtin, name: pickName(tr), btn: btn };
        }).filter(function (r) { return r.gtin && r.btn; });
    }

    function getFoundCount() {
        var el = document.querySelector('app-gtin-info #numberOfDocumentsFound');
        if (!el) return null;
        var m = el.textContent.match(/(\d+)/);
        return m ? parseInt(m[1], 10) : null;
    }

    async function ensureListPage(desiredStart) {
        var guard = 0;
        while (guard++ < 200) {
            var start = pageStartOf('app-gtin-info');
            if (start === desiredStart) return true;
            if (start === null) { await sleep(300); continue; }
            if (start < desiredStart) {
                if (!clickNextOf('app-gtin-info')) return false;
            } else {
                if (!clickPrevOf('app-gtin-info')) return false;
            }
            await waitFor(function () { return pageStartOf('app-gtin-info') !== start; }, 8000, 200);
        }
        return false;
    }

    /* =====================================================================
       КАРТОЧКА GTIN (расшифровка)
       ===================================================================== */
    function getTranscriptRows() {
        var root = document.querySelector('app-gtin-transcript');
        if (!root) return [];
        return Array.prototype.slice.call(root.querySelectorAll('table tbody tr'))
            .map(function (tr) { var c = tr.querySelector('td.cis'); return c ? (c.textContent || '').trim() : ''; })
            .filter(Boolean);
    }

    async function openTranscript(row) {
        row.btn.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
        var ok = await waitFor(function () {
            var root = document.querySelector('app-gtin-transcript');
            if (!root) return false;
            var titleEl = root.querySelector('.title');
            return titleEl && titleEl.textContent.indexOf(row.gtin) >= 0;
        }, 12000, 200);
        return !!ok;
    }

    async function collectTranscriptAllCodes(onTick) {
        var codes = [], seen = {}, guard = 0;
        while (guard++ < 100) {
            await waitFor(function () { return document.querySelector('app-gtin-transcript table tbody tr'); }, 8000, 200);
            await sleep(rand(150, 350));
            getTranscriptRows().forEach(function (c) { if (!seen[c]) { seen[c] = 1; codes.push(c); } });
            if (onTick) onTick(codes.length);
            var curStart = pageStartOf('app-gtin-transcript');
            if (!clickNextOf('app-gtin-transcript')) break;
            var moved = await waitFor(function () { return pageStartOf('app-gtin-transcript') !== curStart; }, 8000, 200);
            if (!moved) break;   // страница не сменилась — это была последняя
        }
        return codes;
    }

    async function goBack() {
        var root = document.querySelector('app-gtin-transcript');
        var backBtn = root ? root.querySelector('button.back') : null;
        if (backBtn) backBtn.click(); else history.back();
        var ok = await waitFor(function () { return document.querySelector('app-gtin-info table tbody tr'); }, 12000, 200);
        return !!ok;
    }

    /* =====================================================================
       ПРОГРЕСС
       ===================================================================== */
    function saveProgress(state) {
        try {
            localStorage.setItem(PROGRESS_KEY, JSON.stringify({ collected: state.collected, pageStart: state.pageStart }));
        } catch (e) {}
    }
    function loadProgress() {
        try { return JSON.parse(localStorage.getItem(PROGRESS_KEY) || 'null'); } catch (e) { return null; }
    }
    function clearProgress() { try { localStorage.removeItem(PROGRESS_KEY); } catch (e) {} }

    function statOf(collected) {
        var gtins = Object.keys(collected);
        var codes = 0, named = 0;
        gtins.forEach(function (g) {
            codes += (collected[g].codes || []).length;
            if (collected[g].name) named++;
        });
        return { gtins: gtins.length, codes: codes, named: named };
    }

    /* =====================================================================
       ОСНОВНОЙ ЦИКЛ
       ===================================================================== */
    async function runCollector(state, ui) {
        var desiredStart = state.pageStart || 1;
        while (!state.stopped) {
            var okPage = await ensureListPage(desiredStart);
            if (!okPage) { ui.status('Не удалось перейти на нужную страницу списка', 'warn'); break; }
            await sleep(rand(200, 400));

            var rows = getListRows();
            if (!rows.length) { ui.status('Список пуст — похоже, это конец', 'ok'); break; }

            var next = rows.filter(function (r) { return !state.collected[r.gtin]; })[0];
            if (next) {
                ui.status('Открываю ' + (next.name || next.gtin), 'run');
                var opened = await openTranscript(next);
                if (!opened) {
                    ui.status('Не удалось открыть ' + next.gtin + ', пропускаю', 'warn');
                    state.collected[next.gtin] = { name: next.name, codes: [], error: true };
                    ui.logRow(next.gtin, next.name, 0, true);
                } else {
                    await sleep(rand(200, 400));
                    var nm = next.name || nameFromTranscript(next.gtin);
                    var codes = await collectTranscriptAllCodes(function (n) {
                        ui.status('Собираю ' + (nm || next.gtin) + ' — ' + n, 'run');
                    });
                    state.collected[next.gtin] = { name: nm, codes: codes };
                    ui.logRow(next.gtin, nm, codes.length, false);
                    var back = await goBack();
                    if (!back) { ui.status('Не удалось вернуться к списку', 'warn'); break; }
                }
                state.pageStart = desiredStart;
                saveProgress(state);
                ui.refresh(state);
                await sleep(rand(250, 500));
                continue;
            } else {
                if (!clickNextOf('app-gtin-info')) { ui.status('Готово — достигнут конец списка', 'ok'); break; }
                desiredStart += rows.length;
                state.pageStart = desiredStart;
                await waitFor(function () { return pageStartOf('app-gtin-info') === desiredStart; }, 8000, 200);
            }
        }
        ui.status(state.stopped ? 'Остановлено' : 'Сбор завершён', 'ok');
        ui.finish();
    }

    /* =====================================================================
       ВЫГРУЗКА
       ===================================================================== */
    function stamp() {
        var d = new Date(), p = function (n) { return n < 10 ? '0' + n : '' + n; };
        return d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate()) + '_' + p(d.getHours()) + p(d.getMinutes());
    }
    function flatRows(collected) {
        var rows = [];
        Object.keys(collected).forEach(function (gtin) {
            var rec = collected[gtin];
            (rec.codes || []).forEach(function (code) { rows.push([code, rec.name || '', gtin]); });
        });
        return rows;
    }
    function exportXlsx(collected) {
        var rows = flatRows(collected);
        if (!rows.length) return 0;

        var main = [['Код идентификации', 'Название лекарства']];
        rows.forEach(function (r) { main.push([r[0], r[1]]); });
        var wsMain = XLSX.utils.aoa_to_sheet(main);
        wsMain['!cols'] = [{ wch: 46 }, { wch: 52 }];

        var sum = [['GTIN', 'Название лекарства', 'Кодов']];
        Object.keys(collected).forEach(function (g) {
            sum.push([g, collected[g].name || '', (collected[g].codes || []).length]);
        });
        var wsSum = XLSX.utils.aoa_to_sheet(sum);
        wsSum['!cols'] = [{ wch: 18 }, { wch: 52 }, { wch: 10 }];

        var wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, wsMain, 'Коды');
        XLSX.utils.book_append_sheet(wb, wsSum, 'Сводка по GTIN');
        XLSX.writeFile(wb, 'esmet_kody_' + stamp() + '.xlsx');
        return rows.length;
    }
    function exportCsv(collected) {
        var rows = flatRows(collected);
        if (!rows.length) return 0;
        var csv = '﻿' + 'sep=;\r\nКод идентификации;Название лекарства\r\n';
        rows.forEach(function (r) { csv += r[0] + ';' + String(r[1]).replace(/;/g, ',') + '\r\n'; });
        download(new Blob([csv], { type: 'text/csv;charset=utf-8' }), 'esmet_kody_' + stamp() + '.csv');
        return rows.length;
    }
    function exportTxt(collected) {
        var text = Object.keys(collected).map(function (g) {
            var rec = collected[g];
            return 'GTIN: ' + g + (rec.name ? ' — ' + rec.name : '') + ' (кодов: ' + rec.codes.length + ')\n' + rec.codes.join('\n');
        }).join('\n\n');
        if (!text) return 0;
        download(new Blob([text], { type: 'text/plain;charset=utf-8' }), 'km_codes_' + stamp() + '.txt');
        return 1;
    }
    function download(blob, filename) {
        var a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = filename;
        document.body.appendChild(a);
        a.click();
        a.remove();
        setTimeout(function () { URL.revokeObjectURL(a.href); }, 3000);
    }
    function copyCodes(collected) {
        var rows = flatRows(collected);
        if (!rows.length) return 0;
        var text = rows.map(function (r) { return r[0] + '\t' + r[1]; }).join('\n');
        if (navigator.clipboard && navigator.clipboard.writeText) {
            navigator.clipboard.writeText(text).catch(function () { legacyCopy(text); });
        } else legacyCopy(text);
        return rows.length;
    }
    function legacyCopy(text) {
        var ta = document.createElement('textarea');
        ta.value = text;
        ta.style.cssText = 'position:fixed;left:-9999px;top:0';
        document.body.appendChild(ta);
        ta.select();
        try { document.execCommand('copy'); } catch (e) {}
        ta.remove();
    }

    /* =====================================================================
       ПАНЕЛЬ (Shadow DOM — стили сайта на неё не влияют)
       ===================================================================== */
    var CSS = [
        ':host{all:initial}',
        '*{box-sizing:border-box;margin:0;padding:0}',
        '.card{',
        '  position:fixed;width:318px;z-index:2147483647;',
        '  background:#141A23;color:#E3E9F1;border:1px solid #2A3442;border-radius:13px;',
        '  box-shadow:0 12px 40px rgba(0,0,0,.45);overflow:hidden;',
        '  font-family:"Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif;font-size:13px;line-height:1.45;',
        '}',
        '.hd{display:flex;align-items:center;gap:9px;padding:11px 12px;background:#111721;border-bottom:1px solid #2A3442;cursor:grab;user-select:none}',
        '.hd.drag{cursor:grabbing}',
        '.dm{display:grid;grid-template-columns:repeat(4,3px);grid-template-rows:repeat(4,3px);gap:1.5px;padding:5px;background:#5E8CFF;border-radius:6px;flex:none}',
        '.dm i{background:#111721;border-radius:.5px}',
        '.dm i.o{background:transparent}',
        '.ttl{flex:1;min-width:0;font-size:13px;font-weight:600;letter-spacing:.1px}',
        '.ver{font-size:10px;color:#8B97A8;font-weight:400}',
        '.ic{width:22px;height:22px;border:0;background:transparent;color:#8B97A8;cursor:pointer;border-radius:6px;font-size:14px;line-height:1}',
        '.ic:hover{background:#1E2734;color:#E3E9F1}',
        '.bd{padding:12px}',
        '.big{display:flex;align-items:baseline;gap:9px;margin-bottom:2px}',
        '.big b{font-family:ui-monospace,"Cascadia Mono",Consolas,monospace;font-variant-numeric:tabular-nums;font-size:31px;font-weight:700;color:#5E8CFF;letter-spacing:-1px;line-height:1}',
        '.big span{font-size:11.5px;color:#8B97A8}',
        '.sub{font-size:11.5px;color:#8B97A8;font-variant-numeric:tabular-nums;margin-bottom:9px}',
        '.trk{height:6px;background:#0E141C;border:1px solid #2A3442;border-radius:99px;overflow:hidden;margin-bottom:11px}',
        '.trk i{display:block;height:100%;background:linear-gradient(90deg,#5E8CFF,#42C08A);width:0;transition:width .25s}',
        '.st{display:flex;align-items:center;gap:8px;padding:9px 10px;border-radius:9px;background:#1A212C;border:1px solid #2A3442;font-size:12px;margin-bottom:11px}',
        '.st .dot{width:7px;height:7px;border-radius:50%;background:#8B97A8;flex:none}',
        '.st .txt{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
        '.st.run{border-color:#5E8CFF}.st.run .dot{background:#5E8CFF;animation:bl 1s infinite}',
        '.st.ok{border-color:#42C08A}.st.ok .dot{background:#42C08A}',
        '.st.warn{border-color:#D9A03C}.st.warn .dot{background:#D9A03C}',
        '@keyframes bl{50%{opacity:.25}}',
        '.row{display:flex;gap:7px;margin-bottom:7px}',
        '.b{flex:1;border:1px solid #2A3442;background:#1A212C;color:#E3E9F1;padding:9px 10px;border-radius:9px;cursor:pointer;font:inherit;font-size:12.5px;font-weight:500;transition:.12s;white-space:nowrap}',
        '.b:hover{border-color:#5E8CFF;color:#5E8CFF}',
        '.b:disabled{opacity:.32;cursor:default;filter:grayscale(.65)}',
        '.b.go{background:#42C08A;border-color:#42C08A;color:#0B0F15;font-weight:600}',
        '.b.go:hover{filter:brightness(1.08);color:#0B0F15}',
        '.b.stop{background:#F26A5E;border-color:#F26A5E;color:#0B0F15;font-weight:600}',
        '.b.stop:hover{filter:brightness(1.08);color:#0B0F15}',
        '.b.xls{background:#5E8CFF;border-color:#5E8CFF;color:#0B0F15;font-weight:600;font-size:13px;padding:11px}',
        '.b.xls:hover{filter:brightness(1.08);color:#0B0F15}',
        '.b.sm{font-size:11.5px;padding:7px 8px}',
        '.b.danger:hover{border-color:#F26A5E;color:#F26A5E}',
        '.lab{font-size:9.5px;text-transform:uppercase;letter-spacing:.09em;color:#5F6B7C;font-weight:600;margin:12px 0 6px}',
        '.log{list-style:none;display:flex;flex-direction:column;gap:4px;max-height:132px;overflow:auto}',
        '.log li{display:flex;align-items:center;gap:8px;padding:6px 8px;background:#1A212C;border-radius:7px;font-size:11.5px}',
        '.log li .nm{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}',
        '.log li .n{font-family:ui-monospace,Consolas,monospace;font-variant-numeric:tabular-nums;color:#42C08A;flex:none}',
        '.log li.err .n{color:#F26A5E}',
        '.log li.none{justify-content:center;color:#5F6B7C;background:transparent}',
        '.card.min .bd{display:none}',
        '.card.min{width:auto}',
        '.card.min .ttl{padding-right:4px}'
    ].join('\n');

    var PANEL_HTML =
        '<div class="card" id="card">' +
        '  <div class="hd" id="hd">' +
        '    <div class="dm"><i></i><i class="o"></i><i></i><i></i><i></i><i></i><i class="o"></i><i></i>' +
        '<i class="o"></i><i></i><i></i><i class="o"></i><i></i><i></i><i class="o"></i><i></i></div>' +
        '    <div class="ttl">Сборщик КМ <span class="ver">3.0</span></div>' +
        '    <button class="ic" id="min" title="Свернуть">–</button>' +
        '  </div>' +
        '  <div class="bd" id="bd">' +
        '    <div class="big"><b id="nCodes">0</b><span>кодов собрано</span></div>' +
        '    <div class="sub" id="sub">GTIN обработано: 0</div>' +
        '    <div class="trk"><i id="bar"></i></div>' +
        '    <div class="st" id="st"><span class="dot"></span><span class="txt" id="stTxt">Готов к запуску</span></div>' +
        '    <div class="row">' +
        '      <button class="b go" id="go">Начать</button>' +
        '      <button class="b stop" id="stop" disabled>Стоп</button>' +
        '    </div>' +
        '    <button class="b xls" id="xls" style="width:100%">Скачать Excel · код + название</button>' +
        '    <div class="lab">Ещё форматы</div>' +
        '    <div class="row">' +
        '      <button class="b sm" id="csv">CSV</button>' +
        '      <button class="b sm" id="txt">TXT</button>' +
        '      <button class="b sm" id="cp">Копировать</button>' +
        '    </div>' +
        '    <div class="lab">Последние GTIN</div>' +
        '    <ul class="log" id="log"><li class="none">пока пусто</li></ul>' +
        '    <div class="row" style="margin-top:10px">' +
        '      <button class="b sm danger" id="rst">Сбросить прогресс</button>' +
        '    </div>' +
        '  </div>' +
        '</div>';

    var host = null, root = null, state = null, logRows = [];

    function $(id) { return root.getElementById(id); }

    function placeCard(card) {
        var pos = null;
        try { pos = JSON.parse(localStorage.getItem(POS_KEY) || 'null'); } catch (e) {}
        var w = 318, h = 420;
        var left = pos ? pos.left : 16;
        var top = pos ? pos.top : Math.max(16, window.innerHeight - h - 16);
        left = Math.min(Math.max(0, left), Math.max(0, window.innerWidth - w));
        top = Math.min(Math.max(0, top), Math.max(0, window.innerHeight - 60));
        card.style.left = left + 'px';
        card.style.top = top + 'px';
    }

    function makeDraggable(card, handle) {
        var sx = 0, sy = 0, ox = 0, oy = 0, moving = false;
        handle.addEventListener('mousedown', function (e) {
            if (e.target.classList.contains('ic')) return;
            moving = true;
            handle.classList.add('drag');
            sx = e.clientX; sy = e.clientY;
            ox = parseInt(card.style.left, 10) || 0;
            oy = parseInt(card.style.top, 10) || 0;
            e.preventDefault();
        });
        document.addEventListener('mousemove', function (e) {
            if (!moving) return;
            var left = Math.min(Math.max(0, ox + e.clientX - sx), window.innerWidth - card.offsetWidth);
            var top = Math.min(Math.max(0, oy + e.clientY - sy), window.innerHeight - 44);
            card.style.left = left + 'px';
            card.style.top = top + 'px';
        });
        document.addEventListener('mouseup', function () {
            if (!moving) return;
            moving = false;
            handle.classList.remove('drag');
            try {
                localStorage.setItem(POS_KEY, JSON.stringify({
                    left: parseInt(card.style.left, 10), top: parseInt(card.style.top, 10)
                }));
            } catch (e) {}
        });
    }

    function status(text, kind) {
        var st = $('st');
        st.className = 'st' + (kind ? ' ' + kind : '');
        $('stTxt').textContent = text;
        $('stTxt').title = text;
    }

    function refresh(s) {
        var stat = statOf(s.collected);
        var found = getFoundCount();
        $('nCodes').textContent = stat.codes;
        $('sub').textContent = 'GTIN обработано: ' + stat.gtins + (found ? ' из ' + found : '') +
            ' · с названием: ' + stat.named;
        $('bar').style.width = (found ? Math.min(100, Math.round(stat.gtins / found * 100)) : 0) + '%';
    }

    function logRow(gtin, name, count, isErr) {
        logRows.unshift({ gtin: gtin, name: name, count: count, err: isErr });
        if (logRows.length > 12) logRows.length = 12;
        var ul = $('log');
        ul.innerHTML = '';
        if (!logRows.length) { ul.innerHTML = '<li class="none">пока пусто</li>'; return; }
        logRows.forEach(function (r) {
            var li = document.createElement('li');
            li.className = r.err ? 'err' : '';
            li.title = r.gtin + (r.name ? ' — ' + r.name : '');
            var nm = document.createElement('span');
            nm.className = 'nm';
            nm.textContent = r.name || r.gtin;
            var n = document.createElement('span');
            n.className = 'n';
            n.textContent = r.err ? 'ошибка' : r.count;
            li.appendChild(nm); li.appendChild(n);
            ul.appendChild(li);
        });
    }

    /* Сохранённый прогресс поднимается молча — ничего не спрашивая.
       Вопрос «продолжить или начать заново» задаётся один раз, при запуске сбора,
       чтобы случайный отказ не стёр уже собранные коды. */
    var askedResume = false;

    function getState() {
        if (state) return state;
        var saved = loadProgress();
        state = {
            collected: (saved && saved.collected) || {},
            pageStart: (saved && saved.pageStart) || 1,
            stopped: false
        };
        return state;
    }

    function confirmResume() {
        var s = getState();
        var n = Object.keys(s.collected).length;
        if (askedResume || !n) { askedResume = true; return; }
        askedResume = true;
        var cont = confirm('Найден сохранённый прогресс (' + n + ' GTIN). Продолжить с него?\n\n' +
                           'Отмена — начать заново, собранное будет удалено.');
        if (!cont) {
            clearProgress();
            state = { collected: {}, pageStart: 1, stopped: false };
            logRows = [];
            $('log').innerHTML = '<li class="none">пока пусто</li>';
            refresh(state);
        }
    }

    function buildPanel() {
        if (host) return;
        host = document.createElement('div');
        host.id = 'kmc-host';
        document.body.appendChild(host);
        root = host.attachShadow({ mode: 'open' });
        var style = document.createElement('style');
        style.textContent = CSS;
        root.appendChild(style);
        var box = document.createElement('div');
        box.innerHTML = PANEL_HTML;
        root.appendChild(box);

        var card = $('card');
        placeCard(card);
        makeDraggable(card, $('hd'));

        $('min').addEventListener('click', function () {
            var min = card.classList.toggle('min');
            $('min').textContent = min ? '+' : '–';
            $('min').title = min ? 'Развернуть' : 'Свернуть';
        });

        var ui = {
            status: status,
            refresh: refresh,
            logRow: logRow,
            finish: function () { $('go').disabled = false; $('stop').disabled = true; }
        };

        $('go').addEventListener('click', async function () {
            confirmResume();
            var s = getState();
            s.stopped = false;
            $('go').disabled = true;
            $('stop').disabled = false;
            status('Запуск сбора…', 'run');
            await runCollector(s, ui);
        });
        $('stop').addEventListener('click', function () {
            if (state) state.stopped = true;
            status('Останавливаюсь после текущего шага…', 'warn');
        });

        $('xls').addEventListener('click', function () {
            var s = getState();
            var n = exportXlsx(s.collected);
            status(n ? ('Excel скачан: ' + n + ' строк') : 'Пока нечего выгружать', n ? 'ok' : 'warn');
        });
        $('csv').addEventListener('click', function () {
            var s = getState();
            var n = exportCsv(s.collected);
            status(n ? ('CSV скачан: ' + n + ' строк') : 'Пока нечего выгружать', n ? 'ok' : 'warn');
        });
        $('txt').addEventListener('click', function () {
            var s = getState();
            var n = exportTxt(s.collected);
            status(n ? 'TXT скачан' : 'Пока нечего выгружать', n ? 'ok' : 'warn');
        });
        $('cp').addEventListener('click', function () {
            var s = getState();
            var n = copyCodes(s.collected);
            status(n ? ('Скопировано ' + n + ' строк') : 'Пока нечего копировать', n ? 'ok' : 'warn');
        });
        $('rst').addEventListener('click', function () {
            if (!confirm('Удалить весь сохранённый прогресс сбора кодов?')) return;
            clearProgress();
            state = { collected: {}, pageStart: 1, stopped: false };
            logRows = [];
            $('log').innerHTML = '<li class="none">пока пусто</li>';
            refresh(state);
            status('Прогресс сброшен', 'ok');
        });

        var s0 = getState();
        refresh(s0);
        var n0 = Object.keys(s0.collected).length;
        if (n0) status('Есть сохранённый прогресс: ' + n0 + ' GTIN', 'ok');
    }

    /* =====================================================================
       ПАНЕЛЬ ТОЛЬКО НА НУЖНЫХ СТРАНИЦАХ
       ===================================================================== */
    function tick() {
        var onList = !!document.querySelector('app-gtin-info');
        var onCard = !!document.querySelector('app-gtin-transcript');
        if ((onList || onCard) && document.body) buildPanel();
    }
    setInterval(tick, 800);
    tick();
})();
