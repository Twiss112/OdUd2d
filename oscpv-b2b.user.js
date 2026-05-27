// ==UserScript==
// @name         OSCPV B2B — Пошук полісів (Odoo + Universalna)
// @namespace    universalna.oscpv.b2b
// @version      1.0.7-b2b
// @description  B2B: пакетний пошук полісів ОСЦПВ для юридичних осіб за ЄДРПОУ
// @author       custom
// @match        https://odoo.icu.int/*
// @match        https://dict.universalna.com/*
// @require      https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js
// @grant        GM_xmlhttpRequest
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_deleteValue
// @grant        GM_addValueChangeListener
// @grant        GM_removeValueChangeListener
// @connect      import-tool.universalna.com
// @connect      dict.universalna.com
// @run-at       document-start
// ==/UserScript==

(function() {
    'use strict';

    // =====================================================================
    //                          КОНФІГУРАЦІЯ
    // =====================================================================
    const CONFIG = {
        TABLE_URL: 'https://dict.universalna.com/table/444',
        INSERT_URL: 'https://dict.universalna.com/api/24/insert/InsuredLoss?zip=true&idtbl=444',
        RUN_URL: 'https://import-tool.universalna.com/api/task/MtsbuInsuredLoss_PROD/run',
        DELAY_AFTER_RUN: 6000,
        DELAY_BETWEEN_IPN: 1500,    // мс - пауза між ЄДРПОУ (зберіг назву для сумісності)
        ROW_WAIT_TIMEOUT: 30000,
        ROW_WAIT_INTERVAL: 500,
    };

    // Категорії ТЗ для табів і фарбування pill-бейджів
    // ключ: код з vehicle_type (A1, B1, C1, тощо)
    // group: ID табу для групування
    const VEHICLE_GROUPS = [
        { id: 'all',      label: 'Всі',         emoji: '',     codes: null },
        { id: 'truck',    label: 'Вантажні',    emoji: '🚛',   codes: ['C1', 'C2'] },
        { id: 'agro',     label: 'Сільгосп',    emoji: '🚜',   codes: ['G', 'H'] },
        { id: 'car',      label: 'Легкові',     emoji: '🚗',   codes: ['B1', 'B2', 'B3', 'B4', 'B5'] },
        { id: 'bus',      label: 'Автобуси',    emoji: '🚌',   codes: ['D1', 'D2'] },
        { id: 'moto',     label: 'Мото',        emoji: '🏍️',  codes: ['A1', 'A2'] },
        { id: 'trailer',  label: 'Причепи',     emoji: '🛻',   codes: ['E', 'F'] },
    ];

    // Витягуємо код категорії з рядка типу "C1 - вантажні автомобілі..."
    function getVehicleCode(vehicleType) {
        if (!vehicleType) return '';
        const m = String(vehicleType).match(/^([A-Z]\d?)\s*[-—]/);
        return m ? m[1] : '';
    }

    function getVehicleGroup(vehicleType) {
        const code = getVehicleCode(vehicleType);
        if (!code) return 'other';
        for (const g of VEHICLE_GROUPS) {
            if (g.codes && g.codes.includes(code)) return g.id;
        }
        return 'other';
    }

    // Глобальне сховище актуального токена — оновлюється при кожному запиті сайту
    let LIVE_TOKEN = null;

    // ВАЖЛИВО: ставимо перехоплювач токена ДО будь-якої логіки,
    // щоб гарантовано побачити запити які сайт робить при завантаженні
    if (location.hostname === 'dict.universalna.com') {
        installTokenSniffer();
    }

    function installTokenSniffer() {
        try {
            const origFetch = window.fetch;
            window.fetch = function(input, init) {
                try {
                    const headers = (init && init.headers) || (input && input.headers) || {};
                    let auth = null;
                    if (headers instanceof Headers) {
                        auth = headers.get('Authorization') || headers.get('authorization');
                    } else if (typeof headers === 'object') {
                        auth = headers['Authorization'] || headers['authorization'];
                    }
                    if (auth && auth.startsWith('Bearer ')) {
                        LIVE_TOKEN = auth.slice(7);
                    }
                } catch(e) {}
                return origFetch.apply(this, arguments);
            };

            const origSetHeader = XMLHttpRequest.prototype.setRequestHeader;
            XMLHttpRequest.prototype.setRequestHeader = function(name, value) {
                try {
                    if (name && name.toLowerCase() === 'authorization' && value && value.startsWith('Bearer ')) {
                        LIVE_TOKEN = value.slice(7);
                    }
                } catch(e) {}
                return origSetHeader.apply(this, arguments);
            };
            console.log('[OSCPV] Token sniffer installed');
        } catch(e) {
            console.warn('[OSCPV] Could not install sniffer:', e);
        }
    }

    // ====== Колонки таблиці (порядок з HTML el-table_1_column_N) ======
    // 1=id, 2=label_, 3=ident_code, 4=plate_no, 5=vin,
    // 6=surname, 7=given_name, 8=middle_name, 9=start_date, 10=end_date,
    // 11=policy_type, 12=server_, 13=status, 14=processDate,
    // 15=errorCode, 16=errorMsg, 17=url, 18=request, 19=response,
    // 20=DateCreate, 21=DateModify, 22=UserCreate, 23=UserModify
    const COL = {
        ID: 0, LABEL: 1, IDENT_CODE: 2,
        STATUS: 12, RESPONSE: 18
    };

    // =====================================================================
    //                    РОУТИНГ ПО САЙТАМ
    // =====================================================================
    const host = location.hostname;

    if (host === 'odoo.icu.int') {
        initOdooSide();
    } else if (host === 'dict.universalna.com') {
        initDictSide();
    }


    // =====================================================================
    //                    СТОРОНА ODOO (UI + керування)
    // =====================================================================
    function initOdooSide() {
        // Чекаємо появи навігаційної панелі Odoo і вставляємо кнопку
        const tryInsertButton = () => {
            if (document.getElementById('oscpv2-fab-b2b')) return;
            if (!document.body) {
                setTimeout(tryInsertButton, 500);
                return;
            }
            createFloatingButton();
        };

        setTimeout(tryInsertButton, 1500);
        // Vue/Odoo може перерендерювати — періодично перевіряємо
        setInterval(() => {
            if (!document.getElementById('oscpv2-fab-b2b')) tryInsertButton();
        }, 3000);
    }

    function createFloatingButton() {
        const btn = document.createElement('button');
        btn.type = 'button';  // ВАЖЛИВО: без цього всередині форми Odoo буде submit і помилка
        btn.id = 'oscpv2-fab-b2b';
        btn.title = 'Пошук полісів ОСЦПВ для юр. осіб (B2B)';
        btn.innerHTML = '<span class="oscpv2-fab-b2b-ico">🛡️</span><span>Пошук ОСЦПВ <small style="opacity:0.85;font-weight:500">B2B</small></span>';
        // Позиція ВИЩЕ за B2C (B2C сидить bottom:24, ми ставимо bottom:88 щоб не накладались)
        btn.style.cssText = `
            position: fixed; bottom: 88px; right: 24px;
            z-index: 2147483646;
            background: linear-gradient(135deg, #8c6587, #714b67);
            color: #fff;
            border: none; border-radius: 999px;
            padding: 14px 22px;
            font-size: 14px; font-weight: 600;
            cursor: pointer;
            box-shadow: 0 8px 24px rgba(113, 75, 103, 0.35), 0 2px 6px rgba(113, 75, 103, 0.2);
            display: flex; align-items: center; gap: 8px;
            transition: transform 0.15s, box-shadow 0.15s;
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, "Segoe UI", Arial, sans-serif;
        `;
        btn.onmouseenter = () => {
            btn.style.transform = 'translateY(-2px)';
            btn.style.boxShadow = '0 12px 32px rgba(113, 75, 103, 0.4), 0 2px 6px rgba(113, 75, 103, 0.25)';
        };
        btn.onmouseleave = () => {
            btn.style.transform = '';
            btn.style.boxShadow = '0 8px 24px rgba(113, 75, 103, 0.35), 0 2px 6px rgba(113, 75, 103, 0.2)';
        };
        btn.onclick = openModal;
        document.body.appendChild(btn);

        // Стиль для іконки в FAB
        if (!document.getElementById('oscpv2-fab-b2b-style')) {
            const s = document.createElement('style');
            s.id = 'oscpv2-fab-b2b-style';
            s.textContent = `
                #oscpv2-fab-b2b .oscpv2-fab-b2b-ico {
                    width: 22px; height: 22px;
                    display: inline-flex; align-items: center; justify-content: center;
                    background: rgba(255,255,255,0.25);
                    border-radius: 50%; font-size: 14px;
                }
            `;
            document.head.appendChild(s);
        }
        console.log('[OSCPV B2B] FAB додано в Odoo');
    }

    let modalEl = null;
    let results = [];
    let statsFound = 0;
    let statsEmpty = 0;

    function openModal() {
        if (modalEl) {
            modalEl.style.display = 'flex';
            return;
        }
        modalEl = document.createElement('div');
        modalEl.id = 'oscpv2-modal';
        modalEl.innerHTML = `
            <div class="oscpv2-overlay"></div>
            <div class="oscpv2-dialog">

                <header class="oscpv2-header">
                    <div class="oscpv2-h-icon">🛡️</div>
                    <div class="oscpv2-h-title-wrap">
                        <div class="oscpv2-h-title">
                            Пошук полісів ОСЦПВ <span class="oscpv2-badge-b2b">B2B</span>
                        </div>
                        <div class="oscpv2-subtitle">Перевірка наявності страхових полісів за ЄДРПОУ</div>
                    </div>
                    <button type="button" class="oscpv2-close" aria-label="Закрити">×</button>
                </header>

                <div class="oscpv2-body">

                    <!-- LEFT — INPUT + PROGRESS -->
                    <div class="oscpv2-left">
                        <section class="oscpv2-card">
                            <div class="oscpv2-card-header">
                                <div class="oscpv2-card-title">📋 Дані для пошуку</div>
                            </div>

                            <div class="oscpv2-textarea-wrap">
                                <textarea class="oscpv2-field" id="oscpv2-ipns"
                                    placeholder="32145678&#10;14360570&#10;ЄДРПОУ по одному в рядку..."></textarea>
                                <span class="oscpv2-count-badge"><strong id="oscpv2-counter">0</strong> ЄДРПОУ</span>
                            </div>

                            <div class="oscpv2-grid-2">
                                <div class="oscpv2-num-field">
                                    <label>⏱ Очікування обробки</label>
                                    <input type="number" id="oscpv2-delay-run" value="${CONFIG.DELAY_AFTER_RUN}" min="1000" step="500">
                                    <span class="oscpv2-unit">мс</span>
                                </div>
                                <div class="oscpv2-num-field">
                                    <label>⏸ Пауза між ЄДРПОУ</label>
                                    <input type="number" id="oscpv2-delay-ipn" value="${CONFIG.DELAY_BETWEEN_IPN}" min="0" step="500">
                                    <span class="oscpv2-unit">мс</span>
                                </div>
                            </div>
                        </section>

                        <section class="oscpv2-card" id="oscpv2-progress-card" style="display:none">
                            <div class="oscpv2-card-header" style="margin-bottom:10px">
                                <div class="oscpv2-card-title">🔄 Прогрес</div>
                                <span class="oscpv2-progress-state" id="oscpv2-progress-state">У ПРОЦЕСІ</span>
                            </div>
                            <div class="oscpv2-progress-top">
                                <span class="oscpv2-progress-label" id="oscpv2-stage">Очікування...</span>
                                <span class="oscpv2-progress-sub" id="oscpv2-progress-text">0 / 0</span>
                            </div>
                            <div class="oscpv2-progress-bar">
                                <div class="oscpv2-progress-fill" id="oscpv2-fill"></div>
                            </div>
                            <div class="oscpv2-progress-meta">
                                <span>Знайдено: <strong id="oscpv2-stat-found">0</strong> полісів · <strong id="oscpv2-stat-tz">0</strong> ТЗ</span>
                                <span id="oscpv2-stat-empty-wrap">Без полісу: <strong id="oscpv2-stat-empty">0</strong></span>
                            </div>
                        </section>
                    </div>

                    <!-- RIGHT — RESULTS -->
                    <section class="oscpv2-results-card">
                        <div class="oscpv2-results-header">
                            <div class="oscpv2-results-top">
                                <div class="oscpv2-results-summary">
                                    <span class="oscpv2-results-num" id="oscpv2-results-num">0</span>
                                    <span class="oscpv2-results-label" id="oscpv2-results-label">полісів</span>
                                </div>
                            </div>
                            <div class="oscpv2-tabs-wrap">
                                <div class="oscpv2-tabs" id="oscpv2-tabs" role="tablist">
                                    ${VEHICLE_GROUPS.map((g, i) => `
                                        <button type="button" class="oscpv2-tab ${i === 0 ? 'active' : ''}" data-tab="${g.id}">
                                            ${g.emoji ? g.emoji + ' ' : ''}${g.label}
                                            <span class="oscpv2-tab-count" data-tab-count="${g.id}">0</span>
                                        </button>
                                    `).join('')}
                                </div>
                            </div>
                        </div>

                        <div class="oscpv2-results-body" id="oscpv2-results-area">
                            <div class="oscpv2-empty-state">
                                <div class="oscpv2-empty-ico">📋</div>
                                <div class="oscpv2-empty-txt">Введіть ЄДРПОУ і натисніть «Старт пошуку»</div>
                            </div>
                        </div>
                    </section>

                </div>

                <!-- LOG (схований за замовчуванням) -->
                <div class="oscpv2-log-wrap" id="oscpv2-log-card" style="display:none">
                    <div class="oscpv2-log-content" id="oscpv2-log"></div>
                </div>

                <footer class="oscpv2-footer">
                    <div class="oscpv2-footer-status">
                        <span class="oscpv2-status-dot" id="oscpv2-status-dot"></span>
                        <span id="oscpv2-info">Готовий до пошуку</span>
                    </div>
                    <button type="button" class="oscpv2-btn" id="oscpv2-toggle-log" title="Показати/сховати лог">
                        📜 Лог
                    </button>
                    <button type="button" class="oscpv2-btn" id="oscpv2-export" disabled>
                        📥 Excel
                    </button>
                    <button type="button" class="oscpv2-btn oscpv2-btn-primary" id="oscpv2-start">
                        ▶ Старт пошуку
                    </button>
                </footer>

            </div>
        `;
        injectStyles();
        document.body.appendChild(modalEl);

        // Прив'язка подій
        modalEl.querySelector('.oscpv2-close').onclick = closeModal;
        modalEl.querySelector('.oscpv2-overlay').onclick = closeModal;
        modalEl.querySelector('#oscpv2-start').onclick = startBatch;
        modalEl.querySelector('#oscpv2-export').onclick = exportExcel;
        modalEl.querySelector('#oscpv2-toggle-log').onclick = toggleLog;

        // Табси - перемикання
        modalEl.querySelectorAll('.oscpv2-tab').forEach(tab => {
            tab.onclick = () => switchTab(tab.dataset.tab);
        });

        // Лічильник ЄДРПОУ в textarea
        const ta = modalEl.querySelector('#oscpv2-ipns');
        ta.addEventListener('input', () => {
            const n = ta.value.split('\n').map(s => s.trim()).filter(Boolean).length;
            modalEl.querySelector('#oscpv2-counter').textContent = n;
        });

        document.addEventListener('keydown', e => {
            if (e.key === 'Escape' && modalEl && modalEl.style.display !== 'none') closeModal();
        });
    }

    let activeTab = 'all';
    function switchTab(tabId) {
        activeTab = tabId;
        modalEl.querySelectorAll('.oscpv2-tab').forEach(t => {
            t.classList.toggle('active', t.dataset.tab === tabId);
        });
        // Фільтруємо групи компаній: показуємо тільки ті де є рядки потрібного типу
        modalEl.querySelectorAll('.oscpv2-company-group').forEach(grp => {
            const rows = grp.querySelectorAll('tr[data-tab]');
            let visibleInGroup = 0;
            rows.forEach(row => {
                const matches = tabId === 'all' || row.dataset.tab === tabId;
                row.style.display = matches ? '' : 'none';
                if (matches) visibleInGroup++;
            });
            grp.style.display = visibleInGroup > 0 ? '' : 'none';
        });
    }

    function toggleLog() {
        const card = document.getElementById('oscpv2-log-card');
        const btn = document.getElementById('oscpv2-toggle-log');
        if (!card || !btn) return;
        const isVisible = card.style.display !== 'none';
        card.style.display = isVisible ? 'none' : 'block';
        btn.classList.toggle('oscpv2-btn-active', !isVisible);
    }

    function closeModal() {
        if (modalEl) modalEl.style.display = 'none';
    }



    function injectStyles() {
        if (document.getElementById('oscpv2-styles-b2b')) return;
        const s = document.createElement('style');
        s.id = 'oscpv2-styles-b2b';
        s.textContent = `
            @keyframes oscpv2-fadeIn { from { opacity: 0 } to { opacity: 1 } }
            @keyframes oscpv2-slideUp { from { transform: translateY(20px); opacity: 0 } to { transform: translateY(0); opacity: 1 } }
            @keyframes oscpv2-pulse { 0%, 100% { opacity: 1 } 50% { opacity: 0.4 } }
            @keyframes oscpv2-spin { to { transform: rotate(360deg); } }

            #oscpv2-modal {
                position: fixed; inset: 0; z-index: 2147483647;
                display: flex; align-items: flex-start; justify-content: center;
                padding: 36px 24px;
                font-family: 'Inter', -apple-system, BlinkMacSystemFont, "Segoe UI", Arial, sans-serif;
                color: #2a2530; font-size: 13px;
                animation: oscpv2-fadeIn 0.2s ease;
                overflow-y: auto;
            }
            #oscpv2-modal * { box-sizing: border-box; }
            #oscpv2-modal .oscpv2-overlay {
                position: fixed; inset: 0; z-index: 0;
                background: rgba(40, 30, 50, 0.5); backdrop-filter: blur(2px);
            }
            #oscpv2-modal .oscpv2-dialog {
                position: relative; z-index: 1;
                background: #fbf8f4;
                border-radius: 16px; width: 100%; max-width: 1180px;
                display: flex; flex-direction: column; overflow: hidden;
                box-shadow: 0 20px 60px rgba(40, 30, 50, 0.18);
                animation: oscpv2-slideUp 0.25s ease;
            }

            /* HEADER */
            #oscpv2-modal .oscpv2-header {
                display: flex; align-items: center; gap: 14px;
                padding: 18px 22px;
                background: #ffffff;
                border-bottom: 1px solid #ebe4dc;
            }
            #oscpv2-modal .oscpv2-h-icon {
                width: 44px; height: 44px;
                background: #f2ecf2; color: #714b67;
                border-radius: 12px;
                display: flex; align-items: center; justify-content: center;
                font-size: 22px;
                flex-shrink: 0;
            }
            #oscpv2-modal .oscpv2-h-title-wrap { flex: 1; min-width: 0; }
            #oscpv2-modal .oscpv2-h-title {
                display: flex; align-items: center; gap: 10px;
                font-size: 18px; font-weight: 700; color: #2a2530;
                letter-spacing: -0.01em;
            }
            #oscpv2-modal .oscpv2-subtitle {
                font-size: 13px; color: #8a8189;
                margin-top: 2px;
            }
            #oscpv2-modal .oscpv2-badge-b2b {
                font-size: 11px; font-weight: 700;
                padding: 3px 8px; border-radius: 999px;
                background: #e3edf6; color: #2c5e8f;
                letter-spacing: 0.04em;
            }
            #oscpv2-modal .oscpv2-close {
                background: none; border: none; cursor: pointer;
                color: #8a8189; font-size: 22px;
                width: 32px; height: 32px; border-radius: 8px;
                display: flex; align-items: center; justify-content: center;
                transition: background 0.15s;
                padding: 0; line-height: 1;
            }
            #oscpv2-modal .oscpv2-close:hover { background: #f2ecf2; color: #714b67; }

            /* BODY — split */
            #oscpv2-modal .oscpv2-body {
                display: grid;
                grid-template-columns: minmax(360px, 420px) 1fr;
                gap: 16px;
                padding: 16px;
                background: #fbf8f4;
            }
            #oscpv2-modal .oscpv2-left { display: flex; flex-direction: column; }

            /* CARDS */
            #oscpv2-modal .oscpv2-card {
                background: #ffffff;
                border: 1px solid #ebe4dc;
                border-radius: 14px;
                padding: 16px 18px;
                box-shadow: 0 1px 2px rgba(40, 30, 50, 0.04);
            }
            #oscpv2-modal .oscpv2-card + .oscpv2-card { margin-top: 14px; }
            #oscpv2-modal .oscpv2-card-header {
                display: flex; align-items: center; justify-content: space-between;
                margin-bottom: 14px;
            }
            #oscpv2-modal .oscpv2-card-title {
                font-size: 11px; font-weight: 700;
                color: #a89e95; letter-spacing: 0.08em;
                text-transform: uppercase;
                display: flex; align-items: center; gap: 8px;
            }

            /* TEXTAREA */
            #oscpv2-modal .oscpv2-textarea-wrap { position: relative; }
            #oscpv2-modal .oscpv2-field {
                width: 100%; min-height: 130px;
                resize: vertical;
                background: #faf7f3;
                border: 1px solid #e8e2dc;
                border-radius: 10px;
                padding: 12px 14px;
                font-family: 'JetBrains Mono', 'SF Mono', Menlo, monospace;
                font-size: 13px; line-height: 1.6;
                color: #2a2530;
                outline: none;
                transition: border-color 0.15s, background 0.15s;
            }
            #oscpv2-modal .oscpv2-field::placeholder { color: #b3aaa8; }
            #oscpv2-modal .oscpv2-field:focus { border-color: #714b67; background: #fff; }
            #oscpv2-modal .oscpv2-count-badge {
                position: absolute; right: 10px; bottom: 14px;
                font-size: 11px; color: #8a8189;
                background: #fff; padding: 2px 8px; border-radius: 999px;
                border: 1px solid #e8e2dc;
                font-weight: 500;
            }

            /* NUMBER FIELDS */
            #oscpv2-modal .oscpv2-grid-2 {
                display: grid;
                grid-template-columns: 1fr 1fr;
                gap: 10px;
                margin-top: 12px;
            }
            #oscpv2-modal .oscpv2-num-field {
                background: #faf7f3;
                border: 1px solid #e8e2dc;
                border-radius: 10px;
                padding: 8px 12px;
                position: relative;
                transition: border-color 0.15s;
            }
            #oscpv2-modal .oscpv2-num-field:focus-within { border-color: #714b67; background: #fff; }
            #oscpv2-modal .oscpv2-num-field label {
                display: block;
                font-size: 11px; color: #8a8189;
                font-weight: 500;
                margin-bottom: 2px;
            }
            #oscpv2-modal .oscpv2-num-field input {
                width: 100%; border: none; background: transparent;
                font-family: inherit; font-size: 16px; font-weight: 600;
                color: #2a2530; outline: none;
                padding: 0;
            }
            #oscpv2-modal .oscpv2-num-field .oscpv2-unit {
                position: absolute; right: 12px; bottom: 10px;
                font-size: 11px; color: #b3aaa8;
                text-transform: uppercase; letter-spacing: 0.06em;
            }

            /* PROGRESS */
            #oscpv2-modal .oscpv2-progress-state {
                font-size: 11px; font-weight: 600; color: #714b67;
                background: #f2ecf2;
                padding: 2px 8px; border-radius: 999px;
            }
            #oscpv2-modal .oscpv2-progress-top {
                display: flex; justify-content: space-between; align-items: baseline;
                margin-bottom: 10px;
            }
            #oscpv2-modal .oscpv2-progress-label {
                font-size: 13px; font-weight: 600; color: #2a2530;
            }
            #oscpv2-modal .oscpv2-progress-sub { font-size: 12px; color: #8a8189; }
            #oscpv2-modal .oscpv2-progress-bar {
                height: 8px; background: #faf7f3;
                border-radius: 999px; overflow: hidden;
                border: 1px solid #e8e2dc;
            }
            #oscpv2-modal .oscpv2-progress-fill {
                height: 100%; width: 0;
                background: linear-gradient(90deg, #714b67, #8c6587);
                border-radius: 999px;
                transition: width 0.4s;
            }
            #oscpv2-modal .oscpv2-progress-meta {
                display: flex; justify-content: space-between;
                margin-top: 8px;
                font-size: 11px; color: #8a8189;
            }
            #oscpv2-modal .oscpv2-progress-meta strong { color: #2a2530; font-weight: 600; }

            /* RESULTS CARD */
            #oscpv2-modal .oscpv2-results-card {
                background: #ffffff;
                border: 1px solid #ebe4dc;
                border-radius: 14px;
                box-shadow: 0 1px 2px rgba(40, 30, 50, 0.04);
                display: flex; flex-direction: column;
                overflow: hidden;
                height: 600px;     /* фіксована висота щоб body міг скролитись */
                max-height: 70vh;  /* не вище за viewport */
            }
            #oscpv2-modal .oscpv2-results-header { padding: 16px 18px 0; }
            #oscpv2-modal .oscpv2-results-top {
                display: flex; align-items: center; justify-content: space-between;
                margin-bottom: 14px;
            }
            #oscpv2-modal .oscpv2-results-summary {
                display: flex; align-items: baseline; gap: 8px;
            }
            #oscpv2-modal .oscpv2-results-num {
                font-size: 22px; font-weight: 700; color: #2a2530;
                letter-spacing: -0.02em;
            }
            #oscpv2-modal .oscpv2-results-label { font-size: 13px; color: #8a8189; }

            /* TABS */
            #oscpv2-modal .oscpv2-tabs-wrap {
                position: relative;
                margin: 0 -2px;
            }
            #oscpv2-modal .oscpv2-tabs-wrap::after {
                content: '';
                position: absolute;
                top: 0; bottom: 0; right: 0;
                width: 24px;
                background: linear-gradient(to right, transparent, #ffffff 70%);
                pointer-events: none;
                opacity: 0.85;
            }
            #oscpv2-modal .oscpv2-tabs {
                display: flex; gap: 4px;
                border-bottom: 1px solid #ebe4dc;
                overflow-x: auto;
                overflow-y: hidden;
                scroll-behavior: smooth;
                -webkit-overflow-scrolling: touch;
                scrollbar-width: thin;
                scrollbar-color: #d4ccc4 transparent;
                padding-bottom: 2px;
            }
            #oscpv2-modal .oscpv2-tabs::-webkit-scrollbar {
                height: 6px;
            }
            #oscpv2-modal .oscpv2-tabs::-webkit-scrollbar-track {
                background: transparent;
            }
            #oscpv2-modal .oscpv2-tabs::-webkit-scrollbar-thumb {
                background: #d4ccc4;
                border-radius: 3px;
            }
            #oscpv2-modal .oscpv2-tabs::-webkit-scrollbar-thumb:hover {
                background: #b3aaa8;
            }
            #oscpv2-modal .oscpv2-tab {
                background: none; border: none; cursor: pointer;
                padding: 10px 14px;
                font-family: inherit; font-size: 13px; font-weight: 500;
                color: #8a8189;
                border-bottom: 2px solid transparent;
                margin-bottom: -1px;
                display: flex; align-items: center; gap: 7px;
                white-space: nowrap;
                transition: color 0.15s, border-color 0.15s;
            }
            #oscpv2-modal .oscpv2-tab:hover { color: #2a2530; }
            #oscpv2-modal .oscpv2-tab.active {
                color: #714b67;
                border-bottom-color: #714b67;
                font-weight: 600;
            }
            #oscpv2-modal .oscpv2-tab-count {
                font-size: 11px; padding: 1px 7px;
                background: #faf7f3; border-radius: 999px;
                color: #8a8189; font-weight: 600;
                border: 1px solid #e8e2dc;
            }
            #oscpv2-modal .oscpv2-tab.active .oscpv2-tab-count {
                background: #f2ecf2;
                color: #714b67;
                border-color: #e0d2e0;
            }

            /* RESULTS BODY */
            #oscpv2-modal .oscpv2-results-body {
                flex: 1 1 0;
                min-height: 0;     /* критично для flex + overflow */
                overflow-y: auto;
                padding: 4px 0;
            }
            #oscpv2-modal .oscpv2-results-body::-webkit-scrollbar {
                width: 10px;
            }
            #oscpv2-modal .oscpv2-results-body::-webkit-scrollbar-track {
                background: #faf7f3;
            }
            #oscpv2-modal .oscpv2-results-body::-webkit-scrollbar-thumb {
                background: #d4ccc4; border-radius: 5px;
            }
            #oscpv2-modal .oscpv2-results-body::-webkit-scrollbar-thumb:hover {
                background: #b3aaa8;
            }
            #oscpv2-modal .oscpv2-company-group + .oscpv2-company-group {
                border-top: 1px solid #f0eae3;
            }
            #oscpv2-modal .oscpv2-company-row {
                display: flex; align-items: center; gap: 12px;
                padding: 12px 18px;
                background: #fbf8f4;
            }
            #oscpv2-modal .oscpv2-company-icon {
                width: 34px; height: 34px;
                background: #f2ecf2;
                border-radius: 9px;
                display: flex; align-items: center; justify-content: center;
                color: #714b67;
                font-weight: 700; font-size: 13px;
                flex-shrink: 0;
            }
            #oscpv2-modal .oscpv2-company-name {
                font-size: 14px; font-weight: 600; color: #2a2530;
            }
            #oscpv2-modal .oscpv2-company-meta {
                font-size: 12px; color: #8a8189;
                font-family: 'JetBrains Mono', monospace;
            }
            #oscpv2-modal .oscpv2-company-stats {
                margin-left: auto;
                display: flex; gap: 6px;
            }
            #oscpv2-modal .oscpv2-stat-chip {
                font-size: 11px; font-weight: 600;
                padding: 3px 9px; border-radius: 999px;
                background: #faf7f3;
                border: 1px solid #e8e2dc;
                color: #8a8189;
            }
            #oscpv2-modal .oscpv2-stat-chip strong { color: #2a2530; }

            /* POLICIES TABLE */
            #oscpv2-modal table.oscpv2-policies {
                width: 100%; border-collapse: collapse;
                font-size: 13px;
            }
            #oscpv2-modal table.oscpv2-policies thead th {
                text-align: left;
                font-size: 10px; font-weight: 700;
                color: #a89e95;
                text-transform: uppercase; letter-spacing: 0.08em;
                padding: 8px 12px;
                background: #fff;
                border-bottom: 1px solid #ebe4dc;
            }
            #oscpv2-modal table.oscpv2-policies tbody td {
                padding: 11px 12px;
                border-bottom: 1px solid #f0eae3;
                vertical-align: middle;
                color: #2a2530;
            }
            #oscpv2-modal table.oscpv2-policies tbody tr:hover td { background: #faf7f3; }
            #oscpv2-modal .oscpv2-policy-no {
                font-family: 'JetBrains Mono', monospace;
                font-size: 12px; color: #2a2530; font-weight: 600;
            }
            #oscpv2-modal .oscpv2-car-cell {
                display: flex; flex-direction: column; gap: 2px; min-width: 0;
            }
            #oscpv2-modal .oscpv2-car-brand { font-weight: 500; color: #2a2530; }
            #oscpv2-modal .oscpv2-car-plate {
                font-family: 'JetBrains Mono', monospace; font-size: 11px;
                color: #8a8189; letter-spacing: 0.04em;
            }

            /* TYPE PILLS */
            #oscpv2-modal .oscpv2-type-pill {
                display: inline-flex; align-items: center; gap: 5px;
                font-size: 11px; font-weight: 600;
                padding: 3px 8px; border-radius: 999px;
                white-space: nowrap;
            }
            #oscpv2-modal .oscpv2-type-truck   { background: #fff0e0; color: #a4632a; }
            #oscpv2-modal .oscpv2-type-agro    { background: #e5f3e3; color: #3f7a3a; }
            #oscpv2-modal .oscpv2-type-car     { background: #ffe5ec; color: #a83a64; }
            #oscpv2-modal .oscpv2-type-bus     { background: #e0f0ff; color: #2c5e8f; }
            #oscpv2-modal .oscpv2-type-moto    { background: #fff7d6; color: #876900; }
            #oscpv2-modal .oscpv2-type-trailer { background: #e6e6f5; color: #585a93; }
            #oscpv2-modal .oscpv2-type-other   { background: #ebebeb; color: #555; }

            #oscpv2-modal .oscpv2-insurer-cell {
                display: flex; flex-direction: column; gap: 2px; min-width: 0;
            }
            #oscpv2-modal .oscpv2-insurer-name {
                font-size: 13px; color: #2a2530; font-weight: 500; line-height: 1.2;
            }
            #oscpv2-modal .oscpv2-insurer-year {
                font-family: 'JetBrains Mono', monospace; font-size: 11px;
                color: #8a8189; letter-spacing: 0.04em;
            }

            /* LOSS PILL */
            #oscpv2-modal .oscpv2-loss-pill {
                display: inline-flex; align-items: center; gap: 5px;
                font-size: 11px; font-weight: 600;
                padding: 3px 9px; border-radius: 999px;
                white-space: nowrap;
                font-variant-numeric: tabular-nums;
            }
            #oscpv2-modal .oscpv2-loss-none { background: #eaf5ec; color: #3f7a3a; }
            #oscpv2-modal .oscpv2-loss-low  { background: #fff4d6; color: #8a6500; }
            #oscpv2-modal .oscpv2-loss-high { background: #fde2e2; color: #b03030; cursor: help; }
            #oscpv2-modal .oscpv2-loss-dot { width: 6px; height: 6px; border-radius: 50%; background: currentColor; opacity: 0.7; }

            /* EMPTY STATE */
            #oscpv2-modal .oscpv2-empty-state {
                display: flex; flex-direction: column; align-items: center; justify-content: center;
                padding: 60px 20px;
                color: #b3aaa8;
                text-align: center;
            }
            #oscpv2-modal .oscpv2-empty-ico {
                width: 56px; height: 56px;
                background: #faf7f3; border-radius: 14px;
                display: flex; align-items: center; justify-content: center;
                font-size: 28px;
                margin-bottom: 14px;
            }
            #oscpv2-modal .oscpv2-empty-txt { font-size: 14px; }

            /* LOG */
            #oscpv2-modal .oscpv2-log-wrap {
                background: #fbf8f4;
                border-top: 1px solid #ebe4dc;
                padding: 14px 22px;
            }
            #oscpv2-modal .oscpv2-log-content {
                background: #2a2530; color: #cbd5e1;
                border-radius: 10px;
                padding: 12px;
                font-family: 'JetBrains Mono', monospace;
                font-size: 12px;
                max-height: 180px; overflow-y: auto;
                white-space: pre-wrap;
            }
            #oscpv2-modal .oscpv2-log-content .ok { color: #86efac; }
            #oscpv2-modal .oscpv2-log-content .err { color: #fca5a5; }
            #oscpv2-modal .oscpv2-log-content .info { color: #93c5fd; }
            #oscpv2-modal .oscpv2-log-content .dim { color: #8a8189; }

            /* FOOTER */
            #oscpv2-modal .oscpv2-footer {
                display: flex; align-items: center; gap: 8px;
                padding: 14px 22px;
                background: #fff;
                border-top: 1px solid #ebe4dc;
            }
            #oscpv2-modal .oscpv2-footer-status {
                flex: 1;
                font-size: 13px; color: #8a8189;
                display: flex; align-items: center; gap: 8px;
            }
            #oscpv2-modal .oscpv2-status-dot {
                width: 8px; height: 8px; border-radius: 50%;
                background: #b3aaa8;
                flex-shrink: 0;
            }
            #oscpv2-modal .oscpv2-status-dot.active {
                background: #714b67;
                box-shadow: 0 0 0 4px #f2ecf2;
                animation: oscpv2-pulse 1.8s ease-in-out infinite;
            }
            #oscpv2-modal .oscpv2-status-dot.success {
                background: #3f7a3a;
            }
            #oscpv2-modal .oscpv2-btn {
                border: 1px solid #ebe4dc;
                background: #fff;
                color: #2a2530;
                font-family: inherit;
                font-size: 13px; font-weight: 500;
                padding: 8px 14px;
                border-radius: 9px;
                cursor: pointer;
                display: inline-flex; align-items: center; gap: 6px;
                transition: all 0.15s;
            }
            #oscpv2-modal .oscpv2-btn:hover { border-color: #c9bfb8; background: #faf7f3; }
            #oscpv2-modal .oscpv2-btn:disabled { opacity: 0.5; cursor: not-allowed; }
            #oscpv2-modal .oscpv2-btn-primary {
                background: #714b67;
                border-color: #714b67;
                color: #fff;
                font-weight: 600;
                padding: 8px 18px;
            }
            #oscpv2-modal .oscpv2-btn-primary:hover { background: #5d3d56; border-color: #5d3d56; }
            #oscpv2-modal .oscpv2-btn-primary:disabled { background: #ccc; border-color: #ccc; }
            #oscpv2-modal .oscpv2-btn.oscpv2-btn-active {
                background: #f2ecf2; color: #714b67; border-color: #e0d2e0;
            }

            /* RESPONSIVE */
            @media (max-width: 920px) {
                #oscpv2-modal .oscpv2-body { grid-template-columns: 1fr; }
                #oscpv2-modal .oscpv2-results-card { height: 480px; }
            }
        `;
        document.head.appendChild(s);
    }

    function log(msg, type='') {
        const l = document.getElementById('oscpv2-log');
        if (!l) return;
        const t = new Date().toLocaleTimeString();
        const div = document.createElement('div');
        div.className = type;
        div.textContent = `[${t}] ${msg}`;
        l.appendChild(div);
        l.scrollTop = l.scrollHeight;
    }

    function sleep(ms) { return new Promise(r => setTimeout(r, ms)); }

    async function startBatch() {
        const ipns = document.getElementById('oscpv2-ipns').value
            .split('\n').map(s => s.trim()).filter(Boolean);
        if (!ipns.length) { alert('Введіть хоча б один ІПН'); return; }

        const delayRun = parseInt(document.getElementById('oscpv2-delay-run').value) || CONFIG.DELAY_AFTER_RUN;
        const delayIpn = parseInt(document.getElementById('oscpv2-delay-ipn').value) || CONFIG.DELAY_BETWEEN_IPN;

        // Готуємо UI для обробки
        document.getElementById('oscpv2-start').disabled = true;
        document.getElementById('oscpv2-export').disabled = true;
        document.getElementById('oscpv2-progress-card').style.display = 'block';
        document.getElementById('oscpv2-info').textContent = 'Йде обробка...';

        // Скидаємо лічильники
        results = [];
        statsFound = 0;
        statsEmpty = 0;

        document.getElementById('oscpv2-stat-found').textContent = '0';
        document.getElementById('oscpv2-stat-empty').textContent = '0';
        document.getElementById('oscpv2-fill').style.width = '0%';
        document.getElementById('oscpv2-progress-text').textContent = `0 / ${ipns.length}`;

        // Готуємо результати - очищуємо область, повертаємо empty-state
        const resArea = document.getElementById('oscpv2-results-area');
        resArea.innerHTML = `
            <div class="oscpv2-empty-state">
                <div class="oscpv2-empty-ico">⏳</div>
                <div class="oscpv2-empty-txt">Обробка запитів...</div>
            </div>
        `;
        // Скидаємо лічильники у заголовку результатів
        const numEl = document.getElementById('oscpv2-results-num');
        const labelEl = document.getElementById('oscpv2-results-label');
        if (numEl) numEl.textContent = '0';
        if (labelEl) labelEl.textContent = 'полісів';
        // Скидаємо лічильники у табах
        for (const g of VEHICLE_GROUPS) {
            const el = modalEl && modalEl.querySelector(`[data-tab-count="${g.id}"]`);
            if (el) el.textContent = '0';
        }
        // Активуємо вкладку "Всі"
        switchTab('all');

        // Скинути стан спінера у "Обробка..."
        const stage = document.getElementById('oscpv2-stage');
        if (stage) stage.textContent = 'Обробка...';

        const dot = document.getElementById('oscpv2-status-dot');
        if (dot) { dot.classList.remove('success'); dot.classList.add('active'); }

        const progressState = document.getElementById('oscpv2-progress-state');
        if (progressState) {
            progressState.textContent = 'У ПРОЦЕСІ';
            progressState.style.background = '';
            progressState.style.color = '';
        }

        log(`Старт обробки: ${ipns.length} ІПН`, 'info');
        log(`Відкриваю dict.universalna.com у фоновій вкладці...`, 'dim');

        const sessionId = 'oscpv_' + Date.now();
        GM_setValue('oscpvbb_request_' + sessionId, JSON.stringify({
            ipns, delayRun, delayIpn,
            time: Date.now()
        }));

        // Відкриваємо dict як popup-вікно щоб не красти фокус з Odoo
        const dictFeatures = [
            'popup=yes',
            'width=500',
            'height=400',
            'left=' + (screen.width - 100),
            'top=' + (screen.height - 100),
            'menubar=no', 'toolbar=no', 'location=no', 'status=no'
        ].join(',');
        const win = window.open(CONFIG.TABLE_URL + '#oscpvbb_session=' + sessionId, '_blank', dictFeatures);
        if (!win) {
            log('ПОМИЛКА: спливаючі вікна заблоковані. Дозвольте їх для odoo.icu.int', 'err');
            document.getElementById('oscpv2-start').disabled = false;
            document.getElementById('oscpv2-info').textContent = 'Помилка: спливаючі вікна заблоковані';
            return;
        }

        // Повертаємо фокус на нашу вкладку Odoo
        try {
            win.blur();
            window.focus();
            let attempts = 0;
            const focusInt = setInterval(() => {
                try { window.focus(); } catch(e) {}
                if (++attempts > 10) clearInterval(focusInt);
            }, 100);
        } catch(e) {}

        const progressKey = 'oscpvbb_progress_' + sessionId;
        const resultKey = 'oscpvbb_result_' + sessionId;

        GM_addValueChangeListener(progressKey, (name, oldV, newV) => {
            if (!newV) return;
            try {
                const data = JSON.parse(newV);
                handleProgressUpdate(data, ipns.length);
            } catch(e) {}
        });

        GM_addValueChangeListener(resultKey, (name, oldV, newV) => {
            if (!newV) return;
            try {
                const data = JSON.parse(newV);
                finishBatch(data);
                GM_deleteValue('oscpvbb_request_' + sessionId);
                GM_deleteValue(progressKey);
                GM_deleteValue(resultKey);
            } catch(e) {}
        });
    }

    function handleProgressUpdate(data, total) {
        if (data.log) log(data.log, data.logType || '');

        if (data.progress !== undefined) {
            const pct = (data.progress / total) * 100;
            document.getElementById('oscpv2-fill').style.width = pct + '%';
            document.getElementById('oscpv2-progress-text').textContent = `${data.progress} / ${total}`;

            // Оновлюємо текст у стадії
            const stage = document.getElementById('oscpv2-stage');
            if (stage && data.progress < total) {
                const dot = document.getElementById('oscpv2-status-dot');
                if (dot) dot.classList.add('active');
                stage.textContent = `Обробка ${data.progress + 1} з ${total}...`;
            }
        }

        if (data.newResults && data.newResults.length) {
            // Для B2B - ipn це насправді ЄДРПОУ
            const edrpou = data.ipn || (data.newResults[0] && data.newResults[0].ipn);

            data.newResults.forEach(r => {
                const rowIdx = results.length;
                results.push(r);

                if (r._notFound) {
                    statsEmpty++;
                    appendNotFoundRow(r, rowIdx);
                } else {
                    statsFound++;
                    appendPolicyRow(r, rowIdx);
                }
            });

            updateSummary();
            // Перезастосовуємо активний таб (для нових рядків)
            switchTab(activeTab);
        }
    }

    /**
     * Додає рядок результату до таблиці потрібної компанії (групи по ЄДРПОУ).
     * Створює групу якщо її ще немає.
     */
    function appendPolicyRow(r, rowIdx) {
        const edrpou = r.ipn; // у B2B полі ipn міститься ЄДРПОУ
        const group = ensureCompanyGroup(edrpou, r);

        const tbody = group.querySelector('tbody');
        const tr = document.createElement('tr');
        tr.dataset.rowIdx = rowIdx;
        const groupId = getVehicleGroup(r.vehicle_type);
        tr.dataset.tab = groupId;

        // Авто: марка/модель + номер
        const brand = r.vehicle_brand || '';
        const title = r.vehicle_title || '';
        const brandModel = [brand, title].filter(Boolean).join(' ');

        // Тип ТЗ - pill з відповідним кольором
        const typeMeta = VEHICLE_GROUPS.find(g => g.id === groupId);
        const typeLabel = typeMeta ? (typeMeta.emoji + ' ' + typeMeta.label) :
                          (getVehicleCode(r.vehicle_type) || 'інше');

        // Страховик + рік
        const insurerCell = `
            <div class="oscpv2-insurer-cell">
                <span class="oscpv2-insurer-name">${escapeHtml(r.insurer_name || '')}</span>
                <span class="oscpv2-insurer-year">${escapeHtml(r.start_date || '')}</span>
            </div>
        `;

        // Збитки
        const lossAmount = parseFloat(r.total_loss_amount) || 0;
        const eventsCount = parseInt(r.insured_events_count) || 0;
        const paidAmount = parseFloat(r.paid_loss_amount) || 0;
        const reservedAmount = parseFloat(r.reserved_loss_amount) || 0;
        let lossCell;
        if (lossAmount > 0 || eventsCount > 0) {
            const tooltip = `Подій: ${eventsCount}\nЗаг. сума: ${lossAmount}\nВиплачено: ${paidAmount}\nРезерв: ${reservedAmount}`;
            const lossClass = lossAmount > 30000 ? 'oscpv2-loss-high' : 'oscpv2-loss-low';
            lossCell = `<span class="oscpv2-loss-pill ${lossClass}" title="${escapeHtml(tooltip)}">${formatMoney(lossAmount)} ₴</span>`;
        } else {
            lossCell = `<span class="oscpv2-loss-pill oscpv2-loss-none"><span class="oscpv2-loss-dot"></span>немає</span>`;
        }

        tr.innerHTML = `
            <td><span class="oscpv2-policy-no">${escapeHtml(r.policy_no || '—')}</span></td>
            <td>
                <div class="oscpv2-car-cell">
                    <span class="oscpv2-car-brand">${escapeHtml(brandModel)}</span>
                    ${r.plate_no ? `<span class="oscpv2-car-plate">${escapeHtml(r.plate_no)}</span>` : ''}
                </div>
            </td>
            <td><span class="oscpv2-type-pill oscpv2-type-${groupId}">${escapeHtml(typeLabel)}</span></td>
            <td>${insurerCell}</td>
            <td>${lossCell}</td>
        `;
        tbody.appendChild(tr);

        // Оновлюємо лічильники групи
        const groupData = group._oscpvData;
        groupData.policies++;
        if (!groupData.vehicles.has(r.vin || r.plate_no || `_${rowIdx}`)) {
            groupData.vehicles.add(r.vin || r.plate_no || `_${rowIdx}`);
        }
        const stats = group.querySelector('.oscpv2-company-stats');
        if (stats) {
            stats.innerHTML = `
                <span class="oscpv2-stat-chip"><strong>${groupData.policies}</strong> полісів</span>
                <span class="oscpv2-stat-chip"><strong>${groupData.vehicles.size}</strong> ТЗ</span>
            `;
        }
    }

    function appendNotFoundRow(r, rowIdx) {
        const edrpou = r.ipn;
        const group = ensureCompanyGroup(edrpou, r);
        const tbody = group.querySelector('tbody');
        const tr = document.createElement('tr');
        tr.dataset.rowIdx = rowIdx;
        tr.dataset.tab = 'all'; // показувати тільки в All
        tr.innerHTML = `
            <td colspan="5" style="text-align:center;color:#b3aaa8;font-style:italic;padding:14px">
                Полісів ОСЦПВ не знайдено
            </td>
        `;
        tbody.appendChild(tr);
    }

    /**
     * Знаходить або створює групу-картку для компанії за ЄДРПОУ.
     */
    function ensureCompanyGroup(edrpou, sampleResult) {
        const area = document.getElementById('oscpv2-results-area');
        // Якщо в зоні досі empty-state — прибираємо
        const empty = area.querySelector('.oscpv2-empty-state');
        if (empty) area.innerHTML = '';

        let group = area.querySelector(`.oscpv2-company-group[data-edrpou="${edrpou}"]`);
        if (group) return group;

        // Беремо першу літеру компанії з повного імені (якщо є) або з ЄДРПОУ
        const companyName = (sampleResult && sampleResult.full_name) || `Компанія ${edrpou}`;
        const initial = (companyName.replace(/^(ТОВ|ФГ|ПП|ПрАТ|АТ|ТзОВ|ФОП)[\s"«]*/i, '').trim()[0] || '?').toUpperCase();

        group = document.createElement('div');
        group.className = 'oscpv2-company-group';
        group.dataset.edrpou = edrpou;
        group._oscpvData = { policies: 0, vehicles: new Set() };
        group.innerHTML = `
            <div class="oscpv2-company-row">
                <div class="oscpv2-company-icon">${escapeHtml(initial)}</div>
                <div>
                    <div class="oscpv2-company-name">${escapeHtml(companyName)}</div>
                    <div class="oscpv2-company-meta">ЄДРПОУ ${escapeHtml(edrpou)}</div>
                </div>
                <div class="oscpv2-company-stats">
                    <span class="oscpv2-stat-chip"><strong>0</strong> полісів</span>
                    <span class="oscpv2-stat-chip"><strong>0</strong> ТЗ</span>
                </div>
            </div>
            <table class="oscpv2-policies">
                <thead>
                    <tr>
                        <th style="width:120px">№ полісу</th>
                        <th>Авто</th>
                        <th style="width:120px">Тип</th>
                        <th style="width:170px">Оформлено в</th>
                        <th style="width:120px">Збитковість</th>
                    </tr>
                </thead>
                <tbody></tbody>
            </table>
        `;
        area.appendChild(group);
        return group;
    }

    /**
     * Оновлює великий заголовок "47 полісів", лічильники табів
     * і прогрес-секцію.
     */
    function updateSummary() {
        const totalPolicies = results.filter(r => !r._notFound).length;
        const allVehicles = new Set();
        const tabCounts = {};
        VEHICLE_GROUPS.forEach(g => tabCounts[g.id] = 0);

        for (const r of results) {
            if (r._notFound) continue;
            allVehicles.add(r.vin || r.plate_no || `_${r.policy_no}`);
            tabCounts.all++;
            const g = getVehicleGroup(r.vehicle_type);
            if (tabCounts[g] !== undefined) tabCounts[g]++;
        }

        // Великий лічильник зверху таблиці
        const numEl = document.getElementById('oscpv2-results-num');
        const labelEl = document.getElementById('oscpv2-results-label');
        if (numEl) numEl.textContent = totalPolicies;
        if (labelEl) {
            const companies = document.querySelectorAll('.oscpv2-company-group').length;
            labelEl.textContent = `полісів · ${allVehicles.size} ТЗ · ${companies} ЄДРПОУ`;
        }

        // Лічильники в табах
        for (const g of VEHICLE_GROUPS) {
            const el = modalEl && modalEl.querySelector(`[data-tab-count="${g.id}"]`);
            if (el) el.textContent = tabCounts[g.id] || 0;
        }

        // Стати у прогрес-картці
        document.getElementById('oscpv2-stat-found').textContent = totalPolicies;
        document.getElementById('oscpv2-stat-empty').textContent = statsEmpty;
        const tzEl = document.getElementById('oscpv2-stat-tz');
        if (tzEl) tzEl.textContent = allVehicles.size;
    }


    async function finishBatch(data) {
        log(`Готово! Зібрано ${results.length} записів`, 'ok');

        const stage = document.getElementById('oscpv2-stage');
        const info = document.getElementById('oscpv2-info');

        document.getElementById('oscpv2-start').disabled = false;
        document.getElementById('oscpv2-export').disabled = results.length === 0;

        // Деактивуємо пульсуючу крапку статусу
        const dot = document.getElementById('oscpv2-status-dot');
        if (dot) { dot.classList.remove('active'); dot.classList.add('success'); }

        const progressState = document.getElementById('oscpv2-progress-state');
        if (progressState) {
            progressState.textContent = 'ГОТОВО';
            progressState.style.background = '#eaf5ec';
            progressState.style.color = '#3f7a3a';
        }

        if (stage) stage.textContent = '✓ Завершено';
        if (info) info.textContent = `Готово: ${statsFound} полісів, ${statsEmpty} без даних`;
    }

    function escapeHtml(s) {
        return String(s).replace(/[&<>"']/g, c =>
            ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
    }

    function formatMoney(n) {
        // Розділяємо тисячі пробілами для зручного читання: 12500 → "12 500"
        return Number(n).toLocaleString('uk-UA').replace(/,/g, ' ');
    }

    function exportExcel() {
        if (!results.length) return alert('Немає даних для експорту');

        const today = new Date();
        const todayIso = today.toISOString().slice(0, 10);
        const todayDt = today.toISOString().replace('T', ' ').slice(0, 19) + '.000000';

        // Стилі для заголовків (групові + детальні): жирний #666666, фон #AFEEEE, центр+wrap
        const HEADER_GROUP_STYLE = {
            font: { name: 'Arial', sz: 11, bold: true, color: { rgb: '666666' } },
            fill: { patternType: 'solid', fgColor: { rgb: 'AFEEEE' } },
            alignment: { horizontal: 'center', vertical: 'top', wrapText: true },
            border: {
                top:    { style: 'thin', color: { rgb: 'CCCCCC' } },
                bottom: { style: 'thin', color: { rgb: 'CCCCCC' } },
                left:   { style: 'thin', color: { rgb: 'CCCCCC' } },
                right:  { style: 'thin', color: { rgb: 'CCCCCC' } }
            }
        };
        const HEADER_CELL_STYLE = {
            font: { name: 'Arial', sz: 11, bold: true, color: { rgb: '666666' } },
            fill: { patternType: 'solid', fgColor: { rgb: 'AFEEEE' } },
            alignment: { horizontal: 'center', vertical: 'top', wrapText: true },
            border: {
                top:    { style: 'thin', color: { rgb: 'CCCCCC' } },
                bottom: { style: 'thin', color: { rgb: 'CCCCCC' } },
                left:   { style: 'thin', color: { rgb: 'CCCCCC' } },
                right:  { style: 'thin', color: { rgb: 'CCCCCC' } }
            }
        };
        const DATA_CELL_STYLE = {
            font: { name: 'Arial', sz: 10, color: { rgb: '333333' } },
            alignment: { vertical: 'top', wrapText: true }
        };

        // Об'єднання A1:E1, F1:N1, O1:AJ1
        const headerRow1 = [
            'Виконання запиту', '', '', '', '',
            'Параметри пошуку', '', '', '', '', '', '', '', '',
            'Відповідь МТСБУ'
        ];
        // 36 деталізованих колонок
        const headerRow2 = [
            'Мітка для імпорту', 'Середовище', 'Дата запиту', 'Успішність запиту', 'Помилка якщо є',
            'РНОКПП Фізичної або ЄДРПОУ юридичної особи або серія та номер паспорту або ID паспорту для фізичних осіб',
            'Номер ТЗ або Vin код ТЗ', 'Vin код ТЗ',
            'Прізвище фізичної особи або назва юридичної особи', "Ім'я", 'По батькові',
            'Дата початку періоду', 'Дата кінця періоду', 'Тип страхування',
            'Державний номер ТЗ', 'VIN код ТЗ', 'Серія полісу', 'Номер полісу',
            'Рік початку дії полісу', 'Строк дії полісу', 'Страхувальник назва ПІБ',
            'Код страхової компанії', 'Назва страхової компанії',
            'Тип ТЗ позначення', 'Марка ТЗ', 'Повне найменування ТЗ розрах',
            'Кількість потерпілих', 'Кількість випадків', 'Дата ДТП події',
            'Загальна кількість вимог за полісом', 'Кількість вимог в роботі рішення не прийнято',
            'Кількість врегульованих вимог', 'Кількість вимог за якими відмовлено у виплаті',
            'Нарахована сума відшкодуваня', 'Сплачена сума збитку', 'Несплачена сума збитку'
        ];

        // Будуємо дані
        const dataRows = results.map(r => {
            const isError = !!r._notFound;
            return [
                // A-E: Виконання запиту
                r.ipn || '',                            // Мітка для імпорту
                'Пром',                                  // Середовище
                todayDt,                                 // Дата запиту
                isError ? '—' : 'Успішно',               // Успішність запиту
                isError ? 'Поліси не знайдено' : '',     // Помилка якщо є

                // F-N: Параметри пошуку
                r.ipn || '',                            // РНОКПП/ЄДРПОУ
                '',                                      // Номер ТЗ або Vin (порожнє при пошуку за ЄДРПОУ)
                '',                                      // Vin код
                '',                                      // Прізвище/назва (порожнє при пошуку)
                '',                                      // Ім'я
                '',                                      // По батькові
                '2025-01-01',                            // Дата початку
                todayIso,                                // Дата кінця
                'OSCPV',                                 // Тип страхування

                // O-AJ: Відповідь МТСБУ
                r.plate_no || '',                       // Держ. номер
                r.vin || '',                            // VIN
                r.policy_series || '',                  // Серія полісу
                r.policy_no || '',                      // Номер полісу
                r.start_date || '',                     // Рік початку
                r.validity_period || '',                // Строк дії
                r.full_name || '',                      // Страхувальник
                r.insurer_code || '',                   // Код СК
                r.insurer_name || '',                   // Назва СК
                r.vehicle_type || '',                   // Тип ТЗ позначення
                r.vehicle_brand || '',                  // Марка
                r.vehicle_title || '',                  // Повне найменування
                r.claims_count !== undefined ? r.claims_count : '',
                r.insured_events_count !== undefined ? r.insured_events_count : '',
                Array.isArray(r.event_date) ? r.event_date.join(', ') : (r.event_date || ''),
                r.total_claims_count !== undefined ? r.total_claims_count : '',
                r.claims_in_work_count !== undefined ? r.claims_in_work_count : '',
                r.settled_claims_count !== undefined ? r.settled_claims_count : '',
                r.refused_claims_count !== undefined ? r.refused_claims_count : '',
                r.total_loss_amount !== undefined ? r.total_loss_amount : '',
                r.paid_loss_amount !== undefined ? r.paid_loss_amount : '',
                r.reserved_loss_amount !== undefined ? r.reserved_loss_amount : ''
            ];
        });

        // Збираємо aoa
        const aoa = [headerRow1, headerRow2, ...dataRows];
        const ws = XLSX.utils.aoa_to_sheet(aoa);

        // Merges
        ws['!merges'] = [
            { s: { r: 0, c: 0 },  e: { r: 0, c: 4 }  }, // A1:E1
            { s: { r: 0, c: 5 },  e: { r: 0, c: 13 } }, // F1:N1
            { s: { r: 0, c: 14 }, e: { r: 0, c: 35 } }  // O1:AJ1
        ];

        // Застосовуємо стилі ДО ВСІХ КОМІРОК
        const numCols = 36;
        // Рядок 1 — групи (центр, фон)
        for (let c = 0; c < numCols; c++) {
            const addr = XLSX.utils.encode_cell({ r: 0, c });
            if (!ws[addr]) ws[addr] = { t: 's', v: '' };
            ws[addr].s = HEADER_GROUP_STYLE;
        }
        // Рядок 2 — детальні заголовки
        for (let c = 0; c < numCols; c++) {
            const addr = XLSX.utils.encode_cell({ r: 1, c });
            if (!ws[addr]) ws[addr] = { t: 's', v: '' };
            ws[addr].s = HEADER_CELL_STYLE;
        }
        // Рядки даних
        for (let r = 2; r < aoa.length; r++) {
            for (let c = 0; c < numCols; c++) {
                const addr = XLSX.utils.encode_cell({ r, c });
                if (!ws[addr]) ws[addr] = { t: 's', v: '' };
                ws[addr].s = DATA_CELL_STYLE;
            }
        }

        // Ширини колонок (близько до прикладу)
        ws['!cols'] = [
            { wch: 14 },  // A: Мітка
            { wch: 12 },  // B: Середовище
            { wch: 20 },  // C: Дата запиту
            { wch: 14 },  // D: Успішність
            { wch: 16 },  // E: Помилка
            { wch: 22 },  // F: РНОКПП/ЄДРПОУ
            { wch: 14 },  // G: Номер/Vin
            { wch: 20 },  // H: Vin код
            { wch: 28 },  // I: Прізвище/назва
            { wch: 12 },  // J: Ім'я
            { wch: 14 },  // K: По батькові
            { wch: 14 },  // L: Дата початку
            { wch: 14 },  // M: Дата кінця
            { wch: 14 },  // N: Тип страх.
            { wch: 14 },  // O: Держ. номер
            { wch: 22 },  // P: VIN
            { wch: 10 },  // Q: Серія
            { wch: 14 },  // R: Номер полісу
            { wch: 10 },  // S: Рік
            { wch: 10 },  // T: Строк
            { wch: 28 },  // U: Страхувальник
            { wch: 8 },   // V: Код СК
            { wch: 22 },  // W: Назва СК
            { wch: 50 },  // X: Тип ТЗ
            { wch: 14 },  // Y: Марка
            { wch: 32 },  // Z: Повне найменування
            { wch: 12 },  // AA: К-сть потерпілих
            { wch: 12 },  // AB: К-сть випадків
            { wch: 14 },  // AC: Дата ДТП
            { wch: 14 },  // AD: Заг. к-сть вимог
            { wch: 16 },  // AE: К-сть в роботі
            { wch: 14 },  // AF: К-сть врегул.
            { wch: 14 },  // AG: К-сть відмов
            { wch: 14 },  // AH: Нарахована
            { wch: 14 },  // AI: Сплачена
            { wch: 14 }   // AJ: Несплачена
        ];

        // Висоти рядків заголовків і даних
        ws['!rows'] = [
            { hpt: 18 },  // груповий заголовок
            { hpt: 80 }   // деталізований (висота для wrap)
        ];

        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, ws, 'InsuredLoss');
        XLSX.writeFile(wb, `oscpv_b2b_${todayIso}_${Date.now()}.xlsx`);
    }


    // =====================================================================
    //                СТОРОНА DICT.UNIVERSALNA.COM (вся робота)
    // =====================================================================

    // Глобальне сховище актуального токена — оновлюється при кожному запиті сайту
    // (Sniffer вже встановлений зверху, до DOMContentLoaded)

    function initDictSide() {
        const hash = location.hash;
        const m = hash.match(/oscpvbb_session=(\w+)/);
        if (!m) return; // звичайний візит, нічого не робимо

        const sessionId = m[1];
        const reqRaw = GM_getValue('oscpvbb_request_' + sessionId);
        if (!reqRaw) {
            console.warn('[OSCPV] Сесію не знайдено:', sessionId);
            return;
        }

        const req = JSON.parse(reqRaw);
        console.log('[OSCPV] Запуск обробки в dict-вкладці', req);

        // Одразу повертаємо фокус на opener (Odoo) і пробуємо мінімізувати своє вікно
        try {
            if (window.opener && !window.opener.closed) {
                window.opener.focus();
            }
        } catch(e) {}
        try {
            window.moveTo(screen.width - 100, screen.height - 100);
            window.resizeTo(200, 100);
        } catch(e) {}

        // Показуємо банер що скрипт працює
        showDictBanner();

        // Чекаємо щоб сторінка зробила хоча б один запит і ми перехопили токен
        waitForLiveToken(20000).then(token => {
            if (!token) {
                // fallback на localStorage
                token = localStorage.getItem('token');
            }
            if (!token) {
                pushProgress(sessionId, {log: 'НЕ ЗНАЙДЕНО актуальний токен', logType: 'err'});
                pushResult(sessionId, {error: 'no_token'});
                return;
            }
            console.log('[OSCPV] Стартую batch з токеном довжиною', token.length);
            processBatch(sessionId, req);
        });
    }

    async function waitForLiveToken(maxMs) {
        const start = Date.now();
        while (Date.now() - start < maxMs) {
            if (LIVE_TOKEN) return LIVE_TOKEN;
            await sleep(300);
        }
        return null;
    }

    // Завжди повертає НАЙСВІЖІШИЙ токен
    function getCurrentToken() {
        return LIVE_TOKEN || localStorage.getItem('token');
    }

    function pushProgress(sessionId, payload) {
        payload._ts = Date.now() + Math.random();
        GM_setValue('oscpvbb_progress_' + sessionId, JSON.stringify(payload));
    }

    function pushResult(sessionId, payload) {
        GM_setValue('oscpvbb_result_' + sessionId, JSON.stringify(payload));
    }

    function showDictBanner() {
        const b = document.createElement('div');
        b.id = 'oscpv2-banner';
        b.style.cssText = `
            position: fixed; top: 0; left: 0; right: 0;
            background: #28a745; color: #fff;
            padding: 10px 20px; text-align: center;
            font-family: Arial, sans-serif; font-size: 14px;
            z-index: 2147483647; box-shadow: 0 2px 6px rgba(0,0,0,0.3);
        `;
        b.innerHTML = '🤖 OSCPV скрипт обробляє ІПН — не закривайте цю вкладку <span id="oscpv2-banner-status"></span>';
        document.body.appendChild(b);
    }

    function updateBanner(text) {
        const s = document.getElementById('oscpv2-banner-status');
        if (s) s.textContent = ' — ' + text;
    }

    async function processBatch(sessionId, req) {
        const { ipns, delayRun, delayIpn } = req;
        const today = new Date().toISOString().slice(0, 10);

        for (let i = 0; i < ipns.length; i++) {
            const ipn = ipns[i];
            const prefix = `[${i+1}/${ipns.length}] ${ipn}`;
            updateBanner(`${i+1}/${ipns.length}`);

            try {
                pushProgress(sessionId, {log: `${prefix}: INSERT в dict...`, logType: 'dim'});
                const inserted = await dictInsert(ipn, today);
                const newId = extractIdFromInsert(inserted);
                pushProgress(sessionId, {log: `${prefix}: створено id=${newId || '?'}`, logType: 'dim'});

                pushProgress(sessionId, {log: `${prefix}: RUN на import-tool...`, logType: 'dim'});
                await importToolRun(ipn);

                pushProgress(sessionId, {log: `${prefix}: чекаю ${delayRun}мс обробку...`, logType: 'info'});
                await sleep(delayRun);

                pushProgress(sessionId, {log: `${prefix}: парсинг таблиці...`, logType: 'dim'});
                const responseJson = await parseTableForIpn(ipn, newId, sessionId);

                if (!responseJson) {
                    pushProgress(sessionId, {log: `${prefix}: ✗ не знайдено response в таблиці`, logType: 'err'});
                } else if (responseJson.oscpv === null || (Array.isArray(responseJson.oscpv) && responseJson.oscpv.length === 0)) {
                    // ОСЦПВ не знайдено для цього ІПН
                    pushProgress(sessionId, {
                        log: `${prefix}: ⚠ Авто відсутнє або страхування не на клієнті`,
                        logType: 'err',
                        progress: i + 1,
                        newResults: [{
                            ipn,
                            policy_no: '—',
                            full_name: 'Авто відсутнє або страхування не на клієнті',
                            vehicle_brand: '',
                            vehicle_title: '',
                            plate_no: '',
                            insurer_name: '',
                            _notFound: true
                        }]
                    });
                } else {
                    const oscpvList = responseJson.oscpv.map(p => ({ipn, ...p}));
                    pushProgress(sessionId, {
                        log: `${prefix}: ✓ знайдено ${oscpvList.length} полісів`,
                        logType: 'ok',
                        progress: i + 1,
                        newResults: oscpvList
                    });
                }

                if (i < ipns.length - 1) await sleep(delayIpn);
            } catch(e) {
                console.error(e);
                pushProgress(sessionId, {
                    log: `${prefix}: ПОМИЛКА ${e.message}`,
                    logType: 'err',
                    progress: i + 1
                });
            }
        }

        pushResult(sessionId, {done: true});
        updateBanner('завершено ✓');
        setTimeout(() => window.close(), 3000);
    }

    function dictInsert(ipn, today) {
        const payload = {
            label_: ipn,
            ident_code: ipn,
            plate_no: null, vin: null,
            surname: null, given_name: null, middle_name: null,
            start_date: "2025-01-01",
            end_date: today,
            policy_type: "OSCPV",
            server_: "P",
            status: 0
        };
        const token = getCurrentToken();
        return fetch(CONFIG.INSERT_URL, {
            method: 'POST',
            credentials: 'include',
            headers: {
                'Accept': 'application/json',
                'Content-Type': 'application/json',
                'Authorization': 'Bearer ' + token
            },
            body: JSON.stringify(payload)
        }).then(r => {
            if (!r.ok) throw new Error('INSERT HTTP ' + r.status);
            return r.json();
        });
    }

    function extractIdFromInsert(response) {
        if (!response) return null;
        if (typeof response === 'number') return response;
        if (response.id) return response.id;
        if (response.data && response.data.id) return response.data.id;
        if (Array.isArray(response) && response[0] && response[0].id) return response[0].id;
        return null;
    }

    function importToolRun(ipn) {
        const token = getCurrentToken();
        return new Promise((resolve, reject) => {
            GM_xmlhttpRequest({
                method: 'POST',
                url: CONFIG.RUN_URL,
                headers: {
                    'Content-Type': 'application/json',
                    'Authorization': 'Bearer ' + token
                },
                data: JSON.stringify({ ImportLabel: ipn }),
                onload: r => {
                    if (r.status >= 200 && r.status < 300) {
                        resolve(r.responseText);
                    } else {
                        reject(new Error('RUN HTTP ' + r.status));
                    }
                },
                onerror: () => reject(new Error('RUN network error'))
            });
        });
    }

    /**
     * Парсимо таблицю через iframe з поллінгом:
     * перезавантажуємо iframe декілька разів поки не знайдемо рядок
     * з потрібним id ТА заповненим полем response.
     */
    async function parseTableForIpn(ipn, expectedId, sessionId) {
        const MAX_ATTEMPTS = 12;        // максимум спроб
        const ATTEMPT_DELAY = 3000;     // мс між спробами

        for (let attempt = 1; attempt <= MAX_ATTEMPTS; attempt++) {
            if (sessionId) {
                pushProgress(sessionId, {
                    log: `   спроба ${attempt}/${MAX_ATTEMPTS} (id=${expectedId})...`,
                    logType: 'dim'
                });
            }

            const result = await tryParseOnce(ipn, expectedId);

            if (result.found && result.responseText) {
                // знайшли рядок і поле response непорожнє
                try {
                    const parsed = JSON.parse(result.responseText);
                    if (sessionId) {
                        pushProgress(sessionId, {
                            log: `   ✓ знайдено id=${result.foundId}, response довжина=${result.responseText.length}`,
                            logType: 'ok'
                        });
                    }
                    return parsed;
                } catch(e) {
                    console.warn('[OSCPV] response не JSON:', result.responseText.slice(0, 300));
                    if (sessionId) {
                        pushProgress(sessionId, {
                            log: `   ⚠ response не JSON: ${result.responseText.slice(0,80)}...`,
                            logType: 'err'
                        });
                    }
                    return null;
                }
            }

            if (result.found && !result.responseText) {
                if (sessionId) {
                    pushProgress(sessionId, {
                        log: `   рядок id=${result.foundId} є, але response ще порожній — чекаю...`,
                        logType: 'dim'
                    });
                }
            } else if (!result.found) {
                if (sessionId) {
                    pushProgress(sessionId, {
                        log: `   рядок з id=${expectedId} ще не з'явився — чекаю...`,
                        logType: 'dim'
                    });
                }
            }

            if (attempt < MAX_ATTEMPTS) {
                await sleep(ATTEMPT_DELAY);
            }
        }

        return null;
    }

    /**
     * Одна спроба парсингу:
     * відкриваємо свіжий iframe, чекаємо рендеру таблиці,
     * клікаємо на сортування ASC по колонці id (це у цій таблиці дає найбільший id зверху),
     * чекаємо перерендеру, знаходимо рядок з потрібним id.
     */
    async function tryParseOnce(ipn, expectedId) {
        const iframe = document.createElement('iframe');
        iframe.style.cssText = 'position:fixed;left:-9999px;top:-9999px;width:1800px;height:1000px;border:0;';
        iframe.src = CONFIG.TABLE_URL + '?_=' + Date.now();
        document.body.appendChild(iframe);

        try {
            // 1. Чекаємо щоб з'явились хоч якісь рядки
            let rows = await waitForRows(iframe, CONFIG.ROW_WAIT_TIMEOUT);
            if (!rows.length) return { found: false };

            // 2. Клікаємо на стрілку ascending у заголовку колонки id
            //    (в цій таблиці ASC = від більшого до меншого, тобто найсвіжіший зверху)
            const doc = iframe.contentDocument || iframe.contentWindow.document;
            const sorted = await clickSortAsc(doc);

            // 3. Чекаємо щоб таблиця перерендерилась після сортування
            if (sorted) {
                await sleep(1500);
            }

            // 4. Перечитуємо рядки після сортування
            rows = Array.from(doc.querySelectorAll('tr.el-table__row'));
            if (!rows.length) return { found: false };

            // 5. Якщо знаємо id — шукаємо точно по ньому через span.cell-number
            if (expectedId) {
                const idSpans = doc.querySelectorAll('span.cell-number');
                let targetRow = null;
                for (const span of idSpans) {
                    const v = parseInt((span.textContent || '').trim());
                    if (v === expectedId) {
                        targetRow = span.closest('tr.el-table__row');
                        break;
                    }
                }

                if (targetRow) {
                    const cells = targetRow.querySelectorAll('td');
                    if (cells.length >= 19) {
                        const respCell = cells[COL.RESPONSE];
                        const respSpan = respCell && respCell.querySelector('span');
                        const respText = ((respSpan ? respSpan.textContent : respCell?.textContent) || '').trim();
                        return { found: true, foundId: expectedId, responseText: respText };
                    }
                }
                // не знайшли по id — повертаємо not found щоб поллер спробував ще
                return { found: false };
            }

            // Фолбек на випадок без expectedId — беремо ПЕРШИЙ рядок з потрібним ident_code
            // (після ASC-сортування він буде найсвіжіший)
            for (const row of rows) {
                const cells = row.querySelectorAll('td');
                if (cells.length < 19) continue;
                const idText = (cells[COL.ID].textContent || '').trim();
                const identText = (cells[COL.IDENT_CODE].textContent || '').trim();
                if (identText === String(ipn)) {
                    const respCell = cells[COL.RESPONSE];
                    const respSpan = respCell && respCell.querySelector('span');
                    const respText = ((respSpan ? respSpan.textContent : respCell?.textContent) || '').trim();
                    return {
                        found: true,
                        foundId: parseInt(idText) || 0,
                        responseText: respText
                    };
                }
            }
            return { found: false };
        } finally {
            iframe.remove();
        }
    }

    /**
     * Знаходить у заголовку таблиці колонку id та клікає на стрілку sort-caret.ascending.
     * Повертає true якщо клік виконано.
     */
    async function clickSortAsc(doc) {
        try {
            // Колонка id — перший th (el-table_1_column_1)
            const idHeader = doc.querySelector('th.el-table_1_column_1');
            if (!idHeader) {
                console.warn('[OSCPV] th колонки id не знайдено');
                return false;
            }
            const ascCaret = idHeader.querySelector('i.sort-caret.ascending');
            if (!ascCaret) {
                console.warn('[OSCPV] sort-caret.ascending не знайдено');
                return false;
            }

            // Якщо стрілка вже активна — не клікаємо
            if (ascCaret.classList.contains('active')) {
                console.log('[OSCPV] ASC сортування вже активне');
                return true;
            }

            // Клікаємо. Element UI слухає клік на батьківському <span class="head-sort">,
            // тому імітуємо нативний клік через MouseEvent.
            const clickTarget = ascCaret.closest('.head-sort') || ascCaret;
            // деякі версії Element UI реагують на клік саме по caret, тому клікаємо обидва
            ['mousedown', 'mouseup', 'click'].forEach(type => {
                ascCaret.dispatchEvent(new MouseEvent(type, {
                    bubbles: true, cancelable: true, view: doc.defaultView
                }));
            });
            console.log('[OSCPV] Клік на сортування ASC виконано');
            return true;
        } catch(e) {
            console.warn('[OSCPV] Помилка кліку на сортування:', e);
            return false;
        }
    }

    // Фолбек на випадок якщо ми не знаємо id (insert не повернув його) —
    // шукаємо за ident_code і беремо рядок з найбільшим id
    function findByIdentCode(rows, ipn) {
        const matches = [];
        for (const row of rows) {
            const cells = row.querySelectorAll('td');
            if (cells.length < 19) continue;
            const idText = (cells[COL.ID].textContent || '').trim();
            const identText = (cells[COL.IDENT_CODE].textContent || '').trim();
            if (identText === String(ipn)) {
                const respCell = cells[COL.RESPONSE];
                const respSpan = respCell && respCell.querySelector('span');
                const respText = ((respSpan ? respSpan.textContent : respCell?.textContent) || '').trim();
                matches.push({ id: parseInt(idText) || 0, responseText: respText });
            }
        }
        if (!matches.length) return { found: false };
        matches.sort((a, b) => b.id - a.id);
        return { found: true, foundId: matches[0].id, responseText: matches[0].responseText };
    }

    function waitForRows(iframe, timeoutMs) {
        return new Promise(resolve => {
            const start = Date.now();
            const check = () => {
                let rows = [];
                try {
                    const doc = iframe.contentDocument || iframe.contentWindow.document;
                    rows = Array.from(doc.querySelectorAll('tr.el-table__row'));
                } catch(e) { /* ще не готовий */ }

                if (rows.length > 0) {
                    // дочекаємось ще трохи щоб response повністю прорендерився
                    setTimeout(() => {
                        try {
                            const doc = iframe.contentDocument || iframe.contentWindow.document;
                            resolve(Array.from(doc.querySelectorAll('tr.el-table__row')));
                        } catch(e) { resolve([]); }
                    }, 800);
                    return;
                }
                if (Date.now() - start > timeoutMs) { resolve([]); return; }
                setTimeout(check, CONFIG.ROW_WAIT_INTERVAL);
            };
            check();
        });
    }

})();
