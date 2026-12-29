// ==UserScript==
// @name         UTS — Автоназначение тестов из Excel
// @namespace    https://uts.local/batch-assign
// @version      2.16.0
// @updateURL    https://raw.githubusercontent.com/dekvas/uts-excel/main/uts-batch-assign.user.js
// @downloadURL  https://raw.githubusercontent.com/dekvas/uts-excel/main/uts-batch-assign.user.js
// @homepageURL  https://github.com/dekvas/uts-excel
// @grant        GM_info
// @grant        GM_xmlhttpRequest
// @connect      raw.githubusercontent.com
// @description  Транскрипты Excel, подбор тестов и массовый перенос личных назначений UTS
// @match        https://uts.kuam.kz/*
// @noframes
// @require      https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js#sha256=cc015130aa8521e7f088f88898eba949ccdcbfb38df0bd129b44b7273c3a6f41
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_registerMenuCommand
// @run-at       document-idle
// ==/UserScript==

(function () {
    'use strict';

    const KEY_BANK = 'uts_batch_bank_v1';
    const KEY_BANK_META = 'uts_batch_bank_meta_v1';
    const KEY_DICT = 'uts_batch_dict_v1';
    const KEY_QUEUE = 'uts_batch_queue_v1';
    const KEY_CFG = 'uts_batch_cfg_v1';
    // Вкладки не должны перехватывать чужой переход или перенос.
    const tabToken = (() => {
        const key = 'uts_batch_tab_v2';
        try {
            if (!sessionStorage.getItem(key)) sessionStorage.setItem(key, crypto.randomUUID());
            return sessionStorage.getItem(key);
        } catch {
            return '';
        }
    })();
    const KEY_PENDING_SEARCH = 'uts_batch_pending_v2_' + tabToken;
    const KEY_RESCHEDULE_QUEUE = 'uts_batch_reschedule_v3_' + tabToken;
    const requireTab = () => {
        if (!tabToken) throw Error('Разрешите хранение данных вкладки для перехода между страницами UTS.');
    };

    const PANEL_ID = 'uts-batch-panel';
    const FAB_ID = 'uts-batch-fab';
    const STYLE_ID = 'uts-batch-styles';

    const ALLOWED_AUTO_TYPES = new Set(['Практика', 'Экзамен']);
    const BROKEN_TITLE_RE = /не\s+пр[о]?ходить|проблем[а-яёәіңғүұқөһa-z0-9]*\s+с\s+вопрос|ответы\s+не\s+прав/i;
    const FORBIDDEN_TEST_TYPE_RE = /(?:^|\s)(?:срез\s*знани[йяи]|озп|олимпиада)(?=\s|$)/i;
    const FORBIDDEN_TEST_TITLE_RE = /(?:^|\s)(?:срез\s*знани[йяи]|озп)(?=\s|$)/i;
    const NON_STANDARD_EXAM_RE =
        /(?:^|\s)(?:государственн[а-яёәіңғүұқөһa-z0-9]*\s+экзамен|госэкзамен|ига|білімді\s+тексеру)(?=\s|$)/i;

    function isForbiddenTest(testOrInfo) {
        if (!testOrInfo || !ALLOWED_AUTO_TYPES.has(testOrInfo.type) || BROKEN_TITLE_RE.test(testOrInfo.title || ''))
            return true;
        const typeNorm = normText(testOrInfo.type || '');
        if (typeNorm && FORBIDDEN_TEST_TYPE_RE.test(typeNorm)) return true;
        const titleNorm = normText(testOrInfo.title || '');
        if (titleNorm && FORBIDDEN_TEST_TITLE_RE.test(titleNorm)) return true;
        return false;
    }

    const RESULTS_VISIBILITY_OPTIONS = [
        'Ничего (только «сдано»)',
        'Баллы',
        'Баллы; ответы — после крайнего срока',
        'Баллы и ответы сразу',
    ];

    const DEFAULT_CFG = {
        titleSuffix: '(Академический Долг)',
        useToday: true,
        startDate: '',
        startTime: '14:30',
        endDate: '',
        endTime: '18:00',
        maxAttempts: '3',
        timeLimitMinutes: '30',
        questionCount: '30',
        resultsVisibility: 'Баллы; ответы — после крайнего срока',
        requireDevice: true,
        panelCollapsed: false,
        panelPos: null,
        autoFindStudent: true,
        personalOnly: true,
        autoConfirm: false,
        cfgVersion: 2,
    };

    const SPECIALTY_DEFS = [
        {
            code: 'LAW',
            label: 'Юриспруденция / Право',
            opRe: /юриспруденц|правов/i,
            grpRe: /^(юр|ю(?=[рк\-\d])|мп|псд)/i,
            parenMarkers: ['ю', 'юр', 'юрист', 'мп', 'псд'],
            titleMarkers: ['юрист', 'юриспруденция', 'псд'],
        },
        {
            code: 'OPDET',
            label: 'ОПДЭТ / Транспорт',
            opRe: /организац[а-яёәіңғүұқөһa-z0-9]*\s+перевоз|транспорт|логистик/i,
            grpRe: /^(опдэт|тл|оп)/i,
            parenMarkers: ['опдэт', 'транспорт'],
            titleMarkers: ['опдэт'],
        },
        {
            code: 'IS',
            label: 'ИС / Информатика / IT',
            opRe: /информационн[а-яёәіңғүұқөһa-z0-9]*\s+систем|информатик|программ|вычислит|кибер/i,
            grpRe: /^(ис|инф|вт)/i,
            parenMarkers: ['ис', 'инф', 'информатика', 'it'],
            titleMarkers: ['ис', 'инф'],
        },
        {
            code: 'UA',
            label: 'Учет и аудит',
            opRe: /учет\s+и\s+аудит|бухгалтер/i,
            grpRe: /^(уа|уиа)/i,
            parenMarkers: ['уа', 'уиа'],
            titleMarkers: ['уа', 'уиа'],
        },
        {
            code: 'HR',
            label: 'HR-менеджмент',
            opRe: /hr|управлени[а-яёәіңғүұқөһa-z0-9]*\s+персонал|человеческ[а-яёәіңғүұқөһa-z0-9]*\s+ресурс/i,
            grpRe: /^hr/i,
            parenMarkers: ['hr'],
            titleMarkers: ['hr'],
        },
        {
            code: 'GMU',
            label: 'ГМУ',
            opRe: /государственн[а-яёәіңғүұқөһa-z0-9]*\s+и\s+местн|гму/i,
            grpRe: /^гму/i,
            parenMarkers: ['гму'],
            titleMarkers: ['гму'],
        },
        {
            code: 'FIN',
            label: 'Финансы / Банки',
            opRe: /финанс|банковск/i,
            grpRe: /^(фин|ф(?=[ркқ]?(?:[-\s\d]|$)))/i,
            parenMarkers: ['фин', 'финансы', 'ф'],
            titleMarkers: ['финансы'],
        },
        {
            code: 'MGT',
            label: 'Менеджмент',
            opRe: /менеджмент(?!.*туризм|.*дошкол)/i,
            grpRe: /^мен/i,
            parenMarkers: ['менеджмент'],
            titleMarkers: ['менеджмент'],
        },
        {
            code: 'BZ',
            label: 'БЖ',
            opRe: /безопасност[а-яёәіңғүұқөһa-z0-9]*\s+жизнедеятель|бж/i,
            grpRe: /^бж/i,
            parenMarkers: ['бж', 'бжд'],
            titleMarkers: ['бж', 'бжд'],
        },
        {
            code: 'ECOL',
            label: 'Экология',
            opRe: /эколог/i,
            grpRe: /^(экол|э(?=[ркқ]?(?:[-\s\d]|$)))/i,
            parenMarkers: ['экология', 'экологии', 'э'],
            titleMarkers: ['экология', 'экологии'],
        },
        {
            code: 'ECON',
            label: 'Экономика',
            opRe: /экономик/i,
            grpRe: /^экн/i,
            parenMarkers: ['экономика', 'э'],
            titleMarkers: ['экономика'],
        },
        {
            code: 'DES',
            label: 'Дизайн',
            opRe: /дизайн/i,
            grpRe: /^(диз|д(?=[рк\-\d]))/i,
            parenMarkers: ['дизайн', 'дизайн1', 'дизайн2', 'д'],
            titleMarkers: ['дизайн', 'дизайн1', 'дизайн2'],
        },
        {
            code: 'TOUR',
            label: 'Туризм',
            opRe: /туризм/i,
            grpRe: /^(тур|т(?=[рк\-\d]))/i,
            parenMarkers: ['туризм', 'т'],
            titleMarkers: ['туризм'],
        },
        {
            code: 'KDR',
            label: 'КДР / Досуг',
            opRe: /культурно-досуг|досугов/i,
            grpRe: /^кд[рд]/i,
            parenMarkers: ['кдр', 'кдд'],
            titleMarkers: ['кдр', 'кдд'],
        },
        {
            code: 'FKS',
            label: 'ФКС / Спорт',
            opRe: /физическ[а-яёәіңғүұқөһa-z0-9]*\s+культур|спорт/i,
            grpRe: /^фкс/i,
            parenMarkers: ['фкс'],
            titleMarkers: ['фкс'],
        },
        {
            code: 'NVP',
            label: 'НВП',
            opRe: /начальн[а-яёәіңғүұқөһa-z0-9]*\s+военн|нвп/i,
            grpRe: /^нвп/i,
            parenMarkers: ['нвп'],
            titleMarkers: ['нвп'],
        },
        {
            code: 'MO',
            label: 'Международные отношения',
            opRe: /международн[а-яёәіңғүұқөһa-z0-9]*\s+отношен/i,
            grpRe: /^мо/i,
            parenMarkers: ['мо', 'моиср'],
            titleMarkers: ['мо', 'моиср'],
        },
        {
            code: 'SR',
            label: 'Социальная работа',
            opRe: /социальн[а-яёәіңғүұқөһa-z0-9]*\s+работ/i,
            grpRe: /^ср/i,
            parenMarkers: ['ср', 'моиср', 'социальная работа'],
            titleMarkers: ['моиср', 'социальная работа'],
        },
        {
            code: 'PD',
            label: 'Переводческое дело',
            opRe: /переводческ/i,
            grpRe: /^пд/i,
            parenMarkers: ['пд', 'перевод дело', 'переводческое дело'],
            titleMarkers: ['пд', 'перевод дело'],
        },
        {
            code: 'PED',
            label: 'Педагогика / Психология / ДО',
            opRe: /педагог|психолог|дошкольн|начальн[а-яёәіңғүұқөһa-z0-9]*\s+образован/i,
            grpRe: /^(пип|пмно|дов|пмс|пм)/i,
            parenMarkers: ['пип', 'пмно', 'дов'],
            titleMarkers: ['пип', 'пмно', 'дов'],
        },
    ];

    // -------------------- Storage helpers --------------------

    function gmGet(key, fallback) {
        return GM_getValue(key, fallback);
    }

    function gmSet(key, value) {
        try {
            GM_setValue(key, value);
        } catch (error) {
            const message = 'Tampermonkey не сохранил данные. Проверьте место и повторите действие.';
            setPanelStatus(message, true);
            throw Error(message, { cause: error });
        }
    }

    function configFrom(stored) {
        const config = { ...DEFAULT_CFG, ...(stored && typeof stored === 'object' ? stored : {}) };
        config.autoConfirm = stored?.cfgVersion === 2 && stored.autoConfirm === true;
        return config;
    }

    function revision() {
        return crypto.randomUUID();
    }
    const memCache = {
        cfg: null,
        bank: null,
        bankMeta: null,
        dict: null,
        queue: null,
    };

    const preparedBankCache = {
        ref: null,
        data: null,
    };

    const matchMemo = {
        bankRef: null,
        dictVer: -1,
        map: new Map(),
        staleBankRef: null,
        staleDictVer: -1,
        staleCount: 0,
    };

    let dictVersion = 0;

    function invalidatePreparedBank() {
        preparedBankCache.ref = null;
        preparedBankCache.data = null;
        matchMemo.bankRef = null;
        matchMemo.map.clear();
        matchMemo.staleBankRef = null;
    }

    function bumpDictVersion() {
        dictVersion++;
        matchMemo.map.clear();
        matchMemo.staleDictVer = -1;
    }

    function loadCfg() {
        if (!memCache.cfg) memCache.cfg = configFrom(gmGet(KEY_CFG, null));
        return { ...memCache.cfg };
    }

    function saveCfg(cfg) {
        const value = { ...DEFAULT_CFG, ...cfg, cfgVersion: 2 };
        gmSet(KEY_CFG, value);
        memCache.cfg = value;
    }

    function loadBank() {
        if (memCache.bank === null) {
            const list = gmGet(KEY_BANK, []);
            memCache.bank = Array.isArray(list) ? list.filter(validTest) : [];
            invalidatePreparedBank();
        }
        return memCache.bank;
    }

    function bankVersion(meta) {
        return meta?.revision || meta?.updatedAt || '';
    }

    function saveBank(list, meta) {
        const previous = loadBank();
        const next = { ...meta, revision: revision() };
        gmSet(KEY_BANK, list);
        try {
            gmSet(KEY_BANK_META, next);
        } catch (err) {
            gmSet(KEY_BANK, previous);
            throw err;
        }
        memCache.bank = list;
        memCache.bankMeta = next;
        invalidatePreparedBank();
        state.manual = new Map();
        state.openPickerIdx = -1;
        state.rows = [];
    }

    function loadBankMeta() {
        if (!memCache.bankMeta) memCache.bankMeta = gmGet(KEY_BANK_META, null);
        return memCache.bankMeta;
    }

    function loadDict() {
        if (!memCache.dict) memCache.dict = cleanDictionary(gmGet(KEY_DICT, {}));
        return memCache.dict;
    }

    function saveDict(dict) {
        const next = cleanDictionary(dict);
        gmSet(KEY_DICT, next);
        memCache.dict = next;
        bumpDictVersion();
    }

    function loadQueue() {
        if (!memCache.queue) {
            const stored = gmGet(KEY_QUEUE, null);
            memCache.queue = Array.isArray(stored?.sheets) ? stored : { fileName: '', activeIndex: 0, sheets: [] };
            if (!memCache.queue.sheets[memCache.queue.activeIndex]) memCache.queue.activeIndex = 0;
        }
        if (loadCfg().personalOnly) {
            for (const sheet of memCache.queue.sheets) {
                if (sheet.autoDone && !sheet.personalDone) sheet.done = sheet.autoDone = false;
            }
        }
        return memCache.queue;
    }

    function activeSheetNow() {
        const queue = loadQueue();
        return queue.sheets[queue.activeIndex];
    }

    function saveQueue(queue) {
        queue.revision = revision();
        try {
            gmSet(KEY_QUEUE, queue);
        } catch (err) {
            memCache.queue = null;
            throw err;
        }
        memCache.queue = queue;
    }

    function syncStorageFromGM() {
        frequencyCache = null;
        const oldQueue = memCache.queue;
        const oldBank = bankVersion(memCache.bankMeta);
        memCache.cfg = memCache.dict = memCache.queue = memCache.bankMeta = null;
        if (oldBank !== bankVersion(loadBankMeta())) {
            memCache.bank = null;
            invalidatePreparedBank();
            state.manual.clear();
            state.rows = [];
        }
        if (oldQueue?.revision !== loadQueue().revision || oldQueue?.fileName !== loadQueue().fileName) {
            resetSelection();
        }
        bumpDictVersion();
    }

    // -------------------- Text & Date utilities --------------------

    function sleep(ms) {
        return new Promise((resolve) => setTimeout(resolve, ms));
    }

    function pad2(num) {
        return String(num).padStart(2, '0');
    }

    function getTodayIsoDate() {
        const now = new Date();
        return `${now.getFullYear()}-${pad2(now.getMonth() + 1)}-${pad2(now.getDate())}`;
    }

    function isoToRuDate(isoDate) {
        const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec((isoDate || '').trim());
        return m ? `${m[3]}.${m[2]}.${m[1]}` : '';
    }

    function parseRuDateTime(str) {
        const m = /^(\d{2})\.(\d{2})\.(\d{4})(?:\s+(\d{2}):(\d{2})(?::\d{2})?)?$/.exec(String(str || '').trim());
        if (!m) return null;
        const day = Number(m[1]);
        const month = Number(m[2]);
        const year = Number(m[3]);
        const hour = m[4] ? Number(m[4]) : 0;
        const minute = m[5] ? Number(m[5]) : 0;
        const dt = new Date(year, month - 1, day, hour, minute, 0, 0);
        if (
            dt.getFullYear() !== year ||
            dt.getMonth() !== month - 1 ||
            dt.getDate() !== day ||
            dt.getHours() !== hour ||
            dt.getMinutes() !== minute
        ) {
            return null;
        }
        return dt;
    }

    function getCalendarDaysAgo(dt, nowDate = new Date()) {
        if (!dt) return Infinity;
        const todayStart = new Date(nowDate.getFullYear(), nowDate.getMonth(), nowDate.getDate()).getTime();
        const targetStart = new Date(dt.getFullYear(), dt.getMonth(), dt.getDate()).getTime();
        return Math.round((todayStart - targetStart) / 86400000);
    }

    function resolveWindowStrings(cfg) {
        const today = getTodayIsoDate();
        const startIso = cfg.useToday ? today : cfg.startDate;
        const endIso = cfg.useToday ? today : cfg.endDate;
        return {
            startStr: isoToRuDate(startIso) + ' ' + cfg.startTime,
            endStr: isoToRuDate(endIso) + ' ' + cfg.endTime,
            startIso,
            endIso,
            startTime: cfg.startTime,
            endTime: cfg.endTime,
        };
    }

    const LIMITS = [
        ['maxAttempts', 'Попыток', 0, 100],
        ['timeLimitMinutes', 'Минут на попытку', 1, 1440],
        ['questionCount', 'Вопросов', 1, 2000],
    ];

    function validateWindowCfg(cfg, applying = false) {
        const { startStr, endStr } = resolveWindowStrings(cfg);
        const s = parseRuDateTime(startStr);
        const e = parseRuDateTime(endStr);
        if (!s || !e || ![cfg.startTime, cfg.endTime].every((t) => /^\d\d:\d\d$/.test(t)))
            return 'Заполните даты и время начала и окончания.';
        if (s >= e) return 'Крайний срок должен быть позже начала.';
        if (applying && e.getTime() <= Date.now()) return 'Крайний срок уже прошёл. Измените время в настройках.';
        for (const [key, label, min, max] of LIMITS) {
            const v = String(cfg[key] ?? '').trim();
            if (v && (!/^\d+$/.test(v) || Number(v) < min || Number(v) > max))
                return `${label} — введите целое число от ${min} до ${max}.`;
        }
        return RESULTS_VISIBILITY_OPTIONS.includes(cfg.resultsVisibility)
            ? ''
            : 'Укажите, что студент увидит после сдачи.';
    }

    function escapeHtml(str) {
        return String(str ?? '')
            .replace(/&/g, '&amp;')
            .replace(/</g, '&lt;')
            .replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;');
    }

    function normText(s) {
        return String(s ?? '')
            .normalize('NFKC')
            .replace(/[\u200b-\u200d\ufeff]/g, '')
            .toLowerCase()
            .replace(/ё/g, 'е')
            .replace(/[«»"'`()\[\]{}.,:;!?/\\_\u2012-\u2015\u2212-]+/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
    }

    function foldKazCyr(str) {
        return normText(str)
            .replace(/ә/g, 'а')
            .replace(/і/g, 'и')
            .replace(/ң/g, 'н')
            .replace(/ғ/g, 'г')
            .replace(/ү/g, 'у')
            .replace(/ұ/g, 'у')
            .replace(/қ/g, 'к')
            .replace(/ө/g, 'о')
            .replace(/һ/g, 'х');
    }

    function foldNameForCompare(str) {
        return foldKazCyr(str).replace(/[ьъ]/g, '');
    }

    function normalizeDash(str) {
        return String(str || '')
            .replace(/[\u2012\u2013\u2014\u2015\u2212]/g, '-')
            .replace(/\s+/g, ' ')
            .trim();
    }

    function stripMarkers(s) {
        let res = ` ${normText(s)} `;
        res = res
            .replace(/(?:^|\s)на\s+(русском|казахском)\s+языке(?=\s|$)/g, ' ')
            .replace(
                /(?:^|\s)([рp]\s*[оo]|[кқk]\s*[оo]|рус|каз|очное|заочка|сессия|экзамен|экз|тест|тесты|новый|обновленный|копия)(?=\s|$)/g,
                ' '
            )
            .replace(/(?:^|\s)20\d{2}(?=\s|$)/g, ' ')
            .replace(/(?:^|\s)год(?=\s|$)/g, ' ')
            .replace(/\s+/g, ' ')
            .trim();
        return res;
    }

    function levenshtein(a, b) {
        if (a === b) return 0;
        const m = a.length;
        const n = b.length;
        if (m === 0) return n;
        if (n === 0) return m;
        if (Math.abs(m - n) > 3) return 99;
        const dp = new Array(n + 1);
        for (let j = 0; j <= n; j++) dp[j] = j;
        for (let i = 1; i <= m; i++) {
            let prev = dp[0];
            dp[0] = i;
            for (let j = 1; j <= n; j++) {
                const tmp = dp[j];
                if (a[i - 1] === b[j - 1]) {
                    dp[j] = prev;
                } else {
                    dp[j] = 1 + Math.min(prev, dp[j], dp[j - 1]);
                }
                prev = tmp;
            }
        }
        return dp[n];
    }

    const STOP_WORDS = new Set(['и', 'в', 'на', 'по', 'для', 'с', 'о', 'об', 'к', 'из', 'от', 'рк', 'за', 'при']);
    const EPOCH_2025_TS = new Date(2025, 0, 1).getTime();

    function tokenize(s) {
        return normText(s)
            .split(' ')
            .filter((t) => (t.length >= 2 || /^\d+$/.test(t)) && !STOP_WORDS.has(t));
    }

    function tokenSimilarityFromTokens(qt, tt, ttSet) {
        if (!qt || qt.length === 0 || !tt || tt.length === 0) return 0;

        let matched = 0;
        for (let i = 0; i < qt.length; i++) {
            const q = qt[i];
            if (ttSet ? ttSet.has(q) : tt.includes(q)) {
                matched += 1;
                continue;
            }
            if (q.length < 4) continue;
            const qPre4 = q.slice(0, 4);
            let bestFuzzy = 0;
            for (let j = 0; j < tt.length; j++) {
                const t = tt[j];
                if (t.length >= 4 && t.startsWith(qPre4)) {
                    const dist = levenshtein(q, t);
                    if (dist <= 2) {
                        const w = dist === 1 ? 0.9 : 0.78;
                        if (w > bestFuzzy) bestFuzzy = w;
                    }
                }
            }
            matched += bestFuzzy;
        }

        const recall = matched / qt.length;
        const precision = matched / Math.max(qt.length, tt.length);
        return Math.round((recall * 0.72 + precision * 0.28) * 100);
    }

    // Поля, которые видны и в Excel, и в выпадающем списке UTS.
    function cleanText(value) {
        return String(value ?? '')
            .normalize('NFC')
            .replace(/[\u200b-\u200d\ufeff]/g, '')
            .replace(/\s+/g, ' ')
            .trim();
    }

    function testKey(test) {
        return JSON.stringify([cleanText(test.title), cleanText(test.type), Number(test.questions)]);
    }

    function validTest(t) {
        return (
            t &&
            typeof t.title === 'string' &&
            cleanText(t.title) &&
            !isForbiddenTest(t) &&
            Number.isSafeInteger(t.questions) &&
            t.questions > 0 &&
            t.status === 'Готов'
        );
    }

    function cleanDictionary(raw) {
        const result = Object.create(null);
        if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return result;
        for (const [k, v] of Object.entries(raw)) {
            const parts = k.split('||');
            if (
                parts.length !== 3 ||
                !parts[0] ||
                !['RU', 'KK', 'ANY'].includes(parts[1]) ||
                (parts[2] &&
                    !/^(?:OP|GR):[\p{L}\d ]+$/u.test(parts[2]) &&
                    !SPECIALTY_DEFS.some((d) => d.code === parts[2])) ||
                !v ||
                typeof v.title !== 'string' ||
                !v.title.trim() ||
                isForbiddenTest(v) ||
                !Number.isSafeInteger(Number(v.questions)) ||
                Number(v.questions) < 1 ||
                (v.originalSubject && normText(v.originalSubject) !== parts[0])
            )
                continue;
            result[k] = {
                title: v.title.trim(),
                type: v.type,
                questions: Number(v.questions),
                discipline: cleanText(v.discipline),
                lang: cleanText(v.lang),
                author: cleanText(v.author),
                ...(Number.isSafeInteger(v.equivalents) && v.equivalents > 1 ? { equivalents: v.equivalents } : {}),
                originalSubject: cleanText(v.originalSubject || parts[0]),
                specialtyCode: parts[2],
                savedAt: cleanText(v.savedAt),
                pinned: v.pinned === true,
                choices: Number.isSafeInteger(v.choices) && v.choices > 0 ? v.choices : 1,
                changes: Number.isSafeInteger(v.changes) && v.changes > 0 ? v.changes : 0,
                previous: Array.isArray(v.previous)
                    ? v.previous
                          .filter((x) => typeof x === 'string')
                          .slice(0, 3)
                          .map((x) => cleanText(x).slice(0, 280))
                    : [],
            };
        }
        return result;
    }

    // Не подставляем номера колонок наугад. У короткого экспорта нет «Автора».
    function sheetRows(sheet) {
        if (!sheet?.['!ref']) return [];
        const range = XLSX.utils.decode_range(sheet['!ref']);
        if ((range.e.r - range.s.r + 1) * (range.e.c - range.s.c + 1) > 2000000)
            throw Error('Слишком большой диапазон Excel. Оставьте в файле только таблицу с данными.');
        return XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: false, blankrows: true });
    }

    function bankHeader(row) {
        const names = row.map(normText);
        return ['тест', 'тип', 'дисциплина', 'язык', 'вопросов', 'статус'].every((x) => names.includes(x));
    }

    function parseTestBankWorkbook(wb) {
        const matches = [];
        for (const [idx, name] of wb.SheetNames.entries()) {
            if (wb.Workbook?.Sheets?.[idx]?.Hidden) continue;
            const rows = sheetRows(wb.Sheets[name]);
            const pos = rows.findIndex(bankHeader);
            if (pos >= 0) matches.push({ rows, pos, sheet: wb.Sheets[name] });
        }
        if (matches.length !== 1)
            throw Error(
                matches.length
                    ? 'Найдено несколько банков. Оставьте один актуальный лист.'
                    : 'Нет заголовков банка UTS. Проверьте, что это выгрузка банка тестов.'
            );
        const { rows, pos, sheet } = matches[0];
        const base = XLSX.utils.decode_range(sheet['!ref']).s;
        const keys = rows[pos].map(normText);
        const index = (label) => {
            const c = keys.indexOf(label);
            if (c !== keys.lastIndexOf(label)) throw Error('Повтор столбца «' + label + '».');
            return c;
        };
        const [title, type, disc, lang, q, qual, status, author, count, updated] = [
            'тест',
            'тип',
            'дисциплина',
            'язык',
            'вопросов',
            'качество',
            'статус',
            'автор',
            'назначений',
            'изменен',
        ].map(index);
        const out = [];
        for (let r = pos + 1; r < rows.length; r++) {
            const row = rows[r];
            let updatedRaw = cleanText(row[updated]);
            const dateCell =
                updated < 0 ? null : sheet[XLSX.utils.encode_cell({ r: r + base.r, c: updated + base.c })];
            if (dateCell?.t === 'n') {
                const d = XLSX.SSF.parse_date_code(dateCell.v, { date1904: !!wb.Workbook?.WBProps?.date1904 });
                if (d) updatedRaw = pad2(d.d) + '.' + pad2(d.m) + '.' + d.y + ' ' + pad2(d.H) + ':' + pad2(d.M);
            }
            const test = {
                title: String(row[title] ?? '').trim(),
                type: cleanText(row[type]),
                discipline: cleanText(row[disc]),
                lang: cleanText(row[lang]),
                questions: Number(cleanText(row[q]).replace(/\s/g, '')),
                quality: Number(row[qual]) || 0,
                status: normText(row[status]) === 'готов' ? 'Готов' : '',
                author: cleanText(row[author]),
                assignments: Number(row[count]) || 0,
                updatedRaw,
                updatedTs: parseRuDateTime(updatedRaw)?.getTime() || 0,
            };
            if (validTest(test)) out.push(test);
        }
        return out;
    }
    function extractAfterLabel(text, labelRe) {
        const m = labelRe.exec(text);
        if (!m) return '';
        return text
            .slice(m.index + m[0].length)
            .replace(/^[\s:._-]+/, '')
            .trim();
    }

    const COMBINED_MODULE_GROUPS = [
        {
            headerRe:
                /(?:модул[а-яёәіңғүұқөһa-z0-9]*\s+социально[-\s]+политическ|социально[-\s]+политическ[а-яёәіңғүұқөһa-z0-9]*\s+модул|әлеуметтік[-\s]+саяси\s+білім)/i,
            genericParenRe: /^(?:мспз|ро|ко)$/i,
            subs: [
                { re: /социологи|әлеуметтану/i, name: 'Модуль социально-политических знаний (социология)' },
                { re: /политологи|саясаттану/i, name: 'Модуль социально-политических знаний (политология)' },
                { re: /культурологи|мәдениеттану/i, name: 'Модуль социально-политических знаний (культурология)' },
                { re: /психологи/i, name: 'Модуль социально-политических знаний (психология)' },
            ],
        },
        {
            headerRe:
                /(?:модул[а-яёәіңғүұқөһa-z0-9]*\s+междисциплинарн|междисциплинарн[а-яёәіңғүұқөһa-z0-9]*\s+(?:образовательн[а-яёәіңғүұқөһa-z0-9]*\s+)?модул|пәнаралық\s+білім)/i,
            genericParenRe: null,
            subs: [
                {
                    re: /экологи|безопасност[а-яёәіңғүұқөһa-z0-9]*\s+жизнедеятельност|тіршілік\s+қауіпсіздіг/i,
                    name: 'Модуль междисциплинарных знаний (основы экологии и безопасность жизнедеятельности)',
                },
                {
                    re: /основы\s+экономик|экономик[а-яёәіңғүұқөһa-z0-9]*[\s,]+предпринимательств|лидерств[а-яёәіңғүұқөһa-z0-9]*\s+и\s+инновац|экономика[а-яёәіңғүұқөһa-z0-9]*[\s,]+(?:және\s+)?кәсіпкерлік|көшбасшылық\s+және\s+инновац/i,
                    name: 'Модуль междисциплинарных знаний (основы экономики, предпринимательства, лидерства и инноваций)',
                },
                {
                    re: /основы\s+прав|антикоррупционн|сыбайлас\s+жемқорлық/i,
                    name: 'Основы права и антикоррупционной культуры',
                },
                {
                    re: /метод[а-яёәіңғүұқөһa-z0-9]*\s+научн[а-яёәіңғүұқөһa-z0-9]*\s+исследован|ғылыми\s+зерттеу\s+әдістер/i,
                    name: 'Методы научных исследований',
                },
                {
                    re: /финансов[а-яёәіңғүұқөһa-z0-9]*\s+грамотност|қаржылық\s+сауаттылық/i,
                    name: 'Основы финансовой грамотности',
                },
            ],
        },
    ];

    function expandCombinedSubjectCell(rawCell) {
        const cleaned = String(rawCell || '')
            .replace(/\s+/g, ' ')
            .trim();
        if (!cleaned) return [];

        for (const group of COMBINED_MODULE_GROUPS) {
            if (!group.headerRe.test(cleaned)) continue;
            const hits = group.subs.filter((s) => s.re.test(cleaned));
            if (hits.length >= 2) {
                return hits.map((h) => h.name);
            }
            // Если состав не указан, не добавляем отсутствующие дисциплины.
            return [cleaned];
        }
        return [cleaned];
    }

    function normalizeSheetSubjects(subjects) {
        const byName = new Map();
        for (const sub of subjects || []) {
            if (!sub?.raw) continue;
            const expanded = expandCombinedSubjectCell(sub.raw);
            for (const raw of expanded) {
                const key = normText(raw);
                if (!key) continue;
                const prior = byName.get(key);
                if (prior) {
                    if (prior.semester !== sub.semester || prior.course !== sub.course) prior.repeat = true;
                    continue;
                }
                byName.set(key, { ...sub, raw, splitFrom: sub.splitFrom || (expanded.length > 1 ? sub.raw : '') });
            }
        }
        return Array.from(byName.values());
    }

    const nameLabel =
        /(?:аты[\s–-]*ж[өо]н[іи]|ф\.?\s*и\.?\s*о\.?|nam[eе])(?:\s*\/\s*(?:ф\.?\s*и\.?\s*о\.?|nam[eе]))*(?=[\s._:/-]|$)/iu;
    const langLabel = /язык\s+обучения|языковое\s+отделение|оқыту\s+тілі|оқу\s+тілі|language of instruction/i;
    const progLabel =
        /образовательная\s+программа|specialty|специальность|білім беру бағдарламасы(?: бойынша)?|мамандығы/i;
    const fieldText = (line, re) => cleanText(extractAfterLabel(line, re).replace(/_/g, ' '));

    // Сокращённый транскрипт без заголовков. Номер в первом столбце
    // может идти с пропусками, когда из книги удалили сданные предметы.
    function transcriptRow(row) {
        return (
            /^\d{1,4}[.)]?$/.test(cleanText(row[0])) &&
            /^[1-9]$/.test(cleanText(row[1])) &&
            /^(?:[1-9]|1\d)$/.test(cleanText(row[2])) &&
            /\p{L}/u.test(cleanText(row[3])) &&
            !/^#/.test(cleanText(row[3]))
        );
    }
    function firstTranscriptRow(rows) {
        const first = rows.findIndex(transcriptRow);
        if (first < 1) return -1;
        const meta = rows.slice(0, first).map((row) => row.join(' '));
        if (
            !meta.some((s) => nameLabel.test(s)) ||
            !meta.some((s) => /транскрипт|transcript/i.test(s)) ||
            !meta.some((s) => progLabel.test(s) || langLabel.test(s))
        )
            return -1;
        const data = rows.slice(first).filter(transcriptRow);
        if (
            data.length < 2 &&
            !data[0].some((c) => /^(?:ютс|uts)$/i.test(cleanText(c))) &&
            !(meta.some((s) => progLabel.test(s)) && meta.some((s) => langLabel.test(s)))
        )
            return -1;
        return first;
    }
    function parseTranscriptSheet(sheet, sheetName, allowChoice) {
        const rows = sheetRows(sheet);
        if (!rows.length) return null;
        if (rows.some(bankHeader)) throw Error('Это банк тестов. Загрузите его через «Банк и словарь».');
        const discRe =
            /^(?:наименование дисциплин[ы]?|название дисциплины|дисциплина|предмет|пәннің атауы|пән атауы|пән|course title|subject|discipline)(?: |$)/i;
        const header = rows.findIndex((row) => row.some((c) => discRe.test(normText(c))));
        const noHeader = header === -1;
        const start = noHeader ? firstTranscriptRow(rows) : header + 1;
        if (start < 0) return null;
        const columns = noHeader ? [] : rows[header].map(normText);
        const disc = noHeader ? 3 : columns.findIndex((c) => discRe.test(c));
        const course = noHeader ? 1 : columns.findIndex((c) => /^(курс|course|year)$/.test(c));
        const term = noHeader ? 2 : columns.findIndex((c) => /^(семестр|semester|терм)$/.test(c));
        let excelLang = '',
            excelSpecialty = '',
            excelFaculty = '';
        const names = new Set();
        let nameRows = 0;
        for (const row of rows.slice(0, noHeader ? start : header)) {
            const line = row
                .map((v) => String(v ?? '').trim())
                .filter(Boolean)
                .join(' ');
            if (nameLabel.test(line)) {
                nameRows++;
                const tail = extractAfterLabel(line, nameLabel).replace(/^[\s/._-]+/, '');
                for (const part of tail.split(/\r?\n|;/)) {
                    const value = cleanText(part.replace(/^\d+[.)]\s*/, '').replace(/_/g, ' '));
                    if (value.length >= 3) names.add(value);
                }
            }
            if (/факультет|faculty|факултеті/i.test(line))
                excelFaculty = fieldText(line, /faculty/i.test(line) ? /faculty/i : /факультет|факултеті/i);
            if (langLabel.test(line)) {
                const tail = normText(fieldText(line, langLabel));
                const kk = /(?:^|\s)(?:[кқ]о|kk|kz|каз|қаз|kaz|казах\S*|қазақ\S*|kazakh)(?=\s|$)/i.test(tail),
                    ru = /(?:^|\s)(?:ро|ru|рус\S*|rus\S*|орыс\S*)(?=\s|$)/i.test(tail);
                excelLang = kk === ru ? '' : kk ? 'KK' : 'RU';
            }
            if (progLabel.test(line)) {
                const last = Array.from(line.matchAll(new RegExp(progLabel.source, 'gi'))).pop();
                excelSpecialty = cleanText(
                    line
                        .slice(last.index + last[0].length)
                        .replace(/_/g, ' ')
                        .replace(/^[\s:./-]+/, '')
                );
            }
        }
        const subjects = [];
        for (let n = start; n < rows.length; n++) {
            const row = rows[n];
            const raw = cleanText(row[disc]);
            if (row.some((c) => nameLabel.exec(cleanText(c))?.index === 0))
                throw Error('Несколько блоков ФИО на листе «' + sheetName + '». Разделите их на отдельные листы.');
            if (noHeader && !transcriptRow(row)) continue;
            if (
                !raw ||
                (discRe.test(normText(raw)) && normText(raw) === columns[disc]) ||
                /^(?:буквенная|в баллах|в процентах|традиционная|итого|всего|gpa|декан|ректор|подпись|дата|м п|секретарь|исполнитель|барлығы)(?:\s|$)/.test(
                    normText(raw)
                ) ||
                !/\p{L}/u.test(raw) ||
                /^#/.test(raw)
            )
                continue;
            subjects.push({
                raw,
                course: cleanText(row[course]),
                semester: cleanText(row[term]),
                sourceRow: n + XLSX.utils.decode_range(sheet['!ref']).s.r + 1,
            });
        }
        if (!subjects.length) return null;
        if (names.size > 1 && (!allowChoice || nameRows !== 1))
            throw Error('На листе «' + sheetName + '» несколько ФИО. Укажите одного студента на лист.');
        const fallback = /^(?:лист|sheet)\s*\d*$/i.test(sheetName) ? '' : cleanText(sheetName);
        const studentName = names.size > 1 ? '' : Array.from(names)[0] || fallback;
        return {
            sheetName,
            noHeader,
            studentName,
            studentNames: names.size > 1 ? Array.from(names) : [studentName],
            nameFromTab: !names.size,
            excelLang,
            excelSpecialty,
            excelFaculty,
            subjects: normalizeSheetSubjects(subjects),
            done: false,
        };
    }

    function parseTranscriptWorkbook(wb, allowChoice = false) {
        const sheets = [];
        const skipped = [];
        for (const [i, name] of wb.SheetNames.entries()) {
            if (wb.Workbook?.Sheets?.[i]?.Hidden) {
                skipped.push(name + ' (скрыт)');
                continue;
            }
            const sheet = wb.Sheets[name];
            const parsed = parseTranscriptSheet(sheet, name, allowChoice);
            if (parsed) sheets.push(parsed);
            else if (Object.keys(sheet || {}).some((k) => !k.startsWith('!') && cleanText(sheet[k]?.v)))
                skipped.push(name);
        }
        Object.defineProperty(sheets, 'skipped', { value: skipped });
        return sheets;
    }
    // -------------------- UTS Page Context & Existing Assignments --------------------

    function detectLangFromText(opText, groupText, excelLang) {
        if (opText) {
            const suffix = /\((russian|русский|kazakh|казахский|қазақша|қазақ|ро|[кқ]о)\)\s*$/i.exec(opText);
            if (suffix) return { lang: /^(russian|русский|ро)$/i.test(suffix[1]) ? 'RU' : 'KK', source: 'ОП' };
            if (/(?:^|[\s(,])(russian|русск[а-яёәіңғүұқөһa-z0-9]*)(?=$|[\s),])/i.test(opText))
                return { lang: 'RU', source: 'ОП' };
            if (
                /(?:^|[\s(,])(kazakh|казахск[а-яёәіңғүұқөһa-z0-9]*|қазақ[а-яёәіңғүұқөһa-z0-9]*)(?=$|[\s),])/i.test(
                    opText
                )
            )
                return { lang: 'KK', source: 'ОП' };
        }
        if (groupText) {
            const prefix = groupText.split(/[-\s]/)[0].trim();
            if (/[кқ]$/i.test(prefix)) return { lang: 'KK', source: `группа (${groupText})` };
            if (/р$/i.test(prefix)) return { lang: 'RU', source: `группа (${groupText})` };
        }
        if (excelLang === 'RU' || excelLang === 'KK') {
            return { lang: excelLang, source: 'Excel' };
        }
        return { lang: '', source: '' };
    }

    const programs = new Map();
    const knownGroups = new Map();
    function programKey(value) {
        return normText(value)
            .replace(/[^\p{L}\d ]/gu, ' ')
            .replace(/\s+/g, ' ')
            .trim();
    }
    function programFrom(value, group = '', register = true) {
        const raw = cleanText(value).replace(
            /\s*\((?:russian|kazakh|русский|казахский|қазақша|қазақ|ро|[кқ]о)\)\s*$/i,
            ''
        );
        const id = raw.match(/^\d+\p{L}\d{3,}(?:[-–]\d+)?(?=[\s:]|$)/iu)?.[0];
        const label = cleanText(raw.slice(id?.length || 0).replace(/^[-–:\s]+/, '')) || raw;
        const key = programKey(label);
        if (!key || !/\p{L}/u.test(key)) return null;
        const families = SPECIALTY_DEFS.filter((d) => d.opRe.test(label));
        const family = families.length === 1 ? families[0].code : '';
        const code = 'OP:' + key;
        const def = {
            code,
            label,
            family,
            markers: [key, id && programKey(id), programKey(group)].filter((v) => v && v.length >= 3),
        };
        if (register) programs.set(code, def);
        return def;
    }
    function specialtyOptions() {
        return [...programs.values(), ...SPECIALTY_DEFS];
    }
    function detectSpecialty(opText, groupText, excelSpecialty, excelFaculty) {
        const op = String(opText || '').trim();
        const grp = String(groupText || '').trim();
        const ex = String(excelSpecialty || '').trim();
        const fac = String(excelFaculty || '').trim();

        const groupKey = programKey(grp);
        const file = programFrom(ex);
        const site = programFrom(op, grp);
        if (site) {
            if (groupKey) {
                const previous = knownGroups.get(groupKey);
                knownGroups.set(groupKey, previous === undefined || previous?.code === site.code ? site : null);
            }
            return { def: site, source: 'ОП' };
        }
        if (groupKey && knownGroups.get(groupKey)) return { def: knownGroups.get(groupKey), source: 'группа' };
        if (file) return { def: file, source: 'Excel' };
        if (groupKey) {
            const prefix = grp.split(/[-–\s\d]/)[0];
            const legacy = SPECIALTY_DEFS.filter((d) => {
                const match = grp.match(d.grpRe);
                return match && /^[ркқ]?$/i.test(prefix.slice(match[0].length));
            });
            if (legacy.length === 1) return { def: legacy[0], source: 'группа' };
            const def = { code: 'GR:' + groupKey, label: 'Группа ' + grp, markers: [groupKey] };
            programs.set(def.code, def);
            return { def, source: 'группа' };
        }
        if (fac && /юридическ/i.test(fac)) {
            const lawDef = SPECIALTY_DEFS.find((d) => d.code === 'LAW');
            if (lawDef) return { def: lawDef, source: 'Excel (факультет)' };
        }
        return { def: null, source: '' };
    }

    function isAssignmentDetailPathname(pathname) {
        return /^\/home\/tests\/assignments\/(?!student\/)[^/]+$/i.test(String(pathname || ''));
    }

    function readStudentPageContext(excelSheet) {
        const pathname = window.location.pathname || '';
        const isStudentPageUrl = isStudentPath(pathname);
        const groupTag = isStudentPageUrl
            ? document.querySelector('.ant-tag span[aria-label="team"]')?.closest('.ant-tag')
            : null;
        const heading =
            groupTag?.closest('.ant-space')?.querySelector('h3.ant-typography') ||
            document.querySelector('main h3.ant-typography,.ant-layout-content h3.ant-typography,h3.ant-typography');
        const studentName = isStudentPageUrl ? cleanText(heading?.textContent) : '';
        const groupName = cleanText(groupTag?.textContent);
        const opText = isStudentPageUrl ? descriptionValue('Образовательная программа') : '';
        const isStudentPage = isStudentPageUrl;
        const isDifferentStudent =
            !isStudentPage ||
            !studentName ||
            Boolean(excelSheet && !isSheetOpenOnPage(excelSheet, { isStudentPage, studentName, groupName }));

        const siteLangInfo = detectLangFromText(opText, groupName, '');
        const langInfo = isDifferentStudent
            ? detectLangFromText('', '', excelSheet ? excelSheet.excelLang : '')
            : siteLangInfo.lang
              ? siteLangInfo
              : detectLangFromText('', '', excelSheet ? excelSheet.excelLang : '');
        const specInfo = isDifferentStudent
            ? detectSpecialty(
                  '',
                  '',
                  excelSheet ? excelSheet.excelSpecialty : '',
                  excelSheet ? excelSheet.excelFaculty : ''
              )
            : detectSpecialty(
                  opText,
                  groupName,
                  excelSheet ? excelSheet.excelSpecialty : '',
                  excelSheet ? excelSheet.excelFaculty : ''
              );

        return {
            isStudentPage,
            isAssignmentDetailPage: isAssignmentDetailPathname(pathname),
            studentName,
            groupName,
            opText,
            siteLang: siteLangInfo.lang,
            siteLangSource: siteLangInfo.source,
            lang: langInfo.lang,
            langSource: langInfo.source,
            specialty: specInfo.def,
            specSource: specInfo.source,
        };
    }

    function readExistingAssignmentsOnPage(onlyTable = null) {
        if (!isStudentPath()) return [];
        const tables = onlyTable ? [onlyTable] : document.querySelectorAll('.ant-table table');
        const records = [];
        for (const table of tables) {
            const headers = Array.from(table.querySelectorAll('thead th')).map((th) =>
                th.textContent.trim().toLowerCase()
            );
            const nameIdx = headers.findIndex((h) => h.includes('назначение'));
            const howIdx = headers.findIndex((h) => h.includes('как назначен'));
            const openingIdx = headers.findIndex((h) => /открытие|дата начала|^начало/.test(h));
            const deadlineIdx = headers.findIndex((h) => h.includes('дедлайн'));
            const stageIdx = headers.findIndex((h) => h.includes('этап'));
            const statusIdx = headers.findIndex((h) => h.includes('состояние'));
            const percentIdx = headers.findIndex((h) => h === '%' || h.includes('%'));
            const attemptsIdx = headers.findIndex((h) => /попыт/.test(h));
            if (nameIdx === -1 || statusIdx === -1 || howIdx === -1 || !isElementVisible(table)) continue;

            const rows = table.querySelectorAll('tbody tr.ant-table-row, tbody tr[data-row-key]');
            for (const tr of rows) {
                if (
                    tr.classList.contains('ant-table-measure-row') ||
                    tr.classList.contains('ant-table-placeholder')
                ) {
                    continue;
                }
                const cells = tr.children;
                if (!cells || cells.length <= Math.max(nameIdx, statusIdx)) continue;

                const howAssigned = howIdx !== -1 && cells[howIdx] ? (cells[howIdx].textContent || '').trim() : '';
                if (loadCfg().personalOnly && !/^лично$/i.test(cleanText(howAssigned))) continue;

                const nameCell = cells[nameIdx];
                if (typeof nameCell.querySelectorAll === 'function') {
                    const tagEls = nameCell.querySelectorAll('.ant-tag');
                    let hasForbiddenTag = false;
                    for (const tagEl of tagEls) {
                        if (FORBIDDEN_TEST_TYPE_RE.test(normText(tagEl.textContent || ''))) {
                            hasForbiddenTag = true;
                            break;
                        }
                    }
                    if (hasForbiddenTag) continue;
                }
                let statusText = '';
                if (typeof cells[statusIdx].querySelectorAll === 'function') {
                    const statusTags = Array.from(cells[statusIdx].querySelectorAll('.ant-tag'))
                        .map((t) => (t.textContent || '').replace(/\s+/g, ' ').trim())
                        .filter(Boolean);
                    if (statusTags.length > 0) {
                        statusText = statusTags.join(' · ');
                    }
                }
                if (!statusText) {
                    statusText = (cells[statusIdx].textContent || '').replace(/\s+/g, ' ').trim();
                }
                const stageText =
                    stageIdx !== -1 && cells[stageIdx]
                        ? (cells[stageIdx].textContent || '').replace(/\s+/g, ' ').trim()
                        : '';
                const percentRaw =
                    percentIdx !== -1 && cells[percentIdx] ? (cells[percentIdx].textContent || '').trim() : '';
                const percentText = /\d/.test(percentRaw) ? percentRaw : '';
                const cellTime = (i) =>
                    cleanText(cells[i]?.textContent).replace(
                        /^(\d{2}\.\d{2}\.\d{4})\s*(\d{2}:\d{2})(?::00)?$/,
                        '$1 $2'
                    );
                const openingRaw = cellTime(openingIdx),
                    deadlineRaw = cellTime(deadlineIdx);
                const deadlineDt = parseRuDateTime(deadlineRaw);
                const daysAgo = getCalendarDaysAgo(deadlineDt);
                const isRecentMissed =
                    /^лично$/i.test(howAssigned) &&
                    /пропущено/i.test(statusText) &&
                    !isExistingBlockingStatus(statusText, stageText) &&
                    daysAgo >= 0 &&
                    daysAgo <= 2;

                const linkEl = nameCell.querySelector('a[href*="/home/tests/assignments/"]');
                const assignmentHref = linkEl ? (linkEl.getAttribute('href') || '').trim() : '';

                const assignmentTitle = cleanText(linkEl?.textContent || nameCell.innerText?.split('\n')[0]);
                const discipline = cleanText(nameCell.querySelector('.ant-typography-secondary')?.textContent);
                const normTitle = normText(assignmentTitle);
                const suffix = normText(loadCfg().titleSuffix);
                const normTitleNoSuffix =
                    suffix && normTitle.endsWith(' ' + suffix)
                        ? normTitle.slice(0, -suffix.length - 1)
                        : normTitle.replace(/\s+академическ\S*\s+долг\S*$/i, '').trim();
                const normDiscipline = normText(discipline);
                const discParenMatch = /\(([^)]+)\)/.exec(discipline || '');
                const discParenInside = discParenMatch ? normText(discParenMatch[1]) : '';
                const usedText = cleanText(cells[attemptsIdx]?.textContent);
                const attempts = /^(\d+)\s*\/\s*(\d+|∞)$/.exec(usedText);
                records.push({
                    attempts: attempts ? { used: Number(attempts[1]), limit: attempts[2] } : null,
                    rowKey: tr.getAttribute('data-row-key') || assignmentHref,
                    recordIndex: records.length,
                    status: statusText,
                    stage: stageText,
                    percentText,
                    howAssigned,
                    openingRaw,
                    deadlineRaw,
                    deadlineTs: deadlineDt ? deadlineDt.getTime() : 0,
                    daysAgo,
                    isRecentMissed,
                    assignmentHref,
                    assignmentTitle,
                    normTitle,
                    normTitleNoSuffix,
                    normDiscipline,
                    discParenInside,
                });
            }
            if (records.length > 0) break;
        }
        return records;
    }

    function findExistingInfoForMatch(test, subjectRaw, records, studentLang = '') {
        const query = subjectKey(subjectRaw);
        const title = subjectKey(test?.title);
        const targetStream = extractTitleStreamLang(test?.title) || studentLang;
        const variantKey = (value) =>
            (value.match(/(?:^|\s)(?:\d+|общая часть|особенная часть|магистр\S*|профессиональн\S*)(?=\s|$)/g) || [])
                .map((v) => v.trim())
                .join(' ');
        const variant = variantKey(title || query);
        let best = null,
            priority = -1;
        for (const rec of records || []) {
            if (!rec.status || /отменен|отменён/i.test(rec.status)) continue;
            const stream = extractTitleStreamLang(rec.normTitleNoSuffix);
            const conflict =
                stream && targetStream && stream !== 'ANY' && targetStream !== 'ANY' && stream !== targetStream;
            const existing = subjectKey(rec.normTitleNoSuffix);
            if (!existing || variant !== variantKey(existing)) continue;
            const exact = !conflict && Boolean(title && title === existing);
            const disc = subjectKey(rec.normDiscipline);
            const bySubject =
                !conflict &&
                (existing === query ||
                    (!test && disc && disc === query) ||
                    (!test && /модул/.test(disc) && subjectKey(rec.discParenInside) === query));
            if (!exact && !bySubject) continue;
            const canMove = Boolean(
                rec.isRecentMissed &&
                /^лично$/i.test(rec.howAssigned) &&
                normText(test?.title || subjectRaw) === rec.normTitleNoSuffix &&
                rec.assignmentHref
            );
            const p = isExistingBlockingStatus(rec.status, rec.stage)
                ? 5
                : canMove
                  ? 4
                  : /сдано/i.test(rec.status)
                    ? 3
                    : 1;
            if (!best || p > priority || (p === priority && rec.deadlineTs > best.deadlineTs)) {
                best = { ...rec, isRecentMissed: canMove };
                priority = p;
            }
        }
        return best;
    }

    function similarAssignment(test, raw, records) {
        if (!test) return null;
        const names = [raw, test.title, test.discipline].map(subjectKey).filter(Boolean);
        const sets = names.map((n) => new Set(tokenize(n).filter((w) => w.length >= 4)));
        let best = null,
            high = 0;
        for (const rec of records) {
            if (!isExistingBlockingStatus(rec.status, rec.stage)) continue;
            for (const key of [rec.normTitleNoSuffix, rec.normDiscipline]) {
                const name = subjectKey(key);
                if (!name) continue;
                const words = new Set(tokenize(name).filter((w) => w.length >= 4));
                const score = names.includes(name)
                    ? 1
                    : Math.max(
                          ...sets.map((set) => {
                              const shared = [...set].filter((w) => words.has(w));
                              if (
                                  shared.length < 2 &&
                                  !(
                                      shared.length === 1 &&
                                      shared[0].length >= 7 &&
                                      Math.min(set.size, words.size) === 1
                                  )
                              )
                                  return 0;
                              return (2 * shared.length) / (set.size + words.size);
                          })
                      );
                if (score >= 0.5 && score > high) {
                    high = score;
                    best = rec;
                }
            }
        }
        return best;
    }

    const KEY_FREQUENCY = 'uts_batch_frequency_v1';
    let frequencyCache = null;
    function frequencyKey(raw, lang, spec, t) {
        return JSON.stringify([
            normText(raw),
            lang,
            spec?.code || '',
            testKey(t),
            normText(t.discipline),
            normText(t.lang),
            normText(t.author),
        ]);
    }
    function noteChoice(raw, lang, spec, test) {
        const counts = gmGet(KEY_FREQUENCY, {});
        const key = frequencyKey(raw, lang, spec, test);
        counts[key] = (Number(counts[key]) || 0) + 1;
        gmSet(KEY_FREQUENCY, counts);
        frequencyCache = counts;
        matchMemo.map.clear();
    }
    function preferredAuthor(value) {
        let tag = 14695981039346656037n;
        for (const c of normText(value)) tag = BigInt.asUintN(64, (tag ^ BigInt(c.codePointAt(0))) * 1099511628211n);
        return tag === 10526080397948608583n;
    }
    function preference(raw, lang, spec, t, prep) {
        frequencyCache ??= gmGet(KEY_FREQUENCY, {});
        const group = prep.keyIndex.get(testKey(t));
        const item = group?.length > 1 ? equivalentTest(group) : t;
        if (!item) return { bonus: 0, note: '' };
        const count = Number(frequencyCache[frequencyKey(raw, lang, spec, item)]) || 0;
        const author = preferredAuthor(item.author) ? 30 : 0;
        const usage = Math.min(15, count * 3);
        return {
            bonus: author + usage,
            note: [author ? 'Автор +30' : '', count ? 'Выбирали ' + count + ' раз · +' + usage : '']
                .filter(Boolean)
                .join(' · '),
        };
    }

    // -------------------- Smart Matching Engine --------------------

    function extractTitleStreamLang(titleRaw) {
        const title = ` ${normText(titleRaw)} `;
        const hasRu = /(?:^|\s)([рp]\s*[оo]|рус|на\s+русском\s+языке|русское\s+обучение)(?=\s|$)/.test(title);
        const hasKk = /(?:^|\s)([кқk]\s*[оo]|каз|на\s+казахском\s+языке)(?=\s|$)/.test(title);
        if (hasRu && hasKk) return 'ANY';
        if (hasRu) return 'RU';
        if (hasKk) return 'KK';
        return '';
    }

    function inferTestStreamLang(test) {
        const fromTitle = extractTitleStreamLang(test.title);
        if (fromTitle) return fromTitle;

        const l = String(test.lang || '').toLowerCase();
        if (l.includes('рус')) return 'RU';
        if (l.includes('каз') || l.includes('қаз')) return 'KK';
        if (l.includes('анг') || l.includes('нем') || l === '') return 'ANY';
        return 'ANY';
    }

    function isForeignLanguageQuery(normQ) {
        return /иностранн[а-яёәіңғүұқөһa-z0-9]*\s+язык|английск|english|немецк|deutsch/.test(normQ);
    }

    function buildDictKey(normSubj, lang, specCode) {
        return `${normSubj}||${lang || 'ANY'}||${specCode || ''}`;
    }

    function lookupDictionary(rawSubject, lang, specialty, dict) {
        const normSubj = normText(rawSubject);
        const specCode = specialty ? specialty.code : '';
        const keys = [];
        if (specCode) {
            keys.push(buildDictKey(normSubj, lang, specCode));
            keys.push(buildDictKey(normSubj, 'ANY', specCode));
            if (specialty.family)
                keys.push(
                    buildDictKey(normSubj, lang, specialty.family),
                    buildDictKey(normSubj, 'ANY', specialty.family)
                );
        }
        keys.push(buildDictKey(normSubj, lang, ''));
        keys.push(buildDictKey(normSubj, 'ANY', ''));

        for (const k of keys) {
            if (dict[k]) return { key: k, entry: dict[k] };
        }
        return null;
    }

    function tokenIndexKey(tok) {
        return tok.length >= 4 ? tok.slice(0, 4) : tok;
    }

    function getPreparedBank(bank) {
        if (!Array.isArray(bank) || bank.length === 0) {
            return {
                keyIndex: new Map(),
                ready: [],
                eligible: [],
                prefixIndex: new Map(),
                exactIndex: new Map(),
            };
        }
        if (preparedBankCache.ref === bank && preparedBankCache.data) {
            return preparedBankCache.data;
        }

        const keyIndex = new Map();
        const ready = [];
        const eligible = [];
        const prefixIndex = new Map();
        const exactIndex = new Map();

        const addToMap = (map, key, idx) => {
            if (!key) return;
            let arr = map.get(key);
            if (!arr) {
                arr = [];
                map.set(key, arr);
            }
            if (arr[arr.length - 1] !== idx) arr.push(idx);
        };

        for (let i = 0; i < bank.length; i++) {
            const t = bank[i];
            if (!validTest(t)) continue;
            const key = testKey(t);
            if (!keyIndex.has(key)) keyIndex.set(key, []);
            keyIndex.get(key).push(t);

            const normTitleRaw = normText(t.title);
            const normDisc = normText(t.discipline);
            const testStream = inferTestStreamLang(t);

            ready.push({
                test: t,
                normTitle: normTitleRaw,
                normDisc,
                hay: `${normTitleRaw} ${normDisc} ${normText(t.author)}`,
                testStream,
                qBonus: Math.min(t.questions, 400) / 100,
            });

            const titleStream = extractTitleStreamLang(t.title);
            const normTitlePadded = ` ${normTitleRaw} `;
            const strippedTitle = stripMarkers(t.title);
            const discTokens = tokenize(normDisc);
            const titleTokens = tokenize(strippedTitle);
            const parenMatch = /\(([^)]+)\)/.exec(t.discipline || '');
            const discParenInside = parenMatch ? normText(parenMatch[1]) : '';

            const hasCopyOrRk = /(?:^|\s)(копия|рк\s*1|рк\s*2|срез)(?=\s|$)/.test(normTitlePadded);
            let staticBonus = 0;
            if (/^\d+\.\s/.test(t.title) || t.questions <= 40) staticBonus -= 60;
            if (hasCopyOrRk) staticBonus -= 25;
            if (t.type === 'Практика') staticBonus += 1.5;
            if (t.questions >= 280) staticBonus += 18;
            else if (t.questions >= 200) staticBonus += 12;
            else if (t.questions >= 150) staticBonus += 6;
            staticBonus += Math.min(t.questions, 500) / 100;
            if (t.updatedTs) {
                const daysSince2025 = Math.max(0, (t.updatedTs - EPOCH_2025_TS) / 86400000);
                staticBonus += Math.min(8, daysSince2025 / 120);
            }
            if (t.assignments > 0) staticBonus += 3;

            const eIdx = eligible.length;
            eligible.push({
                test: t,
                testStream,
                titleStream,
                hasCopyOrRk,
                hasMag: /(?:^|\s)маг(?:истр[а-яёәіңғүұқөһa-z0-9]*)?(?=\s|$)/.test(normTitlePadded),
                hasNonStdExam: NON_STANDARD_EXAM_RE.test(normTitlePadded),
                normDisc,
                discTokens,
                discTokenSet: discTokens.length > 4 ? new Set(discTokens) : null,
                discParenInside,
                strippedTitle,
                titleTokens,
                titleTokenSet: titleTokens.length > 4 ? new Set(titleTokens) : null,
                staticBonus,
                specCodes: null,
            });

            addToMap(exactIndex, normDisc, eIdx);
            addToMap(exactIndex, strippedTitle, eIdx);
            if (discParenInside) addToMap(exactIndex, discParenInside, eIdx);
            for (let k = 0; k < discTokens.length; k++) {
                if (discTokens[k].length >= 2) addToMap(prefixIndex, tokenIndexKey(discTokens[k]), eIdx);
            }
            for (let k = 0; k < titleTokens.length; k++) {
                if (titleTokens[k].length >= 2) addToMap(prefixIndex, tokenIndexKey(titleTokens[k]), eIdx);
            }
        }

        const data = { keyIndex, ready, eligible, prefixIndex, exactIndex };
        preparedBankCache.ref = bank;
        preparedBankCache.data = data;
        return data;
    }

    // У общей формы UTS нет поля автора. Взаимозаменяемые варианты
    // составляют одну группу только после явного выбора пользователя.
    function equivalentTest(matches) {
        const first = matches?.[0];
        if (!first || matches.length < 2 || !cleanText(first.lang) || !normText(first.discipline)) return null;
        if (
            !matches.every(
                (t) =>
                    validTest(t) &&
                    testKey(t) === testKey(first) &&
                    cleanText(first.discipline).toLowerCase() === cleanText(t.discipline).toLowerCase() &&
                    normText(first.lang) === normText(t.lang)
            )
        )
            return null;
        return { ...first, author: '', updatedRaw: '', updatedTs: 0, equivalents: matches.length };
    }

    // Разрешение относится только к текущему ручному выбору. Оно не сериализуется.
    const confirmedDuplicates = new WeakMap();
    function allowedChoice(test, bank, subject) {
        if (!test?.manualDuplicate) return findBankMatchForDictEntry(test, bank);
        const consent = confirmedDuplicates.get(test);
        return (
            consent?.bank === bank &&
            consent.subject === subject &&
            state.manual.get(subject) === test &&
            consent.key === state.selectionKey &&
            getPreparedBank(bank).keyIndex.get(testKey(test))?.length === test.equivalents
        );
    }

    function findBankMatchForDictEntry(entry, bank) {
        if (!entry || !entry.title || isForbiddenTest(entry)) return null;
        const matches = getPreparedBank(bank).keyIndex.get(testKey(entry));
        if (!matches?.length || matches.length !== (entry.equivalents || 1)) return null;
        const hit = matches.length === 1 ? matches[0] : equivalentTest(matches);
        if (!hit) return null;
        for (const field of ['discipline', 'lang', 'author']) {
            if (entry[field] && normText(entry[field]) !== normText(hit[field])) return null;
        }
        return hit;
    }

    function isDictEntryStale(entry, bank) {
        if (isForbiddenTest(entry)) return true;
        if (!Array.isArray(bank) || bank.length === 0) return false;
        return !findBankMatchForDictEntry(entry, bank);
    }

    function resolveSpecialQuery(rawSubject, lang) {
        const n = normText(rawSubject);
        // A literal language name on a paper form must never change into the other language.
        if (lang === 'RU' && n === 'казахский язык') return { variants: [n], kazRusMode: 'RU_TAKES_KK' };
        if (lang === 'KK' && n === 'русский язык') return { variants: [n], kazRusMode: 'KK_TAKES_RU' };
        if (/(?:казахск\S*\s+русск\S*|русск\S*\s+казахск\S*)\s+язык/.test(n)) {
            const isProf = /профессиональн/.test(n);
            if (lang === 'KK') {
                return {
                    variants: [isProf ? 'профессиональный русский язык' : 'русский язык'],
                    kazRusMode: 'KK_TAKES_RU',
                };
            }
            if (lang === 'RU') {
                return {
                    variants: [isProf ? 'профессиональный казахский язык' : 'казахский язык'],
                    kazRusMode: 'RU_TAKES_KK',
                };
            }
            return {
                variants: isProf
                    ? ['профессиональный казахский язык', 'профессиональный русский язык']
                    : ['казахский язык', 'русский язык'],
                kazRusMode: 'UNKNOWN',
            };
        }
        return { variants: [rawSubject], kazRusMode: '' };
    }

    function escapeRegExp(str) {
        return String(str).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }

    function extractBalancedParenSegments(str) {
        const res = [];
        const stack = [];
        const text = String(str || '');
        for (let i = 0; i < text.length; i++) {
            if (text[i] === '(') {
                stack.push(i);
            } else if (text[i] === ')' && stack.length > 0) {
                const start = stack.pop();
                res.push(text.slice(start + 1, i));
            }
        }
        return res;
    }

    let compiledSpecialtyDefs = null;
    function getCompiledSpecialtyDefs() {
        if (!compiledSpecialtyDefs) {
            compiledSpecialtyDefs = SPECIALTY_DEFS.map((def) => ({
                code: def.code,
                parenRes: def.parenMarkers.map(
                    (m) => new RegExp(`(?:^|\\s)${escapeRegExp(normText(m))}(?:$|\\s)`, 'i')
                ),
                titleRes: def.titleMarkers.map(
                    (m) => new RegExp(`(?:^|\\s)${escapeRegExp(normText(m))}(?:$|\\s)`, 'i')
                ),
            }));
        }
        return compiledSpecialtyDefs;
    }

    function detectTestSpecialtyCodes(test) {
        const titleRaw = String(test.title || '');
        const discRaw = String(test.discipline || '');

        const discParens = new Set(
            extractBalancedParenSegments(discRaw)
                .map((s) => normText(s))
                .filter(Boolean)
        );
        const extraParens = extractBalancedParenSegments(titleRaw)
            .map((s) => normText(s))
            .filter((s) => s && !discParens.has(s));

        const discTokens = new Set(tokenize(discRaw));
        const extraTitleWords = normText(titleRaw)
            .split(' ')
            .filter((w) => w && !discTokens.has(w))
            .join(' ');

        const found = new Set();
        const defs = getCompiledSpecialtyDefs();
        for (let i = 0; i < defs.length; i++) {
            const def = defs[i];
            let matched = false;
            if (extraParens.length > 0) {
                for (let j = 0; j < def.parenRes.length && !matched; j++) {
                    const re = def.parenRes[j];
                    for (let k = 0; k < extraParens.length; k++) {
                        if (re.test(extraParens[k])) {
                            matched = true;
                            break;
                        }
                    }
                }
            }
            if (!matched && extraTitleWords) {
                for (let j = 0; j < def.titleRes.length; j++) {
                    if (def.titleRes[j].test(extraTitleWords)) {
                        matched = true;
                        break;
                    }
                }
            }
            if (matched) {
                found.add(def.code);
            }
        }
        return found;
    }

    function subjectKey(raw) {
        return stripMarkers(raw)
            .replace(/(?:^|\s)республики казахстан(?=\s|$)/g, ' рк')
            .trim();
    }

    // Язык предмета и отделение студента могут различаться.
    function compatibleLanguage(test, lang, mode) {
        const marker = extractTitleStreamLang(test.title);
        if (lang && marker && marker !== 'ANY' && marker !== lang) return false;
        const title = normText(test.title);
        if (mode === 'KK_TAKES_RU') return /(?:^|\s)русск\S*\s+язык/.test(title);
        if (mode === 'RU_TAKES_KK') return /(?:^|\s)казахск\S*\s+язык/.test(title);
        const stream = inferTestStreamLang(test);
        return !lang || stream === 'ANY' || stream === lang;
    }

    function profileCodes(test, spec, base = detectTestSpecialtyCodes(test)) {
        if (!spec?.markers) return base;
        const title = ' ' + programKey(test.title) + ' ';
        const disc = ' ' + programKey(test.discipline) + ' ';
        const has = (marker) => title.includes(' ' + marker + ' ') && !disc.includes(' ' + marker + ' ');
        if (spec.markers.some(has)) return new Set([spec.code]);
        if (spec.family && base.has(spec.family)) return new Set([...base, spec.code]);
        return base;
    }
    function scorePreparedEntry(entry, queries, lang, mode, specialty) {
        const t = entry.test;
        if (!compatibleLanguage(t, lang, mode)) return null;
        if (!entry.specCodes) entry.specCodes = detectTestSpecialtyCodes(t);
        const codes = profileCodes(t, specialty, entry.specCodes);
        const own = Boolean(specialty && codes.has(specialty.code));
        const foreign = codes.size > 0 && !own;
        const titleKey = subjectKey(t.title);
        const discipline = subjectKey(t.discipline);
        const inside = subjectKey(entry.discParenInside);
        const modulePart = /модул|пәнаралық|әлеуметтік саяси/.test(discipline);
        let level = 0,
            sim = 0;
        for (const q of queries) {
            if (!q.key) continue;
            const social = /^(социология|политология|культурология|психология)$/.test(q.key);
            const exact =
                social && inside === q.key && /социально политическ/.test(discipline)
                    ? 4
                    : titleKey === q.key
                      ? 3
                      : discipline === q.key
                        ? 2
                        : modulePart && inside === q.key
                          ? 1
                          : 0;
            level = Math.max(level, exact);
            sim = Math.max(
                sim,
                exact ? 100 : 0,
                tokenSimilarityFromTokens(q.tokens, entry.discTokens, entry.discTokenSet),
                tokenSimilarityFromTokens(q.tokens, entry.titleTokens, entry.titleTokenSet)
            );
        }
        if (sim < 45) return null;
        const risk =
            entry.hasCopyOrRk ||
            entry.hasNonStdExam ||
            entry.hasMag ||
            /^\d+[.)]\s/.test(t.title) ||
            t.questions < 80 ||
            /(?:^|\s)(?:рк|рубежный контроль|pk)\s*[12](?:\s|$)/.test(normText(t.title));
        const streamUnknown = entry.testStream === 'ANY' && entry.titleStream !== 'ANY';
        const foreignCourse = queries.some((q) => isForeignLanguageQuery(q.key));
        const mismatchedStream =
            (entry.titleStream === 'RU' && /каз|қаз/i.test(t.lang)) ||
            (entry.titleStream === 'KK' && /рус/i.test(t.lang));
        let numberedTitle = ' ' + titleKey + ' ';
        if (own)
            for (const marker of specialty.markers || []) {
                if (/\d/.test(marker)) numberedTitle = numberedTitle.replace(' ' + marker + ' ', ' ');
            }
        const titleNumbers = numberedTitle.match(/(?:^|\s)\d+(?=\s|$)/g) || [];
        const variant =
            titleNumbers.some((n) => !queries.some((q) => (' ' + q.key + ' ').includes(' ' + n.trim() + ' '))) ||
            (/(?:^|\s)профессиональн\S*/.test(titleKey) && !queries.some((q) => /профессиональн/.test(q.key))) ||
            (/общая часть|особенная часть/.test(titleKey) &&
                !queries.some((q) =>
                    q.key.includes(titleKey.includes('общая часть') ? 'общая часть' : 'особенная часть')
                ));
        // Совпадение одной дисциплины с несвязанным заголовком — только подсказка.
        const related = queries.some(
            (q) =>
                (' ' + titleKey + ' ').includes(' ' + q.key + ' ') ||
                (modulePart &&
                    inside &&
                    (' ' + titleKey + ' ').includes(' ' + inside + ' ') &&
                    (q.key === inside || q.key === discipline)) ||
                tokenSimilarityFromTokens(q.tokens, entry.titleTokens, entry.titleTokenSet) >= 90
        );
        // Не считаем незнакомое уточнение в скобках общим тестом.
        const unknownQualifier =
            !own &&
            titleKey !== discipline &&
            extractBalancedParenSegments(t.title).some((part) => {
                const marker = subjectKey(part);
                return (
                    marker &&
                    !(' ' + discipline + ' ').includes(' ' + marker + ' ') &&
                    !queries.some((q) => (' ' + q.key + ' ').includes(' ' + marker + ' '))
                );
            });
        const safe =
            level > 0 &&
            !unknownQualifier &&
            related &&
            !risk &&
            !foreign &&
            !variant &&
            (!mismatchedStream || !!mode) &&
            (!streamUnknown || foreignCourse) &&
            mode !== 'UNKNOWN' &&
            Boolean(lang);
        return { test: t, level, own, foreign, safe, risk, sim, score: sim + entry.staticBonus };
    }

    function matchSubject(rawSubject, lang, specialty, bank, dict) {
        const prep = getPreparedBank(bank);
        const { variants, kazRusMode } = resolveSpecialQuery(rawSubject, lang);
        const queries = variants.map((raw) => ({ key: subjectKey(raw), tokens: tokenize(subjectKey(raw)) }));
        const indices = new Set();
        const collect = (arr) => {
            if (arr) for (const i of arr) indices.add(i);
        };
        for (const q of queries) {
            collect(prep.exactIndex.get(q.key));
            for (const token of q.tokens) collect(prep.prefixIndex.get(tokenIndexKey(token)));
        }
        const ranked = Array.from(indices, (i) =>
            scorePreparedEntry(prep.eligible[i], queries, lang, kazRusMode, specialty)
        )
            .filter(Boolean)
            .map((x) => ({ ...x, ...preference(rawSubject, lang, specialty, x.test, prep) }))
            .sort(
                (a, b) =>
                    Number(b.safe) - Number(a.safe) ||
                    Number(b.level > 0) - Number(a.level > 0) ||
                    Number(a.foreign) - Number(b.foreign) ||
                    Number(a.risk) - Number(b.risk) ||
                    Number(b.test.type === 'Практика') - Number(a.test.type === 'Практика') ||
                    Number(b.own) - Number(a.own) ||
                    b.level - a.level ||
                    b.bonus - a.bonus ||
                    b.test.updatedTs - a.test.updatedTs ||
                    b.score - a.score
            );
        const hasDeptVariants = ranked.some((x) => x.level && (x.own || x.foreign));
        const candidates = ranked.slice(0, 15).map((x) => x.test);
        const result = (status, test, deptNote, extra = {}) => ({
            status,
            test,
            candidates,
            hasDeptVariants,
            deptNote,
            ...extra,
        });
        const review = (note) => result(candidates.length ? 'needs_choice' : 'not_found', null, note);
        const dictHit = lookupDictionary(rawSubject, lang, specialty, dict);
        if (dictHit) {
            const { key, entry } = dictHit;
            const current = findBankMatchForDictEntry(entry, bank);
            if (!current)
                return result('needs_choice', null, 'Запись словаря изменилась или отсутствует в банке', {
                    dictKey: key,
                    staleDictTitle: entry.title,
                    previousRule: entry,
                });
            const codes = profileCodes(current, specialty);
            if (
                !lang ||
                !compatibleLanguage(current, lang, kazRusMode) ||
                (codes.size && !codes.has(specialty?.code)) ||
                (key.split('||')[1] === 'ANY' && inferTestStreamLang(current) === 'ANY') ||
                (hasDeptVariants && !key.split('||')[2] && !codes.size && ranked.some((x) => x.own && x.safe))
            )
                return result('needs_choice', null, 'Проверьте отделение и специальность в словаре', {
                    dictKey: key,
                });
            return result(
                'dict',
                current,
                (entry.pinned ? 'Закреплено' : 'Словарь') +
                    ' · ' +
                    (key.split('||')[2] ? 'для специальности' : 'все специальности'),
                { dictKey: key }
            );
        }
        if (!bank.length) return review('Загрузите банк');
        if (!lang) return review('Укажите РО или КО');
        if (!ranked.length) return review('Найдите в банке вручную');
        if (hasDeptVariants && !specialty && state.specOverride !== 'NONE') return review('Уточните специальность');
        const best = ranked[0];
        if (!best.safe) return review(best.foreign ? 'Другая специальность' : 'Нет точного совпадения');
        const peers = ranked.filter(
            (x) => x.safe && x.own === best.own && x.level === best.level && x.test.type === best.test.type
        );
        const versions = prep.keyIndex.get(testKey(best.test));
        if (versions?.length !== 1)
            return review(
                equivalentTest(versions)
                    ? 'Совпадают параметры, выберите любой'
                    : 'Одинаковые названия, разные данные'
            );
        if (peers.length > 1) {
            if (
                peers[1].bonus === best.bonus &&
                peers[1].test.updatedTs &&
                peers[1].test.updatedTs === best.test.updatedTs
            )
                return review('Несколько версий с одной датой');
            const sameMeaning = peers.every(
                (x) =>
                    subjectKey(x.test.title) === subjectKey(best.test.title) &&
                    subjectKey(x.test.discipline) === subjectKey(best.test.discipline)
            );
            if (!sameMeaning) return review('Разные варианты дисциплины');
            if (best.bonus > peers[1].bonus) return result('auto', best.test, best.note);
            if (peers.some((x) => !x.test.updatedTs)) return review('Не определить самую свежую версию');
            return result('auto', best.test, 'Последняя версия');
        }
        return result(
            'auto',
            best.test,
            best.own
                ? 'По специальности'
                : best.level === 4
                  ? 'Социально-политический модуль'
                  : best.level === 3
                    ? 'Название совпало'
                    : best.level === 2
                      ? 'Дисциплина совпала'
                      : 'Часть модуля'
        );
    }

    // -------------------- React / Ant Design --------------------

    function isElementVisible(el) {
        if (!el || !el.isConnected) return false;
        const style = window.getComputedStyle(el);
        if (style.display === 'none' || style.visibility === 'hidden' || style.opacity === '0') {
            return false;
        }
        const hiddenWrap = el.closest('.ant-modal-wrap, .ant-select-dropdown, .ant-picker-dropdown');
        if (hiddenWrap) {
            const wrapStyle = window.getComputedStyle(hiddenWrap);
            if (
                wrapStyle.display === 'none' ||
                wrapStyle.visibility === 'hidden' ||
                hiddenWrap.classList.contains('ant-select-dropdown-hidden') ||
                hiddenWrap.classList.contains('ant-picker-dropdown-hidden')
            ) {
                return false;
            }
        }
        const rect = el.getBoundingClientRect();
        return rect.width > 0 && rect.height > 0;
    }

    function setReactInputValue(input, value) {
        if (!input) return;
        const strVal = String(value);
        const rawInput = input.wrappedJSObject || input;
        const prevValue = input.value;

        const nativeSetter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set;
        try {
            if (nativeSetter) {
                nativeSetter.call(input, strVal);
            } else {
                input.value = strVal;
            }
        } catch {
            input.value = strVal;
        }

        try {
            const tracker = rawInput._valueTracker;
            if (tracker && typeof tracker.setValue === 'function') {
                tracker.setValue(prevValue === strVal ? '' : prevValue);
            }
        } catch {
            // ignore Firefox Xray/compartment restriction
        }

        try {
            input.dispatchEvent(
                new InputEvent('input', {
                    bubbles: true,
                    cancelable: true,
                    inputType: 'insertText',
                    data: strVal,
                })
            );
        } catch {
            input.dispatchEvent(new Event('input', { bubbles: true }));
        }
        input.dispatchEvent(new Event('change', { bubbles: true }));
    }

    function dispatchMouseClickSequence(el) {
        if (!el) return;
        const opts = { bubbles: true, cancelable: true, button: 0 };
        el.dispatchEvent(new MouseEvent('mousedown', opts));
        el.dispatchEvent(new MouseEvent('mouseup', opts));
        el.dispatchEvent(new MouseEvent('click', opts));
    }

    function visibleModals() {
        return Array.from(document.querySelectorAll('.ant-modal-container, .ant-modal-content')).filter(
            (c) =>
                isElementVisible(c) &&
                !c.parentElement?.closest('.ant-modal-container, .ant-modal-content') &&
                !/-leave/.test(c.closest('.ant-modal')?.className || '')
        );
    }

    function isAnyAntModalVisible() {
        return visibleModals().length > 0;
    }

    function findActiveAssignModal() {
        const list = visibleModals();
        if (list.length !== 1) return null;
        const m = list[0];
        return getModalTestInputs(m).length &&
            m.querySelector('#window') &&
            m.querySelector('#resultsVisibility') &&
            /^назначить тесты?(?:\s*:\s*[1-9]\d*)?$/i.test(
                cleanText(m.querySelector('.ant-modal-title')?.textContent)
            )
            ? m
            : null;
    }
    async function ensureAssignModalOpen() {
        let modal = findActiveAssignModal();
        if (modal) return modal;
        if (isAnyAntModalVisible() || !isStudentPath()) return null;
        const buttons = Array.from(document.querySelectorAll('button')).filter(
            (b) =>
                !b.closest('#' + PANEL_ID + ',.ant-modal') &&
                isElementVisible(b) &&
                !b.disabled &&
                /^назначить тесты?$/i.test(cleanText(b.textContent))
        );
        if (buttons.length !== 1) return null;
        buttons[0].click();

        const started = Date.now();
        while (Date.now() - started < 3000) {
            modal = findActiveAssignModal();
            if (modal) {
                await sleep(250);
                return modal;
            }
            await sleep(60);
        }
        return findActiveAssignModal();
    }

    function dismissDropdownSafely(modal, input) {
        if (input) input.blur();
        const safeTarget =
            modal && (modal.querySelector('.ant-modal-title') || modal.querySelector('.ant-modal-header'));
        if (safeTarget && !safeTarget.closest('button, .ant-modal-close')) {
            dispatchMouseClickSequence(safeTarget);
        }
    }

    function parseTestOptionInfo(opt) {
        const titleAttr = (opt.getAttribute('title') || '').trim();
        const content = opt.querySelector('.ant-select-item-option-content');
        let title = titleAttr;
        let type = '';
        let questions = 0;

        if (content) {
            // В обеих версиях UTS тип стоит непосредственно перед числом вопросов.
            // Перед типом может быть дисциплина, в том числе со своими разделителями.
            const suffix = /(?:^|[·•])\s*([^·•]+?)\s*[·•]\s*вопросов\s+в\s+банке\s*:\s*(\d+)\s*$/i;
            const lines = Array.from(content.querySelectorAll('div, span')).reverse();
            const meta = lines.find((el) => suffix.test(el.textContent));
            const raw = content.textContent.trim();
            if (!title && meta) {
                const range = content.ownerDocument.createRange();
                range.selectNodeContents(content);
                range.setEndBefore(meta);
                title = range.toString().trim();
            }
            const details = title && raw.startsWith(title) ? raw.slice(title.length) : meta?.textContent;
            const match = suffix.exec(details || '');
            if (match) {
                type = match[1].trim();
                questions = Number(match[2]);
            }
        }
        return { title, type, questions };
    }

    function pickBestDropdownOption(options, test) {
        if (!validTest(test)) return null;
        const hits = Array.from(options || []).filter((opt) => {
            const parsed = parseTestOptionInfo(opt);
            return !isForbiddenTest(parsed) && testKey(parsed) === testKey(test);
        });
        if (hits.length !== (test.equivalents || 1)) return null;
        return (
            hits.find(
                (opt) =>
                    opt.getAttribute('aria-disabled') !== 'true' &&
                    !opt.classList.contains('ant-select-item-option-disabled')
            ) || null
        );
    }

    function insist(ok, reason) {
        if (!ok) throw Error(reason);
    }

    async function until(read, message, ms = 6500) {
        const start = Date.now();
        while (true) {
            insist(!state.stop, 'Остановлено пользователем.');
            const value = read();
            if (value) return value;
            if (Date.now() - start >= ms) break;
            await sleep(55);
        }
        throw Error(typeof message === 'function' ? message() : message);
    }

    function readSelect(input) {
        const value = input
            ?.closest('.ant-select')
            ?.querySelector(
                '.ant-select-content-value, .ant-select-selection-item, .ant-select-content-has-value[title]'
            );
        return cleanText(value?.getAttribute('title') || value?.textContent);
    }

    function ownedList(input) {
        if (input?.getAttribute('aria-expanded') !== 'true') return null;
        const id = input.getAttribute('aria-controls') || input.getAttribute('aria-owns') || input.id + '_list';
        const lists = Array.from(document.querySelectorAll('[role=listbox]')).filter(
            (l) => l.id === id && isElementVisible(l)
        );
        if (lists.length !== 1) return null;
        const dropdown = lists[0].closest('.ant-select-dropdown');
        if (!dropdown || !isElementVisible(dropdown) || /-leave/.test(dropdown.className)) return null;
        return lists[0];
    }

    async function openSelect(input, guard) {
        guard();
        const root = input?.closest('.ant-select');
        insist(
            root && !input.disabled && !root.classList.contains('ant-select-disabled'),
            'Поле выбора заблокировано.'
        );
        if (input.getAttribute('aria-expanded') !== 'true')
            dispatchMouseClickSequence(root.querySelector('.ant-select-content, .ant-select-selector') || root);
        input.focus();
        await until(() => input.getAttribute('aria-expanded') === 'true', 'Список не открылся.');
    }
    function getModalTestInputs(modal) {
        if (!modal) return [];
        const listInputs = Array.from(modal.querySelectorAll('input[id^="items_"][id$="_testID_Enc"]'));
        if (listInputs.length > 0) return listInputs;
        const legacy = modal.querySelector('#testID_Enc');
        return legacy ? [legacy] : [];
    }

    function getFieldIdxFromInput(input, fallbackIdx) {
        if (!input || !input.id) return fallbackIdx;
        const m = /^items_(\d+)_testID_Enc$/.exec(input.id);
        return m ? Number(m[1]) : fallbackIdx;
    }

    function changedQuestionOption(options, test, bank) {
        if (!validTest(test) || (test.equivalents || 1) !== 1) return null;
        const same = (t) => cleanText(t.title) === cleanText(test.title) && t.type === test.type;
        const hits = Array.from(options).filter((opt) => same(parseTestOptionInfo(opt)));
        if (hits.length !== 1) return null;
        const option = hits[0];
        const live = parseTestOptionInfo(option);
        if (!live.questions || live.questions === test.questions || !validTest({ ...test, ...live })) return null;
        const originals = bank.filter(same);
        if (originals.length !== 1 || testKey(originals[0]) !== testKey(test)) return null;
        if (
            option.getAttribute('aria-disabled') === 'true' ||
            option.classList.contains('ant-select-item-option-disabled')
        )
            return null;
        return option;
    }

    function confirmQuestionChange(test, live, questionCount) {
        const message =
            '«' +
            test.title +
            '» · ' +
            test.type +
            '. В Excel — ' +
            test.questions +
            ' вопр., в UTS — ' +
            live.questions +
            '.';
        insist(
            !questionCount || live.questions >= Number(questionCount),
            message + ' Для попытки нужно ' + questionCount + '. Проверьте настройки.'
        );
        insist(
            window.confirm(
                message +
                    '\n\nНазвание и тип совпадают. Использовать вариант UTS только для этого черновика?\nБанк Excel и словарь останутся без изменений.'
            ),
            message + ' Выбор отменён. Обновите банк или замените тест.'
        );
    }

    async function selectTestInRow(modal, input, test, guard, questionCount) {
        await openSelect(input, guard);
        const error = `«${test.title}» · ${test.type} · ${test.questions} вопр. Не удалось подтвердить вариант в UTS. Сверьте название, тип, число вопросов и дубли.`;
        try {
            guard();
            setReactInputValue(input, test.title);
            await sleep(240);
            const current = () => {
                guard();
                const list = ownedList(input);
                if (!list || cleanText(input.value) !== cleanText(test.title)) return null;
                if (/показаны\s+первые/i.test(list.closest('.ant-select-dropdown').textContent)) return null;
                const options = list.querySelectorAll('[role=option]');
                return pickBestDropdownOption(options, test) || changedQuestionOption(options, test, loadBank());
            };
            // При прокрутке модального окна Ant Design может переместить список
            // вверх и повторно запустить анимацию. Проверяем устойчивый вариант.
            let previous = null;
            let previousKey = '';
            let since = 0;
            const opt = await until(
                () => {
                    const candidate = current();
                    if (!candidate || !isElementVisible(candidate)) {
                        previous = null;
                        return null;
                    }
                    const key = testKey(parseTestOptionInfo(candidate));
                    if (candidate !== previous || previousKey !== key) {
                        previous = candidate;
                        previousKey = key;
                        since = Date.now();
                        return null;
                    }
                    return Date.now() - since >= (key === testKey(test) ? 140 : 900) ? candidate : null;
                },
                () =>
                    ownedList(input)
                        ? error
                        : 'Список для «' +
                          test.title +
                          '» не открылся полностью. Вернитесь во вкладку UTS и повторите.',
                10000
            );
            const live = parseTestOptionInfo(opt);
            if (live.questions !== test.questions) {
                confirmQuestionChange(test, live, questionCount);
                insist(
                    current() === opt && isElementVisible(opt) && testKey(parseTestOptionInfo(opt)) === testKey(live),
                    'Список UTS изменился во время подтверждения. Повторите выбор.'
                );
            }
            opt.scrollIntoView({ block: 'nearest' });
            dispatchMouseClickSequence(opt);
            await until(
                () => readSelect(input) === cleanText(test.title) && input.getAttribute('aria-expanded') !== 'true',
                'UTS не подтвердил выбор «' + test.title + '».'
            );
            const listId = input.id + '_list';
            const selected = document.getElementById(listId)?.querySelector('[role=option][aria-selected=true]');
            if (selected) insist(testKey(parseTestOptionInfo(selected)) === testKey(live), error);
        } finally {
            if (input.isConnected && input.getAttribute('aria-expanded') === 'true')
                dismissDropdownSafely(modal, input);
        }
    }

    function titleFor(modal, input) {
        return modal.querySelector(
            input.id === 'testID_Enc' ? '#title' : '#items_' + getFieldIdxFromInput(input, 0) + '_title'
        );
    }

    async function setField(input, value, label, guard) {
        guard();
        insist(
            input && !input.disabled && !input.readOnly && isElementVisible(input),
            'Недоступно поле «' + label + '».'
        );
        if (input.value === value) return;
        input.focus();
        setReactInputValue(input, value);
        await sleep(65);
        input.blur();
        await sleep(75);
        insist(input.isConnected && input.value === value, 'UTS изменил значение поля «' + label + '».');
    }

    function dateFields(modal) {
        const start = modal.querySelector('input#window, .ant-picker-input-start input');
        const range = start?.closest('.ant-picker-range') || modal;
        const end = range.querySelector('input[date-range=end], .ant-picker-input-end input');
        insist(
            start && end && !start.readOnly && !end.readOnly && !start.disabled && !end.disabled,
            'Недоступны поля начала и окончания.'
        );
        return { start, end };
    }

    function verifyDates(modal, cfg) {
        const { start, end } = dateFields(modal);
        const { startStr, endStr } = resolveWindowStrings(cfg);
        insist(
            start.value.trim() === startStr &&
                end.value.trim() === endStr &&
                !start.closest('.ant-picker-status-error') &&
                !end.closest('.ant-picker-status-error'),
            'Проверьте даты. UTS не сохранил нужный интервал в форме.'
        );
    }

    function visiblePicker() {
        const pickers = Array.from(document.querySelectorAll('.ant-picker-dropdown')).filter(
            (p) => isElementVisible(p) && !p.className.includes('-leave')
        );
        insist(pickers.length <= 1, 'Открыто несколько календарей.');
        return pickers[0];
    }

    async function fillDateRangeField(modal, cfg, guard) {
        const { startStr, endStr } = resolveWindowStrings(cfg);
        const { start, end } = dateFields(modal);
        const firstEnd = parseRuDateTime(end.value) && parseRuDateTime(startStr) >= parseRuDateTime(end.value);
        const plan = [
            ['start', startStr],
            ['end', endStr],
        ];
        if (firstEnd) plan.reverse();
        if (start.value === startStr && end.value === endStr) return verifyDates(modal, cfg);
        insist(!visiblePicker(), 'Перед заполнением закройте календарь.');
        for (const [key, value] of plan) {
            guard();
            const input = dateFields(modal)[key];
            input.scrollIntoView?.({ block: 'center', inline: 'nearest', behavior: 'instant' });
            input.focus();
            await sleep(60);
            if (!visiblePicker()) dispatchMouseClickSequence(input);
            input.focus();
            await until(visiblePicker, 'Календарь UTS не открылся.', 20000);
            guard();
            setReactInputValue(input, value);
            await sleep(150);
            const ok = await until(
                () => {
                    const btn = visiblePicker()?.querySelector(
                        '.ant-picker-ok button:not(:disabled),button.ant-picker-ok:not(:disabled)'
                    );
                    return input.value === value && btn && isElementVisible(btn) && btn;
                },
                'Не удалось подтвердить дату ' + value,
                20000
            );
            guard();
            ok.click();
            await sleep(170);
        }
        guard();
        if (visiblePicker()) dismissDropdownSafely(modal, end);
        await until(() => !visiblePicker(), 'Закройте календарь и проверьте даты.');
        await sleep(160);
        verifyDates(modal, cfg);
    }

    function numberTargets(modal, cfg) {
        return LIMITS.map(([key, label]) => {
            const input = modal.querySelector('#' + key);
            insist(input && !input.disabled, 'Недоступно поле «' + label + '».');
            const text = String(cfg[key] ?? '').trim();
            if (!text) return { input, label, key, value: input.value };
            const value = Number(text);
            for (const attr of ['aria-valuemin', 'aria-valuemax', 'min', 'max']) {
                const bound = input.getAttribute(attr);
                if (!bound) continue;
                insist(
                    attr.endsWith('min') ? value >= Number(bound) : value <= Number(bound),
                    label + ' — значение ' + value + ' выходит за границу UTS (' + bound + ').'
                );
            }
            return { input, label, key, value: String(value) };
        });
    }

    async function fillResultsVisibilityField(modal, cfg, guard) {
        const input = modal.querySelector('#resultsVisibility');
        const target = normalizeDash(cfg.resultsVisibility);
        if (normalizeDash(readSelect(input)) === target) return;
        await openSelect(input, guard);
        const opt = await until(() => {
            const list = ownedList(input);
            const options = Array.from(list?.querySelectorAll('[role=option]') || []).filter(
                (o) => isElementVisible(o) && normalizeDash(o.getAttribute('title') || o.textContent) === target
            );
            return options.length === 1 && options[0];
        }, 'UTS не предлагает выбранный режим показа ответов.');
        guard();
        dispatchMouseClickSequence(opt);
        await until(
            () => normalizeDash(readSelect(input)) === target && !ownedList(input),
            'UTS не подтвердил режим показа ответов.'
        );
    }

    async function fillRequireDeviceField(modal, cfg, guard, both = false) {
        if (!cfg.requireDevice && !both) return;
        const target = String(cfg.requireDevice);
        guard();
        const header = Array.from(modal.querySelectorAll('.ant-collapse-header')).find((h) =>
            /ограничения/i.test(h.textContent)
        );
        if (header && header.getAttribute('aria-expanded') === 'false') header.click();
        const sw = await until(() => {
            const s = modal.querySelector('#requireDevice');
            return s && isElementVisible(s) && s;
        }, 'Не найдено ограничение «Только зарегистрированные компьютеры».');
        guard();
        const value = sw.getAttribute('aria-checked');
        if (value === target) return;
        insist(['true', 'false'].includes(value) && !sw.disabled && sw.getAttribute('aria-disabled') !== 'true',
            'Нельзя изменить ограничение компьютеров. Проверьте форму UTS.');
        sw.click();
        await until(() => modal.querySelector('#requireDevice')?.getAttribute('aria-checked') === target, 'UTS не подтвердил переключение компьютеров.');
        await sleep(150);
    }

    function findModalSubmitButton(modal, re) {
        const buttons = Array.from(modal.querySelectorAll('.ant-modal-footer button.ant-btn-primary')).filter(
            (b) =>
                isElementVisible(b) &&
                !b.disabled &&
                !b.classList.contains('ant-btn-loading') &&
                re.test(cleanText(b.textContent))
        );
        return buttons.length === 1 ? buttons[0] : null;
    }

    function pageKey(ctx) {
        return JSON.stringify([location.pathname, personKey(ctx.studentName), ctx.groupName, ctx.opText]);
    }

    function verifyRecipient(modal, ctx, editing = false) {
        insist(
            modal && modal === (editing ? findActiveDateEditModal() : findActiveAssignModal()),
            'Не удалось подтвердить окно назначения. Проверьте, что открыта только одна форма.'
        );
        const publicState = modal.querySelector('#isPublic')?.getAttribute('aria-checked');
        insist(
            publicState === 'false',
            publicState === 'true'
                ? 'Включён «Открытый тест». Выключите его для личного назначения.'
                : 'Не удалось проверить переключатель «Открытый тест». Заполнение остановлено.'
        );
        const groups = modal.querySelector('#groupID_Encs')?.closest('.ant-select');
        const groupValues =
            '.ant-select-content-value,.ant-select-selection-item,.ant-select-content-item-remove,.ant-tag,.ant-select-content-has-value';
        insist(
            groups &&
                !groups.querySelector(groupValues) &&
                !groups.querySelector('input')?.value &&
                Boolean(groups.querySelector('.ant-select-placeholder,.ant-select-selection-placeholder')),
            'Проверьте поле «Группы». Для личного назначения оно должно быть пустым.'
        );
        const section = Array.from(modal.querySelectorAll('.ant-form-item')).find((block) =>
            /отдельные студенты/i.test(cleanText(block.querySelector('label')?.textContent))
        );
        const tags = section?.querySelectorAll('.ant-tag');
        insist(
            tags?.length === 1 &&
                !section.querySelector(
                    '.ant-select-multiple .ant-select-selection-item, .ant-select-multiple .ant-select-content-value'
                ),
            'В форме должен быть ровно один получатель.'
        );
        const [name, group, ...tail] = cleanText(tags[0].textContent).split('·');
        insist(
            !tail.length && samePerson(name, ctx.studentName) && personKey(group) === personKey(ctx.groupName),
            'ФИО или группа получателя в форме отличаются от карточки.'
        );
    }

    function checkFormErrors(modal) {
        const message = Array.from(
            modal.querySelectorAll('.ant-form-item-explain-error, [aria-invalid=true],.ant-form-item-has-error')
        ).find(isElementVisible);
        insist(!message, 'UTS сообщает об ошибке в форме. Проверьте выделенные поля.');
    }

    function isPaginated(root = document) {
        return Array.from(
            root.querySelectorAll(
                '.ant-pagination-next:not(.ant-pagination-disabled),.ant-pagination-prev:not(.ant-pagination-disabled)'
            )
        ).some(isElementVisible);
    }

    // Только память текущей вкладки. Новая карточка и новый состав таблицы
    // требуют новой проверки. Промежуточные результаты не публикуются.
    const HISTORY_TTL = 180000;
    let historyCache = null,
        historyFailure = '',
        historyOwner = '',
        historyPending = false;
    function forgetHistory() {
        historyCache = null;
        historyFailure = '';
        historyOwner = '';
        historyPending = false;
    }
    function historyKey(ctx) {
        const cfg = loadCfg();
        return JSON.stringify([pageKey(ctx), cfg.personalOnly, cfg.titleSuffix, getTodayIsoDate()]);
    }
    function historyFiltered() {
        return Array.from(document.querySelectorAll('#root input')).some(
            (i) =>
                !i.closest('.ant-modal,.ant-pagination,#' + PANEL_ID) &&
                !['checkbox', 'radio'].includes(i.type) &&
                isElementVisible(i) &&
                (i.value || readSelect(i))
        );
    }
    function historyPage() {
        if (!isStudentPath()) return null;
        const tables = Array.from(document.querySelectorAll('.ant-table table')).filter((t) => {
            const head = cleanText(t.querySelector('thead')?.textContent);
            return /как назначен/i.test(head) && /состояние/i.test(head) && isElementVisible(t);
        });
        if (tables.length !== 1) return null;
        const table = tables[0],
            wrap = table.closest('.ant-table-wrapper') || table.closest('.ant-table')?.parentElement;
        const pagers = Array.from(wrap?.querySelectorAll('ul.ant-pagination') || []).filter(isElementVisible);
        if (!pagers.length) {
            const external = Array.from(document.querySelectorAll('ul.ant-table-pagination')).filter(
                (p) => isElementVisible(p) && !p.closest('.ant-modal,.ant-table-wrapper')
            );
            if (
                external.length === 1 &&
                Array.from(document.querySelectorAll('.ant-table')).filter(isElementVisible).length === 1
            )
                pagers.push(external[0]);
        }
        const pager = pagers.at(-1);
        if (!pager) return { table, number: 1, total: 1, paged: isPaginated(), unknown: isPaginated() };
        const number = Number(pager.querySelector('.ant-pagination-item-active')?.textContent);
        const total = Math.max(
            0,
            ...Array.from(pager.querySelectorAll('.ant-pagination-item'), (n) => Number(n.textContent) || 0)
        );
        const next = pager.querySelector('.ant-pagination-next');
        const more =
            !!next &&
            next.getAttribute('aria-disabled') !== 'true' &&
            !next.classList.contains('ant-pagination-disabled') &&
            !next.querySelector('button:disabled');
        const expectedMore = number < total;
        const unknown = !number || !total || !next || more !== expectedMore;
        const rows = Array.from(table.querySelectorAll('tbody tr[data-row-key]')).filter(
            (r) => !r.matches('.ant-table-measure-row,.ant-table-placeholder')
        );
        const ids = rows.map((r) => r.getAttribute('data-row-key'));
        const signature = JSON.stringify(
            rows.map((r, i) => [ids[i], cleanText(r.textContent), r.querySelector('a[href]')?.getAttribute('href')])
        );
        return { table, pager, number, total, paged: total > 1 || unknown, unknown, ids, signature };
    }
    function cachedHistory(ctx, page) {
        if (
            !page?.paged ||
            page.unknown ||
            !historyCache ||
            historyCache.key !== historyKey(ctx) ||
            Date.now() - historyCache.time > HISTORY_TTL ||
            historyCache.pages.size !== page.total ||
            historyCache.pages.get(page.number) !== page.signature ||
            historyFiltered() ||
            isStudentsTableSpinning()
        )
            return null;
        return historyCache;
    }
    function assignmentHistory(ctx, requireComplete = false) {
        const page = historyPage();
        const cached = cachedHistory(ctx, page);
        if (
            requireComplete &&
            (!page || historyFiltered() || page.paged || historyPending || historyFailure || historyCache) &&
            !cached
        )
            throw Error('История не подтверждена. Закройте форму, снимите фильтры и нажмите «Обновить статусы».');
        return cached?.records || readExistingAssignmentsOnPage(page?.table);
    }
    function hasPartialHistory() {
        const page = historyPage();
        return (
            !page ||
            isStudentsTableSpinning() ||
            historyFiltered() ||
            (page.paged && !cachedHistory(readStudentPageContext(activeSheetNow()), page))
        );
    }
    async function scanHistory(force = false, afterSubmit = false) {
        const standalone = state.activeTab === 'move',
            sheet = standalone ? null : activeSheetNow(),
            ctx = readStudentPageContext(sheet);
        if (
            (busy() && !(afterSubmit && state.sent && state.isRunning && !state.scanning)) ||
            (standalone
                ? !ctx.isStudentPage || !ctx.studentName
                : !sheet || !isSheetOpenOnPage(sheet, ctx) || !sameQueue()) ||
            !ctx.groupName ||
            isAnyAntModalVisible() ||
            isStudentsTableSpinning() ||
            state.openPickerIdx >= 0
        )
            return;
        const key = historyKey(ctx);
        if (force || historyOwner !== key) forgetHistory();
        historyOwner = key;
        const initial = historyPage();
        if (
            !initial ||
            !initial.paged ||
            initial.unknown ||
            historyFiltered() ||
            historyFailure ||
            cachedHistory(ctx, initial)
        )
            return;
        historyCache = null;
        historyPending = true;
        state.scanning = true;
        state.stop = false;
        renderPanelBody();
        const total = initial.total,
            pages = new Map(),
            records = [],
            seen = new Set();
        let interrupted = false;
        const interrupt = (e) => {
            if (e.isTrusted && !e.target.closest?.('#' + PANEL_ID)) interrupted = true;
        };
        for (const event of ['pointerdown', 'keydown']) document.addEventListener(event, interrupt, true);
        const sameCard = () =>
            !interrupted &&
            (standalone || sameQueue()) &&
            historyKey(readStudentPageContext(sheet)) === key &&
            !isAnyAntModalVisible() &&
            !historyFiltered();
        const stable = async (number, prior, returning = false) => {
            let signature = '',
                since = 0;
            const start = Date.now();
            while (Date.now() - start < 8500) {
                insist(sameCard() && (returning || !state.stop), 'Проверка остановлена.');
                const p = historyPage();
                if (
                    p &&
                    !p.unknown &&
                    p.total === total &&
                    p.number === number &&
                    p.ids?.length &&
                    !isStudentsTableSpinning() &&
                    (!prior || p.ids.join('|') !== prior.ids.join('|') || (returning && p.signature === pages.get(1)))
                ) {
                    if (signature !== p.signature) {
                        signature = p.signature;
                        since = Date.now();
                    } else if (Date.now() - since >= 250) return p;
                } else signature = '';
                await sleep(90);
            }
            throw Error('Не удалось подтвердить загрузку страницы ' + number + '.');
        };
        const go = async (p, n, returning = false) => {
            if (p.number === n) return p;
            const button =
                p.pager.querySelector('.ant-pagination-item-' + n) ||
                (n === p.number + 1 ? p.pager.querySelector('.ant-pagination-next button') : null);
            insist(
                sameCard() && button?.isConnected && !button.disabled && isElementVisible(button),
                'Недоступна страница ' + n + '.'
            );
            button.click();
            return stable(n, p, returning);
        };
        try {
            setPanelStatus('Сверяю историю назначений…');
            let page = await stable(initial.number);
            page = await go(page, 1);
            for (let n = 1; n <= total; n++) {
                setPanelStatus('Проверяю назначения · страница ' + n + ' из ' + total);
                page = await go(page, n);
                for (const id of page.ids) {
                    insist(id && !seen.has(id), 'Строки повторились между страницами. Обновите историю.');
                    seen.add(id);
                }
                pages.set(n, page.signature);
                for (const r of readExistingAssignmentsOnPage(page.table))
                    records.push({ ...r, recordIndex: records.length });
            }
            setPanelStatus('Возвращаюсь на первую страницу…');
            page = await go(page, 1);
            insist(
                page.signature === pages.get(1) && sameCard() && !state.stop,
                'Назначения изменились во время проверки.'
            );
            historyCache = { key, time: Date.now(), records, pages };
            setPanelStatus('Проверено страниц — ' + total + '. Открыта первая страница.');
        } catch (error) {
            historyFailure = error.message;
            try {
                const page = historyPage();
                if (sameCard() && page?.number > 1 && !isStudentsTableSpinning()) await go(page, 1, true);
            } catch {
                historyFailure += ' Вернитесь на первую страницу вручную.';
            }
            setPanelStatus(historyFailure + ' Проверена лишь часть истории. Нажмите «Обновить статусы».', 'warn');
        } finally {
            for (const event of ['pointerdown', 'keydown']) document.removeEventListener(event, interrupt, true);
            state.scanning = false;
            historyPending = false;
            state.stop = false;
            if (historyKey(readStudentPageContext(sheet)) === key) lastUrl = location.href;
            else forgetHistory();
            if (!standalone) recomputeMatches();
            renderPanelBody();
        }
    }

    function verifySettings(modal, cfg) {
        verifyDates(modal, cfg);
        insist(
            normalizeDash(readSelect(modal.querySelector('#resultsVisibility'))) ===
                normalizeDash(cfg.resultsVisibility),
            'Изменился показ ответов.'
        );
        if (cfg.requireDevice)
            insist(
                modal.querySelector('#requireDevice')?.getAttribute('aria-checked') === 'true',
                'Ограничение по компьютерам не включено.'
            );
        checkFormErrors(modal);
    }

    function guardStorage(snapshot) {
        insist(
            sameQueue() &&
                bankVersion(gmGet(KEY_BANK_META, null)) === bankVersion(loadBankMeta()) &&
                JSON.stringify(configFrom(gmGet(KEY_CFG, null))) === snapshot.cfg &&
                JSON.stringify(cleanDictionary(gmGet(KEY_DICT, {}))) === snapshot.dict,
            'В другой вкладке изменились данные. Обновите панель.'
        );
    }

    async function fillModalWithSelected(items, cfg, onProgress) {
        const err = validateWindowCfg(cfg, true);
        insist(!err, err);
        const sheet = activeSheetNow();
        const ctx = readStudentPageContext(sheet);
        const issue = contextProblem(sheet, ctx);
        insist(!issue, issue);
        const key = pageKey(ctx);
        insist(key === state.contextKey && items.length, 'Карточка изменилась. Обновите список.');
        const snapshot = { cfg: JSON.stringify(cfg), dict: JSON.stringify(loadDict()) };
        guardStorage(snapshot);
        const conflicts = duplicateGroups(items);
        if (conflicts.size) throw Error([...conflicts.values()].map(duplicateMessage).join(' '));
        const checkExisting = () => {
            const records = assignmentHistory(ctx, true);
            for (const row of items) {
                const rec = findExistingInfoForMatch(
                    row.test,
                    row.subject.raw,
                    records,
                    state.langOverride === 'AUTO' ? ctx.lang : state.langOverride
                );
                insist(
                    !rec || (!isExistingBlockingStatus(rec.status, rec.stage) && !rec.isRecentMissed),
                    'Найдено существующее назначение «' + row.test.title + '». Обновите список.'
                );
            }
        };
        checkExisting();
        for (const { test, subject } of items) {
            insist(allowedChoice(test, loadBank(), subject.raw), 'Варианты в банке изменились. Обновите подбор.');
            insist(
                !cfg.questionCount || test.questions >= Number(cfg.questionCount),
                'В «' + test.title + '» всего ' + test.questions + ' вопросов. Измените параметры.'
            );
        }
        const fresh = !findActiveAssignModal();
        onProgress('Сверяю получателя в UTS…');
        const modal = await ensureAssignModalOpen();
        insist(modal, 'Не удалось открыть единственное окно «Назначить тест».');
        positionBesideForm(document.getElementById(PANEL_ID), modal);
        const guard = () => {
            insist(
                !state.stop && !state.changed && key === pageKey(readStudentPageContext(sheet)),
                state.stop ? 'Вы остановили заполнение.' : 'Заполнение остановлено. Карточка или форма изменились.'
            );
            verifyRecipient(modal, ctx);
        };
        guard();
        const initial = getModalTestInputs(modal);
        insist(
            initial.length === 1 &&
                !readSelect(initial[0]) &&
                !initial[0].value &&
                titleFor(modal, initial[0])?.value === '',
            'В форме уже есть тесты или текст. Сохраните или закройте её и откройте пустую.'
        );
        const expected = [];
        const onEdit = (e) => {
            if (
                e.isTrusted &&
                !e.target.closest?.('#' + PANEL_ID) &&
                (modal.contains(e.target) || e.target.closest?.('.ant-select-dropdown,.ant-picker-dropdown'))
            )
                state.changed = true;
        };
        for (const name of ['pointerdown', 'keydown', 'input']) document.addEventListener(name, onEdit, true);
        try {
            for (const [i, { test }] of items.entries()) {
                guard();
                onProgress(`Тест ${i + 1} из ${items.length} · ${test.title}`);
                if (i) {
                    const add = Array.from(modal.querySelectorAll('button')).filter(
                        (b) => isElementVisible(b) && !b.disabled && /^ещ[её] тест$/i.test(cleanText(b.textContent))
                    );
                    insist(add.length === 1, 'Недоступна кнопка «Ещё тест».');
                    add[0].click();
                    await until(() => getModalTestInputs(modal).length === i + 1, 'Не добавилась строка теста.');
                }
                const input = getModalTestInputs(modal)[i];
                insist(input && !readSelect(input), 'Строка теста уже занята.');
                await selectTestInRow(modal, input, test, guard, cfg.questionCount);
                const title = [test.title, cleanText(cfg.titleSuffix)].filter(Boolean).join(' ');
                await setField(titleFor(modal, input), title, 'Название назначения', guard);
                expected.push({ id: input.id, test, title });
                onProgress(null, expected.length);
            }
            onProgress('Проверяю сроки, попытки и ограничения…');
            const numbers = numberTargets(modal, cfg);
            await fillDateRangeField(modal, cfg, guard);
            for (const { input, label, value } of numbers) await setField(input, value, label, guard);
            await fillResultsVisibilityField(modal, cfg, guard);
            await fillRequireDeviceField(modal, cfg, guard);
            await sleep(240);
            guard();
            verifySettings(modal, cfg);
            guardStorage(snapshot);
            checkExisting();
            const fields = getModalTestInputs(modal);
            insist(
                fields.length === items.length &&
                    expected.every(
                        ({ id, title, test }, i) =>
                            fields[i].id === id &&
                            readSelect(fields[i]) === cleanText(test.title) &&
                            titleFor(modal, fields[i])?.value === title
                    ),
                'Состав формы изменился. Проверьте все строки.'
            );
            for (const { key, label, value } of numbers)
                insist(modal.querySelector('#' + key)?.value === value, 'Изменилось поле «' + label + '».');
            const reason = validateWindowCfg(cfg, true);
            insist(!reason, reason);
            const manual =
                !fresh ||
                hasPartialHistory() ||
                new Set(expected.map((x) => cleanText(x.title))).size !== items.length ||
                sheet.corrected ||
                sheet.studentName.split(' ').length < 3 ||
                loadBankMeta()?.partial ||
                state.langOverride !== 'AUTO' ||
                state.specOverride !== 'AUTO' ||
                items.some((row) => row.status === 'manual' || row.subject.repeat) ||
                !ctx.siteLang ||
                !loadBankMeta()?.revision;
            if (!cfg.autoConfirm || manual)
                return { manual: true, count: items.length, limited: hasPartialHistory() };
            const button = findModalSubmitButton(modal, /^назначить(?:\s*\(\d+\))?$/i);
            insist(button, 'Не найдена однозначная кнопка «Назначить».');
            guard();
            state.sent = true;
            button.click();
            onProgress('Запрос отправлен. Сверяю назначения в карточке…');
            forgetHistory();
            await until(
                () =>
                    !isElementVisible(modal) &&
                    key === pageKey(readStudentPageContext(sheet)) &&
                    !isStudentsTableSpinning(),
                'Отправка не подтверждена. Проверьте форму и карточку до повтора.',
                8000
            );
            await sleep(400);
            if (historyPage()?.paged) await scanHistory(true, true);
            const confirmed = await until(
                () => {
                    if (
                        isElementVisible(modal) ||
                        key !== pageKey(readStudentPageContext(sheet)) ||
                        isStudentsTableSpinning()
                    )
                        return false;
                    const records = assignmentHistory(ctx);
                    return expected.every(({ title }) =>
                        records.some(
                            (rec) =>
                                /^лично$/i.test(rec.howAssigned) &&
                                cleanText(rec.assignmentTitle) === cleanText(title) &&
                                isExistingBlockingStatus(rec.status, rec.stage)
                        )
                    );
                },
                'Запрос отправлен, результат не подтверждён. Проверьте карточку до повтора.',
                6500
            );
            return { confirmed, count: items.length };
        } finally {
            for (const name of ['pointerdown', 'keydown', 'input']) document.removeEventListener(name, onEdit, true);
        }
    }

    // -------------------- Перенос дат --------------------

    function loadRescheduleQueue() {
        const q = gmGet(KEY_RESCHEDULE_QUEUE, null);
        if (!q || typeof q !== 'object' || !Array.isArray(q.items) || q.items.length === 0) {
            return null;
        }
        if (!q.ts || Date.now() - q.ts > 10 * 60 * 1000 || (q.currentIdx || 0) >= q.items.length) {
            gmSet(KEY_RESCHEDULE_QUEUE, null);
            return null;
        }
        return q;
    }

    function saveRescheduleQueue(q) {
        gmSet(KEY_RESCHEDULE_QUEUE, q);
    }

    let activeRescheduleWatchTimer = null;

    function clearRescheduleWatchTimer() {
        if (activeRescheduleWatchTimer) {
            clearInterval(activeRescheduleWatchTimer);
            activeRescheduleWatchTimer = null;
        }
    }

    function clearRescheduleQueue() {
        clearRescheduleWatchTimer();
        gmSet(KEY_RESCHEDULE_QUEUE, null);
    }

    function safeRoute(raw, student = false) {
        const url = new URL(raw, location.origin);
        insist(
            url.origin === location.origin &&
                !url.username &&
                !url.password &&
                (student ? isStudentPath(url.pathname) : isAssignmentDetailPathname(url.pathname)),
            'Не удалось подтвердить ссылку UTS.'
        );
        return url.pathname;
    }

    function isCurrentPageMatchingRescheduleItem(q) {
        if (!q?.items?.[q.currentIdx]) return false;
        try {
            return safeRoute(q.items[q.currentIdx].href) === location.pathname;
        } catch {
            return false;
        }
    }

    function findActiveDateEditModal() {
        const modals = visibleModals();
        if (modals.length !== 1) return null;
        const m = modals[0];
        return m.querySelector('#window') &&
            /^изменить назначение$/i.test(cleanText(m.querySelector('.ant-modal-title')?.textContent))
            ? m
            : null;
    }

    function descriptionValue(label) {
        for (const el of document.querySelectorAll('.ant-descriptions-item-label')) {
            if (cleanText(el.textContent).replace(/:$/, '').trim() !== label) continue;
            const cell = el.closest('th,td');
            const cells = Array.from(cell.parentElement.children);
            const value =
                cell.querySelector('.ant-descriptions-item-content') ||
                (cell.nextElementSibling?.matches('td.ant-descriptions-item-content') && cell.nextElementSibling) ||
                cell.parentElement.nextElementSibling?.children[cells.indexOf(cell)]?.querySelector(
                    '.ant-descriptions-item-content'
                );
            return cleanText(value?.textContent);
        }
        return '';
    }

    function startRescheduleQueue(items) {
        try {
            requireTab();
            const sheet = activeSheetNow(),
                ctx = readStudentPageContext(sheet);
            const cfg = loadCfg(),
                entry = resolveWindowStrings(cfg);
            const problem = validateWindowCfg(cfg, true) || contextProblem(sheet, ctx);
            insist(!problem, problem);
            insist(
                !busy() &&
                    !isAnyAntModalVisible() &&
                    sameQueue() &&
                    items.length &&
                    state.contextKey === pageKey(ctx),
                'Сначала обновите карточку студента и закройте окна UTS.'
            );
            const records = assignmentHistory(ctx, true);
            for (const item of items) {
                const rec = findExistingInfoForMatch(
                    item.test,
                    item.subject,
                    records,
                    state.langOverride === 'AUTO' ? ctx.lang : state.langOverride
                );
                insist(
                    rec?.isRecentMissed && rec.assignmentHref === item.href && rec.deadlineRaw === item.deadline,
                    'Список пропусков изменился. Обновите карточку.'
                );
                item.href = safeRoute(item.href);
            }
            if (
                !window.confirm(
                    [
                        ctx.studentName + ' · ' + ctx.groupName,
                        entry.startStr + ' — ' + entry.endStr,
                        ...items.map((t, i) => i + 1 + '. ' + t.title),
                        cfg.autoConfirm ? 'Сохранить автоматически?' : 'Начать перенос с ручным сохранением?',
                    ].join('\n')
                )
            )
                return;
            const q = {
                id: revision(),
                revision: loadQueue().revision,
                studentUrl: safeRoute(location.href, true),
                studentName: ctx.studentName,
                groupName: ctx.groupName,
                items: items.map(({ title, href, deadline }) => ({ title, href, deadline })),
                cfg: { ...cfg, useToday: false, startDate: entry.startIso, endDate: entry.endIso },
                currentIdx: 0,
                ts: Date.now(),
                saved: 0,
                skipped: 0,
            };
            saveRescheduleQueue(q);
            location.assign(q.items[0].href);
        } catch (err) {
            setPanelStatus(err.message, true);
        }
    }

    function currentJob(q) {
        const job = loadRescheduleQueue();
        return (
            job &&
            q &&
            job.id === q.id &&
            job.currentIdx === q.currentIdx &&
            (job.move || (job.revision === loadQueue().revision && sameQueue())) &&
            isCurrentPageMatchingRescheduleItem(q)
        );
    }

    function advanceRescheduleQueue(q, saved = false) {
        if (!currentJob(q) || isAnyAntModalVisible() || (saved !== true && state.isRescheduling))
            return setPanelStatus('Закройте форму и проверьте текущий шаг.', true);
        clearRescheduleWatchTimer();
        if (saved === true) q.saved++;
        else q.skipped++;
        q.currentIdx++;
        q.inProgress = false;
        if (q.currentIdx < q.items.length) {
            q.ts = Date.now();
            saveRescheduleQueue(q);
            location.assign(safeRoute(q.items[q.currentIdx].href));
        } else {
            clearRescheduleQueue();
            gmSet(KEY_PENDING_SEARCH, {
                reopenOnly: true,
                move: q.move,
                studentUrl: q.studentUrl,
                statusMessage: `Сохранено ${q.saved} из ${q.items.length}. Пропущено ${q.skipped}.`,
                ts: Date.now(),
            });
            location.assign(safeRoute(q.studentUrl, true));
        }
    }

    async function processRescheduleOnCurrentPage() {
        const q = loadRescheduleQueue();
        if (!currentJob(q) || busy()) return;
        if (q.move) {
            q.inProgress = true;
            saveRescheduleQueue(q);
        }
        const item = q.items[q.currentIdx],
            cfg = q.cfg;
        let interrupted = false;
        const interrupt = (e) => {
            if (e.isTrusted && !e.target.closest?.('#' + PANEL_ID)) interrupted = true;
        };
        const { startStr, endStr } = resolveWindowStrings(cfg);
        const identity = () =>
            currentJob(q) &&
            cleanText(document.querySelector('h3.ant-typography')?.textContent) === cleanText(item.title) &&
            samePerson(descriptionValue('Кому'), q.studentName);
        const sameDates = () => {
            const range = descriptionValue('Сроки');
            return range.startsWith(startStr) && range.endsWith(endStr);
        };
        state.isRescheduling = true;
        state.stop = false;
        state.activeTab = q.move ? 'move' : 'assign';
        renderPanelBody();
        try {
            const problem = validateWindowCfg(cfg, true);
            insist(!problem, problem);
            await until(
                () => identity() && descriptionValue('Сроки'),
                'Проверьте имя получателя и название. Ожидалось личное назначение.',
                6000
            );
            const applyDevice = q.move === true && q.applyDevice === true;
            insist(!applyDevice || typeof cfg.requireDevice === 'boolean', 'Выберите режим компьютеров заново.');
            const deviceOK = () => {
                if (!applyDevice) return true;
                const value = descriptionValue('Компьютеры');
                return cfg.requireDevice ? /^только зарегистрированные/i.test(value) :
                    !value || /^(любые|все|без ограничений)/i.test(value);
            };
            if (sameDates() && deviceOK()) return advanceRescheduleQueue(q, true);
            insist(
                !isAnyAntModalVisible() &&
                    descriptionValue('Сроки').endsWith(item.deadline) &&
                    (!q.move || descriptionValue('Сроки').startsWith(item.start)),
                'Срок уже изменился или открыто другое окно.'
            );
            const buttons = Array.from(document.querySelectorAll('button')).filter(
                (b) =>
                    isElementVisible(b) &&
                    !b.closest('#' + PANEL_ID) &&
                    /^(изменить|редактировать)$/i.test(cleanText(b.textContent))
            );
            insist(buttons.length === 1, 'Не найдена единственная кнопка «Изменить».');
            for (const event of ['pointerdown', 'keydown']) document.addEventListener(event, interrupt, true);
            buttons[0].click();
            const modal = await until(findActiveDateEditModal, 'Не открылось окно «Изменить назначение».', 4000);
            positionBesideForm(document.getElementById(PANEL_ID), modal);
            await sleep(220);
            const guard = () => {
                insist(
                    !state.stop &&
                        !interrupted &&
                        identity() &&
                        cleanText(modal.querySelector('#items_0_title,#title')?.value) === cleanText(item.title) &&
                        getModalTestInputs(modal).length === 1,
                    'Перенос остановлен. Изменились данные назначения.'
                );
                verifyRecipient(modal, q, true);
            };
            guard();
            insist(
                dateFields(modal).end.value === item.deadline &&
                    (!q.move || dateFields(modal).start.value === item.start),
                'Другой срок в форме. Проверьте назначение.'
            );
            await fillDateRangeField(modal, cfg, guard);
            if (applyDevice) await fillRequireDeviceField(modal, cfg, guard, true);
            guard();
            verifyDates(modal, cfg);
            if (applyDevice) insist(modal.querySelector('#requireDevice')?.getAttribute('aria-checked') === String(cfg.requireDevice),
                'Режим компьютеров изменился. Проверьте форму.');
            checkFormErrors(modal);
            const openedAt = Date.now();
            let closedAt = 0,
                waitingForSave = false;
            clearRescheduleWatchTimer();
            activeRescheduleWatchTimer = setInterval(() => {
                if (!currentJob(q)) return clearRescheduleWatchTimer();
                if (isElementVisible(modal)) {
                    if (waitingForSave && Date.now() - openedAt > 6500) {
                        waitingForSave = false;
                        setPanelStatus('Сохранение не подтверждено. Проверьте форму и ошибки UTS.', true);
                    }
                    return;
                }
                if (!closedAt) closedAt = Date.now();
                if (identity() && sameDates() && deviceOK() && !isAnyAntModalVisible()) return advanceRescheduleQueue(q, true);
                if (Date.now() - closedAt > 5000) {
                    clearRescheduleWatchTimer();
                    setPanelCollapsed(document.getElementById(PANEL_ID), false, false);
                    setPanelStatus(
                        'Изменения не подтверждены в карточке. Проверьте результат или пропустите шаг.',
                        true
                    );
                }
            }, 300);
            const save = findModalSubmitButton(modal, /^сохранить$/i);
            if (cfg.autoConfirm && (q.move || configFrom(gmGet(KEY_CFG, null)).autoConfirm) && save) {
                guard();
                insist(!validateWindowCfg(cfg, true), 'Проверьте время окончания.');
                waitingForSave = true;
                save.click();
                setPanelStatus('Запрос отправлен. Проверяю даты в карточке…');
            } else {
                setPanelStatus('Проверьте получателя и даты, затем нажмите «Сохранить» в UTS.');
                positionBesideForm(document.getElementById(PANEL_ID), modal);
            }
        } catch (err) {
            setPanelStatus(err.message, true);
        } finally {
            for (const event of ['pointerdown', 'keydown']) document.removeEventListener(event, interrupt, true);
            state.isRescheduling = false;
            state.stop = false;
            renderPanelBody();
        }
    }
    // -------------------- Student Search & Auto-Open Engine --------------------

    function isStudentPath(path = location.pathname) {
        return /^\/home\/tests\/assignments\/student\/[^/]+\/?$/i.test(path);
    }

    // Упрощение казахских букв полезно только для поиска. Личность сверяем без такой замены.
    function personKey(value) {
        return cleanText(value)
            .toLowerCase()
            .replace(/[\u2010-\u2015]/g, '-');
    }

    function samePerson(a, b) {
        return personKey(a).split(' ').length >= 2 && personKey(a) === personKey(b);
    }

    function surnameVariants(sheet) {
        if (!sheet || sheet.nameFromTab || sheet.studentNames?.length !== 1) return [];
        const m = /^([\p{L}-]+)\s*\(\s*([\p{L}-]+)\s*\)\s+([\p{L}-]+\s+[\p{L}-]+)$/u.exec(
            cleanText(sheet.studentName)
        );
        return m ? [m[1] + ' ' + m[3], m[2] + ' ' + m[3]] : [];
    }

    function listedSurname(sheet, name) {
        return surnameVariants(sheet).some((variant) => samePerson(variant, name));
    }

    function isSheetOpenOnPage(sheet, ctx) {
        return Boolean(
            sheet &&
            !sheet.nameFromTab &&
            sheet.studentNames?.length !== 0 &&
            !(sheet.studentNames?.length > 1) &&
            ctx?.isStudentPage &&
            (!sheet.directoryGroup || directoryGroup(ctx.groupName) === sheet.directoryGroup) &&
            samePerson(sheet.studentName, ctx.studentName)
        );
    }

    function contextProblem(sheet, ctx) {
        if (!sheet || !loadBank().length) return 'Загрузите банк тестов и транскрипт.';
        if (sheet.nameFromTab || personKey(sheet.studentName).split(' ').length < 2 || sheet.studentNames?.length > 1)
            return 'Нужно полное ФИО. Уточните его для этого листа.';
        if (
            sheet.directoryGroup &&
            samePerson(sheet.studentName, ctx.studentName) &&
            directoryGroup(ctx.groupName) !== sheet.directoryGroup
        )
            return 'Группа в карточке не совпадает с группой из базы студентов.';
        if (!isSheetOpenOnPage(sheet, ctx))
            return listedSurname(sheet, ctx.studentName)
                ? 'Сверьте группу и подтвердите фамилию из карточки.'
                : 'Откройте карточку студента из Excel и сверьте ФИО.';
        if (state.searchGroup && ctx.groupName && personKey(ctx.groupName) !== personKey(state.searchGroup))
            return 'Группа отличается от результата поиска. Откройте нужную карточку вручную.';
        if (!ctx.groupName || isStudentsTableSpinning() || !document.querySelector('.ant-descriptions'))
            return 'Дождитесь загрузки группы и данных студента.';
        if (state.langOverride === 'AUTO' && !ctx.lang) return 'Укажите отделение студента.';
        const fromFile = detectSpecialty('', '', sheet.excelSpecialty, sheet.excelFaculty).def;
        if (
            state.specOverride === 'AUTO' &&
            fromFile &&
            ctx.specialty &&
            fromFile.code !== ctx.specialty.code &&
            !(fromFile.family && fromFile.family === (ctx.specialty.family || ctx.specialty.code))
        )
            return 'Специальности в Excel и UTS различаются. Проверьте карточку и выберите специальность.';
        return '';
    }

    function isStudentsTabActive() {
        const tabWrap = document.querySelector('[data-node-key="students"]');
        if (tabWrap) {
            if (tabWrap.classList.contains('ant-tabs-tab-active')) return true;
            const roleTab = tabWrap.querySelector('[role="tab"]');
            if (roleTab && roleTab.getAttribute('aria-selected') === 'true') return true;
            return false;
        }
        return Boolean(document.querySelector('input[placeholder="ФИО или группа"]'));
    }

    function getStudentsTabButton() {
        const direct = document.querySelector('[data-node-key="students"] [role="tab"], [data-node-key="students"]');
        if (direct && isElementVisible(direct)) return direct;
        const tabs = Array.from(document.querySelectorAll('[role="tab"], .ant-tabs-tab'));
        return tabs.find((el) => isElementVisible(el) && /по\s+студентам/i.test(el.textContent || '')) || null;
    }

    function getStudentSearchInput() {
        const direct = document.querySelector('input[placeholder="ФИО или группа"]');
        if (direct && isElementVisible(direct)) return direct;
        if (!isStudentsTabActive()) return null;
        const candidates = Array.from(
            document.querySelectorAll('.ant-input-search input[type="search"], .ant-input-search input')
        );
        return (
            candidates.find(
                (el) => isElementVisible(el) && /фио|студент|групп/i.test(el.getAttribute('placeholder') || '')
            ) || null
        );
    }

    function getStudentsTableRows() {
        const tables = document.querySelectorAll('.ant-table table');
        for (const table of tables) {
            if (!isElementVisible(table)) continue;
            const headers = Array.from(table.querySelectorAll('thead th')).map((th) =>
                th.textContent.trim().toLowerCase()
            );
            const nameIdx = headers.findIndex((h) => h.includes('студент'));
            if (nameIdx === -1) continue;
            const groupIdx = headers.findIndex((h) => h.includes('группа'));

            const rows = [];
            const trs = table.querySelectorAll('tbody tr[data-row-key]');
            for (const tr of trs) {
                if (
                    tr.classList.contains('ant-table-measure-row') ||
                    tr.classList.contains('ant-table-placeholder')
                ) {
                    continue;
                }
                const cells = tr.children;
                if (!cells || cells.length <= nameIdx) continue;
                const nameCell = cells[nameIdx];
                const strongEl = nameCell.querySelector('strong');
                const secEl = nameCell.querySelector('.ant-typography-secondary');
                const faculty = secEl ? secEl.textContent.replace(/\s+/g, ' ').trim() : '';
                const firstLine = nameCell.innerText?.split('\n')[0] || nameCell.textContent || '';
                const name = cleanText(
                    strongEl?.textContent ||
                        (faculty && firstLine.endsWith(faculty) ? firstLine.slice(0, -faculty.length) : firstLine)
                );
                if (!name) continue;
                const group =
                    groupIdx !== -1 && cells[groupIdx]
                        ? (cells[groupIdx].textContent || '').replace(/\s+/g, ' ').trim()
                        : '';
                rows.push({
                    tr,
                    rowKey: tr.getAttribute('data-row-key') || '',
                    name,
                    faculty,
                    group,
                    clickTarget: strongEl || nameCell || tr,
                });
            }
            return rows;
        }
        return [];
    }

    function isStudentsTableSpinning() {
        const spinners = document.querySelectorAll(
            '.ant-table-wrapper .ant-spin-spinning, .ant-spin-nested-loading > div > .ant-spin-spinning'
        );
        for (const sp of spinners) {
            if (isElementVisible(sp)) return true;
        }
        return false;
    }

    function getStudentsResultCountText() {
        const badge = document.querySelector('.ant-badge-count');
        if (!badge) return '';
        return (badge.getAttribute('title') || badge.textContent || '').trim();
    }

    function buildStudentSearchQueries(target) {
        const queries = [];
        const seen = new Set();
        const add = (q) => {
            const clean = String(q || '')
                .replace(/\s+/g, ' ')
                .trim();
            if (!clean) return;
            const key = clean.toLowerCase();
            if (!seen.has(key)) {
                seen.add(key);
                queries.push(clean);
            }
        };

        const rawList =
            Array.isArray(target.studentNames) && target.studentNames.length > 0
                ? target.studentNames
                : [target.studentName];
        const primary = String(rawList[0] || target.studentName || '')
            .replace(/\s+/g, ' ')
            .trim();
        const words = primary.split(' ').filter(Boolean);

        add(primary);
        const variants = surnameVariants(target);
        if (variants.length) {
            variants.forEach(add);
            return queries;
        }
        if (words.length >= 3) {
            add(`${words[0]} ${words[1]}`);
        }
        const foldedPrimary = foldKazCyr(primary);
        if (foldedPrimary && foldedPrimary !== normText(primary)) {
            add(foldedPrimary);
            const fWords = foldedPrimary.split(' ').filter(Boolean);
            if (fWords.length >= 3) {
                add(`${fWords[0]} ${fWords[1]}`);
            }
        }
        if (words[0] && words[0].length >= 3) {
            add(words[0]);
            const fFirst = foldKazCyr(words[0]);
            if (fFirst && fFirst !== normText(words[0])) {
                add(fFirst);
            }
        }
        return queries;
    }

    function pickBestStudentRow(rows, target) {
        if (target.directoryGroup) {
            const matches = rows.filter(
                (r) => samePerson(r.name, target.studentName) && directoryGroup(r.group) === target.directoryGroup
            );
            if (matches.length === 1 && target.directoryGroup) return { kind: 'one', match: { row: matches[0] } };
            return { kind: matches.length ? 'ambiguous' : 'none', matches };
        }
        const exact = rows.filter((r) => samePerson(r.name, target.studentName) || listedSurname(target, r.name));
        if (exact.length > 1) return { kind: 'ambiguous', matches: exact };
        const possible = rows.filter((r) => {
            const a = foldNameForCompare(r.name).split(' '),
                b = foldNameForCompare(target.studentName).split(' ');
            return a[0] && (a[0] === b[0] || (a[1] === b[1] && levenshtein(a[0], b[0]) <= 1));
        });
        // Уникальное полное ФИО позволяет открыть карточку. Язык и ОП
        // проверяем по самой карточке до заполнения, а не по догадке о группе.
        if (exact.length === 1 && !target.nameFromTab && !(target.studentNames?.length > 1))
            return { kind: 'one', match: { row: exact[0] } };
        return { kind: possible.length ? 'ambiguous' : 'none', matches: possible };
    }
    async function runSingleSearchQuery(searchInput, query, retry = true) {
        const searchPath = location.pathname;
        const prevKeys = getStudentsTableRows()
            .map((r) => r.rowKey)
            .join('|');
        const prevBadge = getStudentsResultCountText();

        searchInput.focus();
        await sleep(30);
        insist(!state.stop && searchInput.isConnected && searchPath === location.pathname, 'Поиск остановлен.');
        setReactInputValue(searchInput, query);
        await sleep(50);
        searchInput = getStudentSearchInput() || searchInput;

        insist(
            !state.stop &&
                searchInput.isConnected &&
                searchPath === location.pathname &&
                personKey(searchInput.value) === personKey(query),
            'Запрос изменён. Повторите поиск.'
        );
        const wrap = searchInput.closest('.ant-input-search');
        const searchBtn = wrap ? wrap.querySelector('.ant-input-search-btn') : null;
        if (searchBtn) {
            searchBtn.click();
        } else {
            searchInput.dispatchEvent(
                new KeyboardEvent('keydown', {
                    key: 'Enter',
                    code: 'Enter',
                    keyCode: 13,
                    which: 13,
                    bubbles: true,
                    cancelable: true,
                })
            );
        }

        const started = Date.now();
        let sawChange = false;
        while (Date.now() - started < 7500) {
            await sleep(100);
            searchInput = getStudentSearchInput() || searchInput;
            if (state.stop || searchPath !== location.pathname) throw Error('Поиск остановлен.');
            if (personKey(searchInput.value) !== personKey(query)) {
                if (retry && !cleanText(searchInput.value) && sameQueue() && !isAnyAntModalVisible()) {
                    await sleep(350);
                    const fresh = getStudentSearchInput();
                    if (
                        fresh &&
                        !fresh.value &&
                        !state.stop &&
                        sameQueue() &&
                        searchPath === location.pathname &&
                        !isAnyAntModalVisible()
                    )
                        return runSingleSearchQuery(fresh, query, false);
                    if (fresh && personKey(fresh.value) === personKey(query)) continue;
                }
                throw Error('Поле поиска изменилось. Нажмите «Найти студента» для повтора.');
            }
            const spinning = isStudentsTableSpinning();
            const keysNow = getStudentsTableRows()
                .map((r) => r.rowKey)
                .join('|');
            const badgeNow = getStudentsResultCountText();
            if (spinning || keysNow !== prevKeys || badgeNow !== prevBadge) {
                sawChange = true;
            }
            if (!spinning && (sawChange || Date.now() - started >= 1800)) {
                break;
            }
        }
        await sleep(220);
        return getStudentsTableRows();
    }

    async function openStudentRow(row) {
        dispatchMouseClickSequence(row.clickTarget);
        const started = Date.now();
        while (Date.now() - started < 2200) {
            if (state.stop) break;
            if (/\/home\/tests\/assignments\/student\//i.test(window.location.pathname)) {
                const waitCard = Date.now();
                while (!state.stop && Date.now() - waitCard < 7000) {
                    const h3 = document.querySelector('h3.ant-typography');
                    if (
                        h3 &&
                        h3.textContent.trim() &&
                        document.querySelector('.ant-descriptions') &&
                        !isStudentsTableSpinning()
                    ) {
                        await sleep(250);
                        return { navigatedSpa: true };
                    }
                    await sleep(80);
                }
                return { navigatedSpa: true };
            }
            await sleep(70);
        }
        return { navigatedSpa: false };
    }

    async function executeStudentSearchOnPage(target) {
        if (!target || busy() || isAnyAntModalVisible()) return;
        state.stop = false;
        state.failedStudent = null;
        state.isSearchingStudent = true;
        renderPanelBody();

        try {
            // Wait for React SPA mount on /home/tests/assignments
            const waitMount = Date.now();
            while (Date.now() - waitMount < 6000) {
                if (getStudentSearchInput() || getStudentsTabButton()) break;
                await sleep(100);
            }

            if (state.stop) return setPanelStatus('Поиск остановлен.');
            if (!isStudentsTabActive()) {
                const tabBtn = getStudentsTabButton();
                if (tabBtn) {
                    setPanelStatus('Переключаю на вкладку «По студентам»...');
                    dispatchMouseClickSequence(tabBtn);
                    const waitTab = Date.now();
                    while (Date.now() - waitTab < 3000) {
                        if (isStudentsTabActive() && getStudentSearchInput()) break;
                        await sleep(80);
                    }
                }
            }

            let searchInput = getStudentSearchInput();
            if (!searchInput) {
                const waitInput = Date.now();
                while (Date.now() - waitInput < 2500) {
                    searchInput = getStudentSearchInput();
                    if (searchInput) break;
                    await sleep(80);
                }
            }

            if (!searchInput) {
                setPanelStatus('Не найдено поле поиска студентов на странице.', true);
                return;
            }

            // Wait for initial students table load if still spinning
            const waitInitSpin = Date.now();
            while (Date.now() - waitInitSpin < 3000 && isStudentsTableSpinning()) {
                await sleep(100);
            }

            const queries = buildStudentSearchQueries(target);
            if (queries.length === 0) {
                setPanelStatus('В листе Excel нет ФИО для поиска.', true);
                return;
            }

            let ambiguousMatches = null;
            const address = location.pathname;
            for (const q of queries) {
                if (state.stop || address !== location.pathname || !searchInput.isConnected || !sameQueue())
                    throw Error('Поиск остановлен.');
                setPanelStatus('Ищу «' + q + '»…');
                const rows = await runSingleSearchQuery(searchInput, q);
                searchInput = getStudentSearchInput() || searchInput;
                if (
                    state.stop ||
                    address !== location.pathname ||
                    !searchInput.isConnected ||
                    personKey(searchInput.value) !== personKey(q) ||
                    isStudentsTableSpinning() ||
                    !sameQueue()
                )
                    throw Error('Страница или запрос изменились. Повторите поиск.');
                const pick = pickBestStudentRow(rows, target);
                if (pick.kind === 'one') {
                    const matchedRow = pick.match.row;
                    const current = getStudentsTableRows().find((r) => r.tr === matchedRow.tr);
                    insist(
                        current &&
                            samePerson(current.name, matchedRow.name) &&
                            (samePerson(current.name, target.studentName) || listedSurname(target, current.name)) &&
                            current.group === matchedRow.group &&
                            current.rowKey === matchedRow.rowKey,
                        'Результаты поиска изменились. Повторите поиск.'
                    );
                    if (isPaginated(matchedRow.tr.closest('.ant-table-wrapper') || document)) {
                        setPanelStatus('Результаты на нескольких страницах. Выберите студента вручную.', 'warn');
                        return;
                    }
                    setPanelStatus(
                        `Найден студент: ${matchedRow.name}${matchedRow.group ? ` (${matchedRow.group})` : ''}. Открываю...`
                    );
                    state.searchGroup = matchedRow.group;
                    const nav = await openStudentRow(matchedRow);
                    if (
                        !nav.navigatedSpa &&
                        !state.stop &&
                        sameQueue() &&
                        location.pathname === address &&
                        !isAnyAntModalVisible() &&
                        !isStudentsTableSpinning() &&
                        personKey(getStudentSearchInput()?.value) === personKey(q)
                    ) {
                        const live = pickBestStudentRow(getStudentsTableRows(), target);
                        const row = live.match?.row;
                        if (
                            live.kind === 'one' &&
                            row.rowKey &&
                            row.rowKey === matchedRow.rowKey &&
                            row.group === matchedRow.group &&
                            !isPaginated(row.tr.closest('.ant-table-wrapper') || document) &&
                            !['.', '..'].includes(row.rowKey)
                        ) {
                            requireTab();
                            gmSet(KEY_PENDING_SEARCH, {
                                reopenOnly: true,
                                ts: Date.now(),
                                revision: loadQueue().revision,
                                expectedName: row.name,
                                expectedGroup: row.group,
                            });
                            location.assign('/home/tests/assignments/student/' + encodeURIComponent(row.rowKey));
                            return;
                        }
                    }
                    const found = readStudentPageContext(target);
                    if (
                        !nav.navigatedSpa ||
                        !samePerson(found.studentName, matchedRow.name) ||
                        (!isSheetOpenOnPage(target, found) && !listedSurname(target, found.studentName)) ||
                        (matchedRow.group && personKey(matchedRow.group) !== personKey(found.groupName))
                    )
                        throw Error('Открытая карточка не подтверждена. Сверьте ФИО и группу.');
                    if (nav.navigatedSpa) {
                        lastUrl = window.location.href;
                        state.rows = [];
                        recomputeMatches();
                        setPanelStatus(
                            `Открыт студент: ${matchedRow.name}${matchedRow.group ? ` (${matchedRow.group})` : ''} ✓`
                        );
                        setTimeout(() => {
                            if (busy() || state.openPickerIdx !== -1 || state.activeTab !== 'assign') return;
                            recomputeMatches();
                            renderPanelBody();
                        }, 1200);
                    }
                    return;
                }

                if (pick.kind === 'ambiguous') {
                    ambiguousMatches = pick.matches;
                    if (q.includes(' ')) {
                        break;
                    }
                }
            }

            state.failedStudent = target;
            if (ambiguousMatches && ambiguousMatches.length > 0) {
                setPanelStatus(
                    'Нет единственного точного совпадения. Сверьте ФИО и группу, откройте карточку вручную.',
                    'warn'
                );
            } else {
                setPanelStatus(
                    `Студент «${target.studentName || queries[0]}» не найден. Уточните ФИО в поиске на странице.`,
                    true
                );
            }
        } catch (e) {
            console.error('[UTS Batch] Student search error', e);
            setPanelStatus(`Ошибка поиска студента: ${e.message || e}`, true);
        } finally {
            if (/^\/home\/tests\/assignments\/?$/.test(location.pathname)) lastUrl = location.href;
            state.isSearchingStudent = false;
            renderPanelBody();
        }
    }

    async function findAndOpenStudent(sheet, { isAuto = false } = {}) {
        if (!sheet || busy()) return;
        if (isAnyAntModalVisible()) return setPanelStatus('Закройте открытое окно UTS перед поиском.', 'warn');
        if (!sameQueue()) return setPanelStatus('Очередь изменилась в другой вкладке. Нажмите «Обновить».', true);
        if (sheet.nameFromTab || !sheet.studentName || sheet.studentNames?.length > 1)
            return setPanelStatus('Уточните ФИО для этого листа.', 'warn');

        const pageCtx = readStudentPageContext(sheet);
        if (isSheetOpenOnPage(sheet, pageCtx)) {
            if (!isAuto) {
                setPanelStatus(`Студент «${pageCtx.studentName}» уже открыт на странице.`);
            }
            return;
        }

        const isAssignmentsIndex = /^\/home\/tests\/assignments\/?$/i.test(window.location.pathname);
        if (!isAssignmentsIndex) {
            if (!tabToken) return setPanelStatus('Нужен доступ к хранилищу вкладки для перехода.', true);
            gmSet(KEY_PENDING_SEARCH, { revision: loadQueue().revision, ts: Date.now() });
            setPanelStatus(`Переход в «По студентам» для поиска: ${sheet.studentName}...`);
            window.location.href = `${window.location.origin}/home/tests/assignments?view=students`;
            return;
        }

        await executeStudentSearchOnPage(sheet);
    }

    // -------------------- Panel State & UI --------------------

    const state = {
        activeTab: 'assign',
        langOverride: 'AUTO',
        specOverride: 'AUTO',
        rows: [], // { subject, status, test, candidates, existingStatus, checked, dictKey, hasDeptVariants, deptNote }
        openPickerIdx: -1,
        pickerQuery: '',
        pickerUseSpec: false,
        dictSearch: '',
        manual: new Map(),
        remember: true,
        revealSheet: false,
        searchGroup: '',
        filter: 'all',
        importing: false,
        stop: false,
        contextKey: '',
        selectionKey: '',
        changed: false,
        isRunning: false,
        isSearchingStudent: false,
        isRescheduling: false,
        statusText: '',
        statusIsError: false,
    };

    function busy() {
        return (
            state.scanning || state.isRunning || state.isSearchingStudent || state.isRescheduling || state.importing
        );
    }

    function sameQueue() {
        const stored = gmGet(KEY_QUEUE, null);
        return stored?.revision === loadQueue().revision && (stored?.activeIndex || 0) === loadQueue().activeIndex;
    }

    function resetSelection() {
        state.failedStudent = null;
        undoEntry = null;
        forgetHistory();
        state.langOverride = state.specOverride = 'AUTO';
        state.rows = [];
        state.openPickerIdx = -1;
        state.filter = 'all';
        state.manual.clear();
        state.selectionKey = '';
        state.revealSheet = true;
        state.contextKey = '';
        state.searchGroup = '';
        state.statusText = '';
    }

    function injectStyles() {
        if (document.getElementById(STYLE_ID)) return;
        const style = document.createElement('style');
        style.id = STYLE_ID;
        style.textContent = `
#${FAB_ID}, #${PANEL_ID} {
    position:fixed; right:18px; z-index:2147483639; color-scheme:light;
    color:#18283f; background:#fff; font:14px/1.42 "Segoe UI",system-ui,sans-serif;
    border:1px solid #cedaea; border-radius:14px; box-sizing:border-box; accent-color:#175bd3;
    box-shadow:0 10px 36px #152c511f,0 2px 6px #152c510d;
}
#${FAB_ID} {
    bottom:112px; display:inline-flex; align-items:center; gap:8px; padding:10px 16px; border-radius:10px;
    font-weight:600; cursor:pointer; color:#144fab; border-color:#a8c4ef;
}
#${FAB_ID} svg {width:18px;height:18px;fill:none;stroke:currentColor;stroke-width:1.8}
#${FAB_ID}:hover {background:#edf4ff}
#${FAB_ID}[hidden],#${PANEL_ID} [hidden] {display:none!important}
#${PANEL_ID} {
  top:18px; width:min(836px,calc(100vw - 26px)); max-height:calc(100dvh - 128px);
    display:none; flex-direction:column; overflow:hidden; overflow-wrap:anywhere;
}
#${PANEL_ID}.ub-collapsed {width:min(386px,calc(100vw - 24px));}
#${PANEL_ID}.ub-collapsed .ub-content,#${PANEL_ID}.ub-collapsed .ub-tabs {display:none}
#${PANEL_ID}.ub-collapsed .ub-header-meta {display:none!important}
#${PANEL_ID} * {box-sizing:border-box}
#${PANEL_ID} button,#${PANEL_ID} input,#${PANEL_ID} select {font:inherit;max-width:100%;min-width:0}
#${PANEL_ID} button {cursor:pointer; font-size:13px; font-weight:600; line-height:1.3}
#${PANEL_ID} button:disabled {cursor:not-allowed;opacity:.6}
#${PANEL_ID} input[type=checkbox] {width:16px;height:16px;vertical-align:middle;margin:0 4px 2px 0;cursor:pointer}
#${PANEL_ID} :focus-visible,#${FAB_ID}:focus-visible {outline:3px solid #83b4ff;outline-offset:1px}
#${PANEL_ID} label {color:#314763;cursor:pointer}
#${PANEL_ID} .ub-header, #${PANEL_ID} .ub-row, #${PANEL_ID} .ub-header-actions,
#${PANEL_ID} .ub-header-title-wrap, #${PANEL_ID} .ub-ctx-bar, #${PANEL_ID} .ub-ctx-field,
#${PANEL_ID} .ub-chips {display:flex;align-items:center;gap:8px;min-width:0;flex-wrap:wrap}
#${PANEL_ID} .ub-header {
    justify-content:space-between; flex-wrap:nowrap; padding:10px 16px; cursor:move;
    background:linear-gradient(105deg,#edf4ff,#fff 78%);user-select:none;font-size:16px;font-weight:650
}
#${PANEL_ID} .ub-header-actions {flex-shrink:0;gap:3px}
#${PANEL_ID} .ub-header-meta {font-size:12px;color:#38547c;font-weight:500;font-variant-numeric:tabular-nums}
#${PANEL_ID} .ub-brand {display:flex;align-items:center;gap:8px}
#${PANEL_ID} .ub-brand svg {width:27px;height:27px;background:#1558be;border-radius:7px;stroke:white;fill:none;stroke-width:1.7;padding:4px}
#${PANEL_ID} .ub-current {display:none;background:none;border:none;color:#164b92;padding:2px 0;text-align:left}
#${PANEL_ID} .ub-current:hover {text-decoration:underline}
#${PANEL_ID}.ub-scrolled:not(.ub-collapsed) .ub-current {display:block;font-size:13px;max-width:min(460px,50vw);overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
#${PANEL_ID}.ub-scrolled:not(.ub-collapsed) .ub-brand,#${PANEL_ID}.ub-scrolled .ub-header-meta {display:none!important}
#${PANEL_ID}.ub-scrolled .ub-header-title-wrap {min-height:27px}
#${PANEL_ID} .ub-icon-btn {font-size:20px;line-height:1;width:30px;height:30px;border:0;background:transparent;border-radius:6px;color:#415575}
#${PANEL_ID} .ub-icon-btn:hover {background:#e8effb}
#${PANEL_ID} .ub-tabs {display:flex;flex-wrap:wrap;gap:0 10px;padding:0 16px;border-bottom:1px solid #d7e1ee}
#${PANEL_ID} .ub-tab {padding:8px 4px 10px;background:transparent;border:0;border-bottom:3px solid transparent;color:#51627b}
#${PANEL_ID} .ub-tab-active {color:#124db5;border-color:#2467d8}
#${PANEL_ID} .ub-tab-badge {background:#a83a1d;color:white;border-radius:10px;font-size:11px;padding:0 6px;margin-left:5px}
#${PANEL_ID} .ub-content {
    background:#f4f7fc; padding:12px 14px; overflow:auto; min-height:0;
    display:flex;flex-direction:column;gap:10px; overscroll-behavior:contain;scroll-padding:54px 0 110px
}
#${PANEL_ID} .ub-content>* {flex-shrink:0}
#${PANEL_ID} .ub-card,#${PANEL_ID} .ub-file-bar,#${PANEL_ID} .ub-picker-box {
    display:grid;gap:9px;background:#fff;border:1px solid #dce5f0;border-radius:10px;
    padding:12px 14px;grid-template-columns:minmax(0,1fr)
}
#${PANEL_ID} .ub-file-bar {padding:8px 12px}
#${PANEL_ID} .ub-name {font-size:16px}
#${PANEL_ID} .ub-muted {font-size:12px;color:#526681;margin-top:2px}
#${PANEL_ID} .ub-muted:empty {display:none}
#${PANEL_ID} .ub-spread,#${PANEL_ID} .ub-ctx-bar {justify-content:space-between}
#${PANEL_ID} .ub-ctx-bar {border-top:1px solid #e6ebf3;padding-top:9px;font-size:13px}
#${PANEL_ID} .ub-btn,#${PANEL_ID} .ub-chip,#${PANEL_ID} .ub-seg button {
    color:#264067;border:1px solid #c3d0e0;border-radius:7px;padding:8px 12px;background:#fff;min-height:34px;
}
#${PANEL_ID} .ub-btn-sm,#${PANEL_ID} .ub-chip,#${PANEL_ID} .ub-seg button {padding:5px 9px;min-height:30px;font-size:12px}
#${PANEL_ID} .ub-chip {border-radius:20px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
#${PANEL_ID} .ub-chips {gap:6px;max-height:108px;overflow:auto;padding:2px}
#${PANEL_ID} .ub-filename {font-size:13px;max-width:100%;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
#${PANEL_ID} [data-ub-replace-trigger] {border-color:#aac4e9;color:#174b98;background:#f3f8ff}
#${PANEL_ID} .ub-filename {font-weight:600;flex:1 1 180px;min-width:0}
#${PANEL_ID} .ub-student [data-ub-source-site],#${PANEL_ID} .ub-student [data-ub-source-excel] {display:grid;grid-template-columns:48px minmax(0,1fr);align-items:baseline;gap:6px;margin-top:4px}
#${PANEL_ID} .ub-student .ub-muted b {text-align:center;border-radius:4px;font-size:11px;padding:1px 3px;background:#eaf2ff;color:#194b91}
#${PANEL_ID} .ub-student [data-ub-source-excel] b {background:#e6f5ee;color:#176241}
#${PANEL_ID} .ub-row-warn td:first-child {box-shadow:inset 3px 0 #e6a431}
#${PANEL_ID} .ub-row-warn [data-ub-open-picker] {color:#804600;border-color:#e3bc76;background:#fffaf0}
#${PANEL_ID} .ub-student {padding:11px 14px;border-left:4px solid #3472d6}
#${PANEL_ID} .ub-student:has(.ub-success) {border-left-color:#249363}
#${PANEL_ID} .ub-student .ub-name {font-weight:650}
#${PANEL_ID} .ub-btn-ghost {background:transparent;border-color:transparent;color:#495e7c}
#${PANEL_ID} .ub-btn:hover:not(:disabled),#${PANEL_ID} .ub-chip:hover {border-color:#367be7;color:#0a50c8;background:#f1f6ff}
#${PANEL_ID} .ub-seg {display:flex;gap:3px;flex-wrap:wrap}
#${PANEL_ID} .ub-seg .ub-seg-active,#${PANEL_ID} .ub-chip-active,#${PANEL_ID} .ub-filter-active {color:#0b4eb8;background:#e5efff;border-color:#7ba6ed}
#${PANEL_ID} .ub-chip-done,#${PANEL_ID} .ub-chip.ub-chip-done:hover {color:#09623e;background:#e0f7e9;border-color:#8fd1a9}
#${PANEL_ID} .ub-chip-active {box-shadow:inset 0 0 0 1px currentColor}
#${PANEL_ID} .ub-chip-done.ub-chip-active {color:#075438;background:#cdf4dd;border-color:#137541}
#${PANEL_ID} .ub-success {color:#09623e}
#${PANEL_ID} .ub-actions .ub-btn-primary {min-width:166px}
#${PANEL_ID} .ub-btn-primary {color:white;background:#175bc7;border-color:#175bc7}
#${PANEL_ID} .ub-btn-primary:hover:not(:disabled) {background:#1049a8;color:white}
#${PANEL_ID} .ub-btn-danger,#${PANEL_ID} .ub-danger-row {background:#fff4f2;border:1px solid #f0c2b8;color:#aa2814}
#${PANEL_ID} .ub-danger-row {padding:10px;border-radius:8px}
#${PANEL_ID} .ub-dropzone {text-align:center;border:1.5px dashed #86afea;border-radius:10px;padding:20px;background:#f8fbff}
#${PANEL_ID} .ub-dropzone .ub-muted {margin-top:8px}
#${PANEL_ID} .ub-dragover {outline:3px solid #4285e5;background:#dfecff}
#${PANEL_ID} .ub-input,#${PANEL_ID} .ub-select {border:1px solid #bdcde1;color:#163150;padding:7px 9px;border-radius:7px;background:#fff}
#${PANEL_ID} .ub-input:disabled {background:#f2f5fa;color:#586981}
#${PANEL_ID} .ub-ctx-field .ub-select {max-width:min(290px,100%);padding:5px}
#${PANEL_ID} .ub-setting-grid {display:grid;grid-template-columns:repeat(auto-fit,minmax(min(212px,100%),1fr));gap:12px}
#${PANEL_ID} .ub-setting-grid input {flex:1}
#${PANEL_ID} .ub-card label>.ub-input,#${PANEL_ID} .ub-card label>select[data-ub-cfg] {display:block;width:100%;margin-top:4px}
#${PANEL_ID} .ub-grid {background:white;border:1px solid #d6e1ef;border-radius:9px}
#${PANEL_ID} .ub-table {width:100%;border-collapse:separate;border-spacing:0;table-layout:fixed;font-size:13px}
#${PANEL_ID} th,#${PANEL_ID} td {padding:10px 7px;text-align:left;vertical-align:top;border-bottom:1px solid #e1e8f2}
#${PANEL_ID} .ub-table th {background:#eaf0f8;position:sticky;top:-12px;color:#354967;font-size:12px;z-index:2}
#${PANEL_ID} .ub-table td:first-child {text-align:center}
#${PANEL_ID} .ub-row-warn {background:#fffbf0}
#${PANEL_ID} .ub-row-muted {background:#f2f5f9;color:#526583}
#${PANEL_ID} .ub-test-row,#${PANEL_ID} .ub-cand-item {display:flex;justify-content:space-between;gap:8px;text-align:left;align-items:flex-start}
#${PANEL_ID} .ub-cand-item {padding:9px;border-bottom:1px solid #e1e8ef;align-items:center;font-size:13px;gap:12px}
#${PANEL_ID} .ub-cand-item:hover {background:#edf4ff}
#${PANEL_ID} .ub-test-row button,#${PANEL_ID} .ub-cand-item button {flex-shrink:0}
#${PANEL_ID} .ub-picker-box {border-color:#90b4ed;text-align:left}
#${PANEL_ID} .ub-cand-list {max-height:min(300px,36vh);overflow:auto;overscroll-behavior:contain}
#${PANEL_ID} .ub-badge,#${PANEL_ID} .ub-inline-tag {display:inline-block;padding:2px 6px;border-radius:5px;font-size:11px;font-weight:600}
#${PANEL_ID} .ub-badge-green,#${PANEL_ID} .ub-btn-done-pill {background:#e5f6ef;color:#136347}
#${PANEL_ID} .ub-progress {padding:12px 16px 15px;background:linear-gradient(110deg,#eef5ff,#f0fcfa);color:#173d74;font-size:13px;font-weight:600;border-top:1px solid #d3e2f5;font-variant-numeric:tabular-nums}
#${PANEL_ID} .ub-progress progress {position:absolute;width:1px;height:1px;clip-path:inset(50%)}
#${PANEL_ID} .ub-track {margin-top:9px;height:9px;position:relative;background:#d6e4f5;box-shadow:inset 0 1px 2px #1134681a;border-radius:9px}
#${PANEL_ID} .ub-track i {display:block;height:100%;width:var(--ub-filled,0%);background:linear-gradient(100deg,#634cd7,#146fe2 48%,#00ad9f);border-radius:inherit;position:relative;transition:width .3s ease-out}
#${PANEL_ID} .ub-track i:after {content:"";position:absolute;right:-5px;top:-2px;width:9px;height:9px;border:2px solid white;border-radius:5px;background:#069e9c;transform:rotate(45deg);box-shadow:0 0 0 3px #06ae9b30,0 0 10px #00b9b87a}
#${PANEL_ID} .ub-track i:before {content:"";position:absolute;inset:0;border-radius:inherit;background:linear-gradient(110deg,transparent 30%,#ffffff80,transparent 70%) no-repeat;background-size:90px 100%;animation:ubFlow 1.9s linear infinite}
@keyframes ubFlow{from{background-position:-100px 0}to{background-position:calc(100% + 100px) 0}}
@media(prefers-reduced-motion:reduce){#${PANEL_ID} .ub-track i:before{animation:none}#${PANEL_ID} .ub-track i{transition:none}}
#${PANEL_ID} .ub-reviewbar,#${PANEL_ID} .ub-issue,#${PANEL_ID} .ub-notices{display:flex;gap:6px;align-items:center;flex-wrap:wrap}
#${PANEL_ID} .ub-review-head {margin-bottom:6px}
#${PANEL_ID} .ub-review-errors,#${PANEL_ID} .ub-word{color:#9b261e;background:#ffebe8;border-color:#fac0b8}
#${PANEL_ID} .ub-word{border-radius:3px;padding:1px 2px}
#${PANEL_ID} .ub-review-warn{color:#734400;background:#fff4d7;border-color:#edd18e;text-align:left}
#${PANEL_ID} .ub-notices:not(:empty){max-height:15vh;overflow:auto;margin-bottom:6px}
#${PANEL_ID} .ub-notices .ub-mismatch-bar{margin:0}
#${PANEL_ID} .ub-issue-list{max-height:30vh;overflow:auto;display:block}
#${PANEL_ID} .ub-issue{font-size:13px;padding:6px 0}
#${PANEL_ID} .ub-issue+.ub-issue{border-top:1px solid #e0e7f2}
#${PANEL_ID} .ub-issue>div{flex:1 1 190px}
#${PANEL_ID} .ub-edited{color:#6541a0;font-size:12px;font-weight:600;margin-top:3px}
#${PANEL_ID} tr[data-ub-line]:focus>td{background:#e0efff;box-shadow:inset 0 2px #498de9,inset 0 -2px #498de9}
#${PANEL_ID} .ub-possible {margin-top:5px;text-align:left;font-size:12px;background:#fff3d5;color:#7e4700;padding:5px 7px;border-radius:5px}
#${PANEL_ID} .ub-possible summary {cursor:pointer;font-weight:600}
#${PANEL_ID} .ub-badge-blue,#${PANEL_ID} .ub-inline-tag {background:#e7efff;color:#1f4fa0}
#${PANEL_ID} .ub-badge-yellow,#${PANEL_ID} .ub-mismatch-bar {background:#fff0cd;color:#794600}
#${PANEL_ID} .ub-mismatch-bar {border-radius:6px;font-size:13px;padding:6px 10px}
#${PANEL_ID} .ub-batch {border:1px solid #cfdded;border-radius:10px;overflow:hidden;margin:7px 0}
#${PANEL_ID} .ub-batch>.ub-row {padding:7px 10px;font-size:13px;font-weight:600;background:#eaf2ff;color:#153d79;font-variant-numeric:tabular-nums}
#${PANEL_ID} .ub-batch label {display:flex;align-items:center;gap:9px;line-height:1.4}
#${PANEL_ID} .ub-batch>label {padding:10px;display:grid;grid-template-columns:auto 1fr minmax(90px,31%);font-size:13px;border-top:1px solid #e5edf7;overflow-wrap:anywhere}
#${PANEL_ID} .ub-batch>label:hover {background:#f4f8ff}
#${PANEL_ID} .ub-batch>label:has(input:checked) {background:#edf6ff;box-shadow:inset 3px 0 #2471db;color:#124990}
#${PANEL_ID} .ub-batch small {font-size:12px;color:#50637d;text-align:right}
#${PANEL_ID} .ub-batch>label:has(input:disabled) small {color:#9b4209}
#${PANEL_ID} [data-move-date] {min-width:0;width:100px;font-variant-numeric:tabular-nums}
#${PANEL_ID} [data-move-date][type=date] {flex:1.5}
#${PANEL_ID} [data-move-search] {flex:1;min-width:135px}
#${PANEL_ID} .ub-actions {
    position:sticky;bottom:-12px;background:white;z-index:3;border-top:1px solid #d1ddea;
    margin:0 -14px -12px;padding:12px 14px;box-shadow:0 -4px 10px #102b5308;font-size:13px
}
#${PANEL_ID} .ub-actions .ub-mismatch-bar {margin-bottom:7px}
#${PANEL_ID} .ub-status-bar {display:none;font-size:13px;padding:9px 14px;max-height:20vh;overflow:auto;flex-shrink:0}
#${PANEL_ID} .ub-difference {background:#fff0c7;color:#794100;border-bottom:1px solid #d99525;padding:1px 3px;border-radius:3px;font-weight:600}
#${PANEL_ID}.ub-side-small .ub-header-meta {display:none!important}
#${PANEL_ID}.ub-side-small .ub-header {padding:6px 8px;font-size:14px}
#${PANEL_ID}.ub-side-small .ub-content {padding:8px;gap:6px}
#${PANEL_ID}.ub-side-small .ub-actions {margin:0 -8px -8px;bottom:-8px;padding:8px}
#${PANEL_ID}.ub-side-small .ub-table thead {display:none}
#${PANEL_ID}.ub-side-small .ub-table,#${PANEL_ID}.ub-side-small tbody {display:block}
#${PANEL_ID}.ub-side-small .ub-table tr {display:grid;grid-template-columns:30px 1fr;padding:6px;border-bottom:1px solid #d6e1ef}
#${PANEL_ID}.ub-side-small .ub-table td {grid-column:2;border:none;padding:3px;text-align:left}
#${PANEL_ID}.ub-side-small .ub-table td:first-child {grid-column:1;grid-row:1/4}
#${PANEL_ID}.ub-side-small .ub-table td[colspan] {grid-column:1/-1}
#${PANEL_ID}.ub-side-small .ub-cand-item {flex-wrap:wrap}
#${PANEL_ID}.ub-edge .ub-header-title-wrap {display:none}
#${PANEL_ID}.ub-edge .ub-progress span,#${PANEL_ID}.ub-edge .ub-status-bar {white-space:normal;overflow-wrap:anywhere;max-height:9em;overflow:auto}
#${PANEL_ID}.ub-edge .ub-header-actions {flex-wrap:wrap;flex-shrink:1}
#${PANEL_ID}.ub-edge .ub-header {padding:3px}
#${PANEL_ID} .ub-filters {background:#e7edf6;padding:3px;gap:2px;border-radius:9px}
#${PANEL_ID} .ub-filters button {background:transparent;color:#415575;border-color:transparent;font-variant-numeric:tabular-nums}
#${PANEL_ID} .ub-filters button.ub-filter-active {background:white;color:#134ea7;box-shadow:0 1px 4px #193c7026}
#${PANEL_ID} .ub-filters button.ub-attention {color:#864800;background:#fff3d6}
#${PANEL_ID} .ub-filters button.ub-filter-active.ub-attention {border-color:#dfaa4b}
#${PANEL_ID} .ub-table tr:focus-within>td,#${PANEL_ID} .ub-table tr:has([data-ub-row-check]):hover>td {background:#eef5ff}
#${PANEL_ID} .ub-table tr.ub-editing>td {background:#e5f0ff;border-color:#a3c2f6}
#${PANEL_ID} .ub-test-row strong {font-weight:600;color:#163457}
#${PANEL_ID} .ub-actions .ub-dates {font-weight:600;background:none;border:none;color:#204775;padding:0;border-bottom:1px dashed #91a9c9}
#${PANEL_ID} .ub-dates:hover {color:#135fcc}
#${PANEL_ID} .ub-actions .ub-review {border-color:#e1b65e;background:#fff7e5;color:#754005}
#${PANEL_ID} .ub-queue-line {height:4px;background:#e8eef6;overflow:hidden;border-radius:5px}
#${PANEL_ID} .ub-queue-line span {display:block;height:100%;background:#249363}
#${PANEL_ID} .ub-table tr.ub-duplicate>td,#${PANEL_ID} .ub-cand-item.ub-duplicate {background:#fff1ee}
#${PANEL_ID} .ub-duplicate>td:first-child,#${PANEL_ID} .ub-cand-item.ub-duplicate {box-shadow:inset 3px 0 #c13725}
#${PANEL_ID} .ub-conflict {color:#a12819;font-weight:650;font-size:12px}
#${PANEL_ID} .ub-duplicate-alert,#${PANEL_ID} .ub-filters [data-ub-filter="duplicates"] {color:#922817;background:#fff1ee;border:1px solid #fab9b0;border-radius:7px}
#${PANEL_ID} .ub-duplicate-alert {padding:7px 10px;max-height:16vh;overflow:auto;margin-bottom:7px}
#${PANEL_ID} .ub-duplicate-alert div+div {border-top:1px solid #fab9b0;margin-top:6px;padding-top:6px}
#${PANEL_ID} .ub-cand-item.ub-current-test {background:#e9faf1;box-shadow:inset 3px 0 #23805a}
@media(max-width:680px),(max-height:580px) {
    #${PANEL_ID} {top:8px;right:8px;max-height:calc(100dvh - 16px);width:calc(100vw - 16px)}
    #${PANEL_ID} .ub-actions {position:static}
    #${PANEL_ID} .ub-header-meta {display:none!important}
    #${PANEL_ID} .ub-content {padding:8px;scroll-padding:40px 0}
    #${PANEL_ID} .ub-table thead {display:none}
    #${PANEL_ID} .ub-table,#${PANEL_ID} tbody,#${PANEL_ID} tr,#${PANEL_ID} td {display:block;width:100%}
    #${PANEL_ID} .ub-table tr {position:relative;padding:6px 8px 7px 34px;border-bottom:1px solid #d5dfed}
    #${PANEL_ID} .ub-table td {border:none;padding:3px 0;text-align:left}
    #${PANEL_ID} .ub-table td:first-child:not([colspan]) {position:absolute;left:8px;top:7px;width:24px}
    #${PANEL_ID} .ub-table tr:has(td[colspan]) {padding-left:8px}
    #${PANEL_ID} .ub-actions {margin:0}
    #${PANEL_ID} .ub-tabs {gap:4px;padding:0 8px}
    #${PANEL_ID} .ub-test-row,#${PANEL_ID} .ub-cand-item {flex-wrap:wrap}
}
`;
        document.head.appendChild(style);
    }

    function positionBesideForm(panel, modal) {
        if (!panel) return;
        if (!modal) {
            const saved = panel._ubBeforeForm;
            if (!saved) return;
            panel._ubBeforeForm = null;
            panel.classList.remove('ub-side-small', 'ub-edge');
            setPanelCollapsed(panel, saved.collapsed, false);
            Object.assign(panel.style, saved.style);
            fitPanel(panel);
            return;
        }
        if (panel.style.display !== 'flex' || panel.classList.contains('ub-dragging')) return;
        const rect = (modal.closest('.ant-modal') || modal).getBoundingClientRect();
        const viewport = Math.min(innerWidth, document.documentElement.clientWidth || innerWidth);
        const left = rect.left - 22,
            right = viewport - rect.right - 22;
        const space = Math.floor(Math.max(left, right));
        const saved = (panel._ubBeforeForm ??= {
            collapsed: panel.classList.contains('ub-collapsed'),
            style: Object.fromEntries(['left', 'right', 'top', 'bottom', 'width'].map((k) => [k, panel.style[k]])),
        });
        if (saved.manual) return;
        const collapsed = saved.collapsed || space < 430;
        const width = Math.max(72, Math.min(space, collapsed ? 386 : 836));
        if (panel.classList.contains('ub-collapsed') !== collapsed) setPanelCollapsed(panel, collapsed, false);
        panel.classList.toggle('ub-side-small', width < 680);
        panel.classList.toggle('ub-edge', width < 300);
        const x = space < 72 ? 4 : right >= left ? rect.right + 12 : rect.left - width - 12;
        Object.assign(panel.style, {
            width: width + 'px',
            left: Math.max(4, x) + 'px',
            right: 'auto',
            bottom: 'auto',
            top: Math.max(6, Math.min(rect.top, 18)) + 'px',
        });
    }

    function fitPanel(panel) {
        if (!panel || panel.style.display !== 'flex') return;
        const r = panel.getBoundingClientRect();
        if (r.right > innerWidth - 6 || r.left < 0) {
            panel.style.right = 'auto';
            panel.style.left = Math.max(8, innerWidth - r.width - 8) + 'px';
        }
        if (r.bottom > innerHeight - 6 || r.top < 0) panel.style.top = Math.max(8, innerHeight - r.height - 8) + 'px';
    }

    function stopPanelPropagation(el) {
        const events = ['mousedown', 'click', 'keydown', 'keyup', 'keypress'];
        for (const ev of events) {
            el.addEventListener(ev, (e) => e.stopPropagation());
        }
    }

    function applySavedPanelPosition(panel) {
        if (!panel) return;
        const cfg = loadCfg();
        if (!cfg.panelPos || !Number.isFinite(cfg.panelPos.left) || !Number.isFinite(cfg.panelPos.top)) {
            return;
        }
        const width = panel.offsetWidth || 740;
        const maxLeft = Math.max(8, window.innerWidth - width - 8);
        const maxTop = Math.max(8, window.innerHeight - panel.offsetHeight - 8);
        const left = Math.round(Math.max(8, Math.min(maxLeft, cfg.panelPos.left)));
        const top = Math.round(Math.max(8, Math.min(maxTop, cfg.panelPos.top)));
        panel.style.right = 'auto';
        panel.style.bottom = 'auto';
        panel.style.left = `${left}px`;
        panel.style.top = `${top}px`;
    }

    function makeDraggable(panel, handle) {
        let dragging = false;
        let startX = 0;
        let startY = 0;
        let startLeft = 0;
        let startTop = 0;
        let prevUserSelect = '';

        function stopDrag() {
            if (!dragging) return;
            dragging = false;
            panel.classList.remove('ub-dragging');
            document.body.style.userSelect = prevUserSelect;
            const left = parseFloat(panel.style.left);
            const top = parseFloat(panel.style.top);
            if (Number.isFinite(left) && Number.isFinite(top) && !busy() && !panel._ubBeforeForm) {
                const cfg = configFrom(gmGet(KEY_CFG, null));
                cfg.panelPos = { left: Math.round(left), top: Math.round(top) };
                saveCfg(cfg);
            }
        }

        panel._ubStopDrag = stopDrag;

        handle.addEventListener('mousedown', (e) => {
            if (e.button !== 0 || e.target.closest('button') || busy()) return;
            if (panel._ubBeforeForm) panel._ubBeforeForm.manual = true;
            dragging = true;
            panel.classList.add('ub-dragging');
            prevUserSelect = document.body.style.userSelect;
            document.body.style.userSelect = 'none';

            const rect = panel.getBoundingClientRect();
            startX = e.clientX;
            startY = e.clientY;
            startLeft = rect.left;
            startTop = rect.top;
            panel.style.right = 'auto';
            panel.style.bottom = 'auto';
            panel.style.left = `${startLeft}px`;
            panel.style.top = `${startTop}px`;
            e.preventDefault();
        });

        window.addEventListener(
            'mousemove',
            (e) => {
                if (!dragging) return;
                if (e.buttons === 0) {
                    stopDrag();
                    return;
                }
                const dx = e.clientX - startX;
                const dy = e.clientY - startY;
                const maxLeft = Math.max(8, window.innerWidth - panel.offsetWidth - 8);
                const maxTop = Math.max(8, window.innerHeight - panel.offsetHeight - 8);
                panel.style.left = `${Math.max(8, Math.min(maxLeft, startLeft + dx))}px`;
                panel.style.top = `${Math.max(8, Math.min(maxTop, startTop + dy))}px`;
            },
            { capture: true }
        );

        for (const ev of ['mouseup', 'pointerup', 'pointercancel', 'blur', 'contextmenu']) {
            window.addEventListener(ev, stopDrag, { capture: true });
        }
    }

    function setPanelCollapsed(panel, collapsed, persist = true) {
        if (!panel) return;
        const isCollapsed = Boolean(collapsed);
        panel.classList.toggle('ub-collapsed', isCollapsed);

        const btn = panel.querySelector('[data-ub-collapse]');
        if (btn) {
            btn.textContent = isCollapsed ? '+' : '−';
            btn.title = isCollapsed ? 'Развернуть' : 'Свернуть';
            btn.setAttribute('aria-label', btn.title);
        }

        if (!isCollapsed && panel.style.top) {
            const rect = panel.getBoundingClientRect();
            const maxLeft = Math.max(8, window.innerWidth - panel.offsetWidth - 8);
            const maxTop = Math.max(8, window.innerHeight - panel.offsetHeight - 8);
            panel.style.left = `${Math.max(8, Math.min(maxLeft, rect.left))}px`;
            panel.style.top = `${Math.max(8, Math.min(maxTop, rect.top))}px`;
        }

        if (persist) {
            const cfg = loadCfg();
            cfg.panelCollapsed = isCollapsed;
            saveCfg(cfg);
        }
    }

    // -------------------- Recompute matching --------------------

    function resolveEffectiveSpecialty(pageCtx) {
        if (state.specOverride === 'NONE') return null;
        if (state.specOverride !== 'AUTO') {
            return specialtyOptions().find((d) => d.code === state.specOverride) || null;
        }
        return pageCtx ? pageCtx.specialty : null;
    }

    function isExistingBlockingStatus(status, stage = '') {
        const s = String(status || '').trim();
        if (/^сдано(?:\s|$)/i.test(s)) return /^ид[её]т(?:\s|$)/i.test(cleanText(stage));
        if (/отмен[её]н|^сдано(?:\s|$)|пропущено|^не\s+открыто/i.test(s)) return false;
        if (
            /(?:открыто|можно\s+сдавать|проходит|в\s+процессе|ид[её]т|впереди|не\s+началось|запланировано)/i.test(s)
        ) {
            return true;
        }
        const st = String(stage || '').trim();
        if (/^не\s+началось$/i.test(st)) {
            return true;
        }
        return false;
    }

    // Одна операция панели. Никаких действий с отправленными назначениями.
    let undoEntry = null;
    function undoGuard() {
        return JSON.stringify([
            gmGet(KEY_QUEUE, null)?.revision,
            bankVersion(gmGet(KEY_BANK_META, null)),
            gmGet(KEY_DICT, {}),
            gmGet(KEY_FREQUENCY, {}),
        ]);
    }
    function beforeEdit(label) {
        const queue = JSON.stringify(loadQueue());
        const dict = gmGet(KEY_DICT, {}),
            counts = gmGet(KEY_FREQUENCY, {});
        return () => {
            undoEntry = { label, queue, dict, counts, guard: undoGuard() };
        };
    }
    function undoEdit() {
        const u = undoEntry;
        if (!u || busy() || isAnyAntModalVisible()) return;
        undoEntry = null;
        if (!sameQueue() || undoGuard() !== u.guard) {
            renderPanelBody();
            return setPanelStatus('Данные изменились. Отмена недоступна.', 'warn');
        }
        const prior = JSON.parse(u.queue);
        if (JSON.stringify(loadQueue()) !== u.queue) saveQueue(prior);
        saveDict(u.dict);
        gmSet(KEY_FREQUENCY, u.counts);
        frequencyCache = u.counts;
        state.selectionKey = '';
        state.openPickerIdx = -1;
        state.filter = 'all';
        recomputeMatches();
        renderPanelBody();
        setPanelStatus('Отменено — ' + u.label + '.');
    }
    function saveRowChoices() {
        if (!sameQueue()) {
            syncStorageFromGM();
            recomputeMatches();
            renderPanelBody();
            setPanelStatus('Книга изменилась в другой вкладке. Проверьте выбранного студента.', true);
            return false;
        }
        const sheet = activeSheetNow();
        const excluded = new Set(sheet.excluded || []);
        for (const r of state.rows) {
            if (!r.test || r.autoUnchecked) continue;
            if (r.checked) excluded.delete(r.subject.raw);
            else excluded.add(r.subject.raw);
        }
        sheet.excluded = Array.from(excluded);
        sheet.choices = {
            key: state.selectionKey,
            manual: Array.from(state.manual).filter(([, t]) => !t.manualDuplicate),
        };
        saveQueue(loadQueue());
        return true;
    }

    function nextPendingIndex(queue) {
        for (let step = 1; step < queue.sheets.length; step++) {
            const index = (queue.activeIndex + step) % queue.sheets.length;
            if (!queue.sheets[index].done) return index;
        }
        return -1;
    }

    function updateSheetProgress(queue, sheet, ctx) {
        if (
            !state.rows.length ||
            sheet.manualUndone ||
            hasPartialHistory() ||
            (sheet.done && !sheet.autoDone) ||
            isAnyAntModalVisible() ||
            contextProblem(sheet, ctx) ||
            !sameQueue() ||
            bankVersion(gmGet(KEY_BANK_META, null)) !== bankVersion(loadBankMeta())
        )
            return;
        const allAssigned =
            state.rows.every((r) => isExistingBlockingStatus(r.existingStatus, r.existingInfo?.stage)) &&
            new Set(state.rows.map((r) => r.existingInfo?.recordIndex)).size === state.rows.length;
        if (allAssigned && !sheet.done) {
            sheet.personalDone = state.rows.every((r) => /^лично$/i.test(cleanText(r.existingInfo?.howAssigned)));
            sheet.autoDone = sheet.done = true;
            saveQueue(queue);
            state.revealSheet = true;
            state.filter = 'all';
            if (!state.statusIsError) state.statusText = '';
        } else if (
            !allAssigned &&
            sheet.autoDone &&
            state.rows.some((r) => /сдано|пропущено/i.test(r.existingStatus || ''))
        ) {
            // Обновление карточки не должно снимать отметку на пустой или отфильтрованной таблице.
            sheet.autoDone = sheet.done = false;
            saveQueue(queue);
        }
    }

    function recomputeMatches() {
        const queue = loadQueue();
        const sheet = queue.sheets[queue.activeIndex] || null;
        if (!sheet) {
            state.rows = [];
            return;
        }

        const pageCtx = readStudentPageContext(sheet);
        const activeOnPage = isSheetOpenOnPage(sheet, pageCtx);

        const effectiveLang = state.langOverride === 'AUTO' ? pageCtx.lang : state.langOverride;
        const effectiveSpec = resolveEffectiveSpecialty(pageCtx);
        const bank = loadBank();
        const dict = loadDict();
        const existingRecords = activeOnPage ? assignmentHistory(pageCtx) : [];
        const key = JSON.stringify([
            sheet.studentName,
            queue.activeIndex,
            effectiveLang,
            effectiveSpec?.code,
            bankVersion(loadBankMeta()),
            state.specOverride === 'NONE',
        ]);
        if (key !== state.selectionKey) {
            state.manual.clear();
            if (sheet.choices?.key === key && Array.isArray(sheet.choices.manual)) {
                for (const [subject, value] of sheet.choices.manual) {
                    const hit = findBankMatchForDictEntry(value, bank);
                    if (
                        hit &&
                        compatibleLanguage(hit, effectiveLang, resolveSpecialQuery(subject, effectiveLang).kazRusMode)
                    )
                        state.manual.set(subject, hit);
                    else if (hit && value.manualLanguage === effectiveLang && effectiveLang)
                        state.manual.set(subject, { ...hit, manualLanguage: effectiveLang });
                }
            }
            state.rows = [];
            state.openPickerIdx = -1;
            state.selectionKey = key;
        }
        state.contextKey = pageKey(pageCtx);

        const excluded = new Set(sheet.excluded || []);

        if (matchMemo.bankRef !== bank || matchMemo.dictVer !== dictVersion) {
            matchMemo.bankRef = bank;
            matchMemo.dictVer = dictVersion;
            matchMemo.map.clear();
        }
        const specMemoKey = JSON.stringify([effectiveSpec?.code, effectiveSpec?.markers]);
        const effectiveSubjects = normalizeSheetSubjects(sheet.subjects);
        state.rows = effectiveSubjects.map((subject) => {
            const memoKey = JSON.stringify([subject.raw, effectiveLang, specMemoKey, state.specOverride]);
            let m = matchMemo.map.get(memoKey);
            if (!m) {
                m = matchSubject(subject.raw, effectiveLang, effectiveSpec, bank, dict);
                matchMemo.map.set(memoKey, m);
            }
            const manual = state.manual.get(subject.raw);
            if (manual && allowedChoice(manual, bank, subject.raw))
                m = {
                    ...m,
                    test: manual,
                    status: 'manual',
                    deptNote: manual.manualLanguage
                        ? 'Другое отделение · только этот лист'
                        : 'Только для этого студента',
                };
            else if (subject.repeat && !manual && m.status !== 'dict')
                m = { ...m, test: null, status: 'needs_choice', deptNote: 'Повтор в разных семестрах' };
            const existingInfo = findExistingInfoForMatch(m.test, subject.raw, existingRecords, effectiveLang);
            const existingStatus = existingInfo ? existingInfo.status : null;
            const existingStage = existingInfo ? existingInfo.stage : '';
            const isRecentMissed = Boolean(
                existingInfo && existingInfo.isRecentMissed && existingInfo.assignmentHref
            );
            const autoUncheck = isExistingBlockingStatus(existingStatus, existingStage) || isRecentMissed;
            const similar = autoUncheck ? null : similarAssignment(m.test, subject.raw, existingRecords);
            const checked = Boolean(m.test) && !autoUncheck && !excluded.has(subject.raw);
            return {
                subject,
                status: m.status,
                test: m.test,
                candidates: m.candidates,
                dictKey: m.dictKey || '',
                staleDictTitle: m.staleDictTitle || '',
                previousRule: m.previousRule,
                hasDeptVariants: Boolean(m.hasDeptVariants),
                deptNote: m.deptNote || '',
                existingStatus,
                existingInfo,
                similar,
                autoUnchecked: autoUncheck,
                checked,
            };
        });

        if (activeOnPage) updateSheetProgress(queue, sheet, pageCtx);
    }

    function formatSheetChipLabel(sheet, idx) {
        const rawSheet = String((sheet && sheet.sheetName) || '').trim();
        const rawName = String((sheet && sheet.studentName) || '').trim();
        const isGenericSheet = !rawSheet || /^(?:лист|sheet)\s*\d*$/i.test(rawSheet);
        if (isGenericSheet && rawName && !/^(?:лист|sheet)\s*\d*$/i.test(rawName)) {
            const parts = rawName.split(/\s+/).filter(Boolean);
            const shortName = parts.length >= 2 ? `${parts[0]} ${parts[1][0]}.` : parts[0];
            return `${idx + 1}. ${shortName}`;
        }
        return rawSheet || rawName || `Лист ${idx + 1}`;
    }

    // Балл сходства для подсказок. Не используется при автоматическом назначении.
    function rankPicker(row, bank, lang, spec, search) {
        const { variants, kazRusMode } = resolveSpecialQuery(row.subject.raw, lang);
        const queries = [...new Set([row.subject.raw, ...variants].map(subjectKey))].filter(Boolean);
        const tokens = queries.map(tokenize);
        const words = normText(search).split(' ').filter(Boolean);
        const folded = words.map(searchFold);
        const ranked = [];
        const candidates = new Set(row.candidates);
        const grams = (str) =>
            new Set(Array.from({ length: Math.max(0, str.length - 2) }, (_, i) => str.slice(i, i + 3)));
        const targets = queries.map(grams);
        const previous = row.previousRule;
        const priorDiscipline = subjectKey(previous?.discipline);
        for (const item of getPreparedBank(bank).ready) {
            const t = item.test;
            const tier = testSearchTier(item, words, folded);
            if (tier < 0) continue;
            const disc = (item.disciplineKey ??= subjectKey(t.discipline)),
                title = (item.titleKey ??= subjectKey(t.title));
            const samePrior =
                !!priorDiscipline &&
                priorDiscipline === disc &&
                previous.type === t.type &&
                previous.questions === t.questions &&
                (!previous.author || normText(previous.author) === normText(t.author)) &&
                (!previous.lang || normText(previous.lang) === normText(t.lang));
            const exactDisc = !!disc && queries.includes(disc),
                exactTitle = !!title && queries.includes(title);
            const compatible = compatibleLanguage(t, lang, kazRusMode);
            const codes = profileCodes(t, spec, (item.pickerCodes ??= detectTestSpecialtyCodes(t)));
            const own = codes.has(spec?.code),
                foreign = codes.size > 0 && !own;
            let sim = 0,
                lexical = 0;
            const fields = (item.pickerFields ??= [disc, title]
                .filter(Boolean)
                .map((field) => ({ parts: tokenize(field), g: grams(field) })));
            for (const { parts, g } of fields) {
                for (const tt of tokens) lexical = Math.max(lexical, tokenSimilarityFromTokens(tt, parts));
                for (const target of targets) {
                    if (!target.size || exactDisc || exactTitle) continue;
                    let overlap = 0;
                    for (const v of target) if (g.has(v)) overlap++;
                    sim = Math.max(sim, Math.round((150 * overlap) / (target.size + g.size)));
                }
            }
            sim = Math.max(sim, lexical);
            if (!words.length && !samePrior && !exactDisc && !exactTitle && !candidates.has(t) && sim < 30) continue;
            const base = samePrior
                ? 80
                : exactDisc && exactTitle
                  ? 78
                  : exactDisc
                    ? 74
                    : exactTitle
                      ? 70
                      : Math.round(sim * 0.62);
            const known = lang && item.testStream === lang;
            // Совпадение фрагментов без совпавших слов — слабая подсказка для любой дисциплины.
            const fragmentsOnly = !samePrior && !exactDisc && !exactTitle && lexical === 0;
            const advanced = /магистр/.test(title) && !queries.some((q) => /магистр/.test(q));
            const score = Math.min(
                99,
                Math.max(
                    0,
                    Math.round(
                        (base + (known ? 18 : 0) + (own ? 4 : 0)) *
                            (compatible ? 1 : 0.1) *
                            (foreign ? 0.5 : 1) *
                            (fragmentsOnly ? 0.35 : 1) *
                            (advanced ? 0.5 : 1)
                    )
                )
            );
            const pref = preference(row.subject.raw, lang, spec, t, getPreparedBank(bank));
            const bonus = compatible && !foreign && !fragmentsOnly && !advanced ? pref.bonus : 0;
            const reason = [
                tier === 2 ? 'Похожее написание' : tier === 1 ? 'Вариант написания' : '',
                bonus ? pref.note : '',
                samePrior
                    ? 'Совпали данные прежнего правила · проверьте название'
                    : fragmentsOnly
                      ? 'Нет совпадения по словам'
                      : advanced
                        ? 'Магистратура'
                        : exactDisc
                          ? 'Дисциплина совпала'
                          : exactTitle
                            ? 'Название совпало'
                            : 'Частичное сходство',
                !compatible ? 'Другое отделение' : known ? (lang === 'RU' ? 'РО' : 'КО') : '',
                own ? 'Своя специальность' : foreign ? 'Другая специальность' : '',
            ]
                .filter(Boolean)
                .join(' · ');
            ranked.push({ t, score, reason, compatible, tier, points: score + bonus });
        }
        return ranked.sort(
            (a, b) =>
                a.tier - b.tier ||
                b.points - a.points ||
                b.score - a.score ||
                Number(b.compatible) - Number(a.compatible) ||
                Number(b.t.type === 'Практика') - Number(a.t.type === 'Практика') ||
                b.t.updatedTs - a.t.updatedTs
        );
    }

    // -------------------- Rendering --------------------

    function applyStatusBar() {
        const panel = document.getElementById(PANEL_ID);
        if (!panel) return;
        const bar = panel.querySelector('[data-ub-status]');
        if (!bar) return;
        if (state.isRunning) {
            const label = panel.querySelector('[data-ub-progress] span');
            label.textContent = state.statusText;
            bar.style.display = 'none';
            return;
        }
        if (!state.statusText) {
            bar.style.display = 'none';
            bar.textContent = '';
            return;
        }
        bar.style.display = 'block';
        if (state.statusIsError === 'warn') {
            bar.style.background = '#fffbe6';
            bar.style.color = '#794600';
            bar.style.border = '1px solid #ffe58f';
        } else {
            bar.style.background = state.statusIsError ? '#fff2f0' : '#f6ffed';
            bar.style.color = state.statusIsError ? '#9e1925' : '#155a34';
            bar.style.border = `1px solid ${state.statusIsError ? '#ffccc7' : '#b7eb8f'}`;
        }
        bar.textContent = state.statusText;
        fitPanel(panel);
    }

    function setPanelStatus(msg, isError = false) {
        state.statusText = msg || '';
        state.statusIsError = isError === 'warn' ? 'warn' : Boolean(isError);
        applyStatusBar();
    }

    function getCachedStaleDictCount(bank, dict) {
        if (!Array.isArray(bank) || bank.length === 0) return 0;
        if (matchMemo.staleBankRef === bank && matchMemo.staleDictVer === dictVersion) {
            return matchMemo.staleCount;
        }
        let count = 0;
        for (const val of Object.values(dict)) {
            if (isDictEntryStale(val, bank)) count++;
        }
        matchMemo.staleBankRef = bank;
        matchMemo.staleDictVer = dictVersion;
        matchMemo.staleCount = count;
        return count;
    }

    function updateHeaderMeta() {
        const panel = document.getElementById(PANEL_ID);
        if (!panel) return;
        const metaEl = panel.querySelector('[data-ub-header-meta]');
        if (metaEl) {
            const q = loadQueue();
            if (state.activeTab === 'move' || !q.sheets || q.sheets.length === 0) {
                metaEl.style.display = 'none';
                metaEl.textContent = '';
            } else {
                const doneCount = q.sheets.filter((s) => s.done).length;
                const readyCount = state.rows.filter((r) => r.checked && r.test).length;
                const activeSheet = q.sheets[q.activeIndex] || null;
                const parts = [`Обработано ${doneCount} из ${q.sheets.length}`];
                if (activeSheet && !activeSheet.done && state.rows.length > 0) {
                    parts.push(`Выбрано ${readyCount}`);
                }
                metaEl.style.display = 'inline-block';
                metaEl.textContent = parts.join(' · ');
            }
        }

        const bankBadge = panel.querySelector('[data-ub-bank-badge]');
        if (bankBadge) {
            const bank = loadBank();
            if (bank.length === 0) {
                bankBadge.style.display = 'inline-block';
                bankBadge.className = 'ub-tab-badge ub-tab-badge-err';
                bankBadge.textContent = '!';
                bankBadge.title = 'Загрузите файл «Банк тестов.xlsx»';
            } else {
                const staleCount = getCachedStaleDictCount(bank, loadDict());
                if (staleCount > 0) {
                    bankBadge.style.display = 'inline-block';
                    bankBadge.className = 'ub-tab-badge';
                    bankBadge.textContent = String(staleCount);
                    bankBadge.title = `В словаре устарело записей: ${staleCount}`;
                } else {
                    bankBadge.style.display = 'none';
                    bankBadge.textContent = '';
                }
            }
        }
    }

    function updateScrolledName(panel) {
        const name = panel.querySelector('.ub-student .ub-name');
        const body = panel.querySelector('[data-ub-content]');
        const pinned = Boolean(
            name && body.scrollTop > 0 && name.getBoundingClientRect().bottom < body.getBoundingClientRect().top
        );
        panel.classList.toggle('ub-scrolled', pinned);
        const current = panel.querySelector('.ub-current');
        const value = pinned ? '↑ ' + name.textContent : '';
        if (current.textContent !== value) current.textContent = value;
    }

    const REPO_URL = 'https://github.com/dekvas/uts-excel';
    const INSTALL_URL = 'https://raw.githubusercontent.com/dekvas/uts-excel/main/uts-batch-assign.user.js';
    const RELEASE = (typeof GM_info !== 'undefined' && GM_info.script?.version) || '2.16.0';
    const NEWS = [
        'В «Переносе времени» включена галочка «Только зарегистрированные компьютеры». Снимите её, чтобы отключить требование у выбранных тестов.',
        'Ограничение применяется и при совпадении сроков. Перенос пропусков из транскрипта работает как раньше.',
    ];
    const SEEN_VERSION = 'uts_last_news_v1';
    function compareVersions(a, b) {
        if (![a, b].every((v) => /^\d+(\.\d+){1,3}$/.test(v))) throw Error('Не удалось прочитать версию.');
        const x = a.split('.').map(Number),
            y = b.split('.').map(Number);
        for (let i = 0; i < 4; i++) if ((x[i] || 0) !== (y[i] || 0)) return (x[i] || 0) - (y[i] || 0);
        return 0;
    }
    function renderVersion(body, settings) {
        if (!settings && gmGet(SEEN_VERSION, '') === RELEASE) return;
        const card = document.createElement('div');
        card.className = 'ub-card';
        card.innerHTML =
            '<div class="ub-row ub-spread"><strong>Что нового · ' +
            html(RELEASE) +
            '</strong>' +
            (settings
                ? button('version', 'Проверить обновления', 'ub-btn-sm')
                : button('news-ok', 'Понятно', 'ub-btn-sm')) +
            '</div><ul style="margin:0;padding-left:19px;font-size:13px">' +
            NEWS.map((t) => '<li>' + html(t) + '</li>').join('') +
            '</ul>' +
            (settings
                ? '<div class="ub-muted" role="status"></div><a target="_blank" rel="noopener noreferrer" href="' +
                  REPO_URL +
                  '/blob/main/CHANGELOG.md">Все изменения на GitHub ↗</a>'
                : '');
        body.prepend(card);
        const btn = card.querySelector('button');
        if (!settings) {
            btn.onclick = () => {
                gmSet(SEEN_VERSION, RELEASE);
                card.remove();
                fitPanel(document.getElementById(PANEL_ID));
            };
            return;
        }
        const info = card.querySelector('[role=status]');
        btn.onclick = () => {
            btn.disabled = true;
            info.textContent = 'Проверяю версию на GitHub…';
            const fail = () => {
                btn.disabled = false;
                info.textContent =
                    'Не удалось получить версию. Проверьте доступ к GitHub или запустите проверку в Tampermonkey.';
            };
            try {
                GM_xmlhttpRequest({
                    method: 'GET',
                    url: INSTALL_URL,
                    anonymous: true,
                    nocache: true,
                    timeout: 15000,
                    ontimeout: fail,
                    onerror: fail,
                    onabort: fail,
                    onload: (res) => {
                        try {
                            const remote = res.responseText?.slice(0, 2000).match(/^\/\/\s*@version\s+(\S+)/m)?.[1];
                            if (res.status !== 200 || !remote) return fail();
                            const cmp = compareVersions(remote, RELEASE);
                            btn.disabled = false;
                            info.textContent =
                                cmp > 0
                                    ? 'Доступна версия ' + remote + ' · '
                                    : cmp === 0
                                      ? 'Установлена последняя версия.'
                                      : 'Установленная версия новее опубликованной.';
                            if (cmp > 0) {
                                const link = document.createElement('a');
                                link.href = INSTALL_URL;
                                link.target = '_blank';
                                link.rel = 'noopener noreferrer';
                                link.textContent = 'Обновить в Tampermonkey';
                                info.append(link);
                            }
                        } catch {
                            fail();
                        }
                    },
                });
            } catch {
                fail();
            }
        };
    }
    function renderPanelBody() {
        const panel = document.getElementById(PANEL_ID);
        if (!panel) return;
        panel.querySelector('[data-ub-progress]').hidden = !state.isRunning;
        const body = panel.querySelector('[data-ub-content]');
        const scroll = body.scrollTop;
        const focused = document.activeElement;
        const focusIndex = body.contains(focused) ? focused.getAttribute('data-ub-row-check') : null;
        const job = loadRescheduleQueue(),
            inJob = !!job && isCurrentPageMatchingRescheduleItem(job);
        panel.querySelectorAll('[data-ub-tab]').forEach((b) => {
            const active = b.dataset.ubTab === state.activeTab;
            b.classList.toggle('ub-tab-active', active);
            b.setAttribute('aria-pressed', String(active));
            b.disabled = busy() || inJob;
        });
        if (inJob) renderJob(body, job);
        else if (state.activeTab === 'assign') renderAssignTab(body);
        else if (state.activeTab === 'bank') renderBankTab(body);
        else if (state.activeTab === 'move') renderMoveTab(body);
        else renderSettingsTab(body);
        if (!inJob && !busy() && !isAnyAntModalVisible() && ['assign', 'settings'].includes(state.activeTab))
            renderVersion(body, state.activeTab === 'settings');
        if (busy())
            body.querySelectorAll('button,input,select').forEach((b) => {
                b.disabled = true;
            });
        panel.querySelector('[data-ub-stop]').hidden =
            !state.isRunning && !state.isSearchingStudent && !state.scanning && !state.isRescheduling;
        panel.querySelector('[data-ub-close]').disabled = busy();
        body.scrollTop = scroll;
        if (state.revealSheet && state.activeTab === 'assign') {
            body.scrollTop = 0;
            state.revealSheet = false;
        }
        const activeChip = body.querySelector('.ub-chip-active');
        if (activeChip) {
            const list = activeChip.parentElement;
            list.scrollTop = Math.max(0, activeChip.offsetTop - list.offsetTop - 32);
        }
        if (focusIndex !== null)
            body.querySelector('[data-ub-row-check="' + focusIndex + '"]')?.focus({ preventScroll: true });
        applyStatusBar();
        updateHeaderMeta();
        fitPanel(panel);
        updateScrolledName(panel);
    }

    const html = escapeHtml;
    function button(attr, text, style = '', disabled = false) {
        return `<button type="button" class="ub-btn ${style}" data-ub-${attr} ${disabled ? 'disabled' : ''}>${html(text)}</button>`;
    }

    function filePicker(kind, title, caption, inline = false) {
        const accept = kind === 'bank' || kind === 'students' ? '.xlsx,.xls' : '.xlsx,.xls,.csv';
        return `<div class="${inline ? 'ub-file-inline' : 'ub-dropzone'}" data-ub-${kind}-drop>
            <input type="file" accept="${accept}" hidden data-ub-${kind}-input>
            ${button(kind + '-trigger', title, inline ? 'ub-btn-sm' : 'ub-btn-primary')}
            ${caption ? '<div class="ub-muted">' + html(caption) + '</div>' : ''}
        </div>`;
    }

    function bindFile(container, kind, handler) {
        const zone = container.querySelector('[data-ub-' + kind + '-drop]');
        if (!zone) return;
        const input = zone.querySelector('input[type=file]');
        zone.querySelector('button').onclick = () => {
            if (!busy()) input.click();
        };
        input.onchange = () => {
            const file = input.files[0];
            input.value = '';
            if (file && !busy()) handler(file);
        };
        bindDropZone(zone, handler);
    }
    function bindDropZone(zone, handler) {
        zone.ondragover = (e) => {
            e.preventDefault();
            zone.classList.add('ub-dragover');
        };
        zone.ondragleave = () => zone.classList.remove('ub-dragover');
        zone.ondrop = (e) => {
            e.preventDefault();
            zone.classList.remove('ub-dragover');
            if (busy()) return;
            if (e.dataTransfer.files.length !== 1) return setPanelStatus('Перетащите одну книгу за раз.', true);
            handler(e.dataTransfer.files[0]);
        };
    }

    // Перенос работает с открытой карточкой, независимо от очереди Excel.
    let moveReport = null,
        moveDraft = null,
        moveView = '';
    function moveSnapshot() {
        const ctx = readStudentPageContext(null),
            key = pageKey(ctx),
            page = historyPage();
        const view = { ctx, key, rows: [] };
        if (!ctx.isStudentPage || !ctx.studentName || !ctx.groupName)
            return {
                ...view,
                problem:
                    'Откройте карточку нужного студента в разделе «По студентам». Транскрипт для переноса не требуется.',
            };
        if (!page || isStudentsTableSpinning() || state.scanning || isAnyAntModalVisible())
            return { ...view, problem: 'Жду загрузки таблицы назначений и закрытия окон UTS…' };
        if (historyFiltered())
            return { ...view, problem: 'Снимите фильтры в карточке студента, чтобы проверить все назначения.' };
        if (page.unknown) return { ...view, problem: 'Не удалось определить число страниц. Обновите карточку.' };
        if (page.paged && !cachedHistory(ctx, page))
            return { ...view, problem: historyFailure || 'Проверяю все страницы назначений…', scan: !historyFailure };
        if (!page.paged && (historyCache || historyFailure)) forgetHistory();
        const records = assignmentHistory(ctx, true);
        const counts = new Map();
        for (const r of records) {
            if (!/^лично$/i.test(cleanText(r.howAssigned))) continue;
            const missed = r.isRecentMissed;
            if (
                /отмен[её]н/i.test(r.status + ' ' + r.stage) ||
                (!missed &&
                    (/пропущено|заверш[её]н|ист[её]к/i.test(r.status + ' ' + r.stage) ||
                        !(isExistingBlockingStatus(r.status, r.stage) || /^ид[её]т$/i.test(r.stage))))
            )
                continue;
            let href = '';
            try {
                if (r.assignmentHref) href = safeRoute(r.assignmentHref);
            } catch {}
            counts.set(href, (counts.get(href) || 0) + 1);
            const opening = parseRuDateTime(r.openingRaw);
            const reason =
                !href || !r.assignmentTitle
                    ? 'Нет ссылки или названия'
                    : !opening ||
                        !r.deadlineTs ||
                        opening.getTime() >= r.deadlineTs ||
                        ![r.openingRaw, r.deadlineRaw].every((x) => / \d\d:\d\d$/.test(x))
                      ? 'Не удалось прочитать обе даты'
                      : '';
            view.rows.push({
                href,
                title: r.assignmentTitle,
                start: r.openingRaw,
                deadline: r.deadlineRaw,
                status: [r.stage, r.status].filter(Boolean).join(' · '),
                missed,
                reason,
                used: r.attempts?.used || 0,
                started: !!r.attempts?.used || /сдано|проходит|в процессе/i.test(r.status),
            });
        }
        for (const r of view.rows) if (r.href && counts.get(r.href) > 1) r.reason = 'Повтор ссылки в таблице';
        return view;
    }
    function moveSignature(view) {
        return JSON.stringify([view.key, view.problem, view.rows]);
    }
    function watchMoves(force) {
        const view = moveSnapshot();
        if (view.scan) {
            scanHistory();
            return;
        }
        if (force || moveSignature(view) !== moveView) renderPanelBody();
    }
    function startMoves(draft) {
        try {
            requireTab();
            insist(
                !busy() && !isAnyAntModalVisible() && state.activeTab === 'move' && draft === moveDraft,
                'Завершите текущее действие.'
            );
            const view = moveSnapshot();
            insist(
                !view.problem && view.key === draft.key && moveSignature(view) === moveView,
                'Карточка изменилась. Проверьте назначения заново.'
            );
            const cfg = {
                ...DEFAULT_CFG,
                ...draft.dates,
                useToday: false,
                requireDevice: draft.device,
                autoConfirm: draft.auto,
            };
            const reason = validateWindowCfg(cfg, true);
            insist(!reason, reason);
            const { startStr, endStr } = resolveWindowStrings(cfg);
            const selected = view.rows.filter((r) => !r.reason && draft.selected.has(JSON.stringify(r)));
            insist(selected.length && selected.length === draft.selected.size, 'Проверьте выбранные строки.');
            const items = selected;
            const message = [
                view.ctx.studentName + ' · ' + view.ctx.groupName,
                'Выбрано тестов · ' + items.length,
                '«Только зарегистрированные компьютеры» — ' + (cfg.requireDevice ? 'включить' : 'ВЫКЛЮЧИТЬ') + ' для всех выбранных тестов, даже если сроки совпадают.',
                'Открытие ' + startStr + ' → дедлайн ' + endStr,
                ...items.map(
                    (r, i) =>
                        i +
                        1 +
                        '. ' +
                        r.title +
                        ' · ' +
                        r.start +
                        ' → ' +
                        r.deadline +
                        (r.started ? ' · уже есть попытки' : '')
                ),
                cfg.autoConfirm
                    ? 'Автоматически сохранить эти изменения в UTS?'
                    : 'Начать перенос с ручным сохранением каждого теста?',
            ].join('\n');
            if (!window.confirm(message)) return;
            insist(
                moveSignature(moveSnapshot()) === moveView && !validateWindowCfg(cfg, true),
                'Данные изменились. Проверьте список и время.'
            );
            const q = {
                id: revision(),
                move: true,
                applyDevice: true,
                studentName: view.ctx.studentName,
                groupName: view.ctx.groupName,
                studentUrl: safeRoute(location.href, true),
                items,
                cfg,
                currentIdx: 0,
                ts: Date.now(),
                saved: 0,
                skipped: 0,
            };
            gmSet(KEY_PENDING_SEARCH, null);
            saveRescheduleQueue(q);
            location.assign(items[0].href);
        } catch (e) {
            setPanelStatus(e.message, true);
        }
    }
    function renderMoveTab(root) {
        const view = moveSnapshot(),
            { ctx, rows, key, problem } = view;
        moveView = moveSignature(view);
        if (moveDraft?.key !== key) {
            const current = resolveWindowStrings(loadCfg());
            moveDraft = {
                key,
                selected: new Set(),
                query: '',
                auto: true,
                device: true,
                dates: {
                    startDate: current.startIso || getTodayIsoDate(),
                    endDate: current.endIso || getTodayIsoDate(),
                    startTime: current.startTime,
                    endTime: current.endTime,
                },
            };
        }
        const d = moveDraft;
        const top =
            '<div class="ub-card ub-student"><div class="ub-row ub-spread"><div><strong class="ub-name">' +
            html(ctx.studentName || 'Перенос времени') +
            '</strong><div class="ub-muted">' +
            html([ctx.groupName, 'Только личные назначения'].filter(Boolean).join(' · ')) +
            '</div></div>' +
            button('move-refresh', 'Обновить список', 'ub-btn-sm') +
            '</div></div>';
        if (moveReport?.url !== location.pathname) moveReport = null;
        root.innerHTML =
            top + (moveReport ? '<div class="ub-card ub-success">' + html(moveReport.text) + '</div>' : '');
        root.querySelector('[data-ub-move-refresh]').onclick = () => {
            if (busy()) return;
            forgetHistory();
            setPanelStatus('');
            renderPanelBody();
            scanHistory(true);
        };
        if (problem || !rows.length) {
            root.insertAdjacentHTML(
                'beforeend',
                '<div class="ub-card">' +
                    html(problem || 'Нет текущих личных назначений и пропусков за последние три дня.') +
                    '</div>'
            );
            return;
        }
        const ids = rows.map((r) => JSON.stringify(r));
        const available = new Set(ids);
        for (const id of d.selected) if (!available.has(id)) d.selected.delete(id);
        const field = (key, type, label) =>
            '<input class="ub-input" type="' +
            type +
            '" aria-label="' +
            label +
            '" data-move-date="' +
            key +
            '" value="' +
            html(d.dates[key]) +
            '">';
        root.insertAdjacentHTML(
            'beforeend',
            '<div class="ub-card"><div class="ub-row ub-spread"><strong>Новое время для выбранных тестов</strong><div class="ub-row">' +
                button('move-today', 'Сегодня', 'ub-btn-sm') +
                button('move-tomorrow', 'Завтра', 'ub-btn-sm') +
                '</div></div>' +
                '<div class="ub-setting-grid">' +
                ['start', 'end']
                    .map(
                        (k, i) =>
                            '<div><div class="ub-muted">' +
                            (i ? 'Дедлайн' : 'Открытие') +
                            '</div><div class="ub-row">' +
                            field(k + 'Date', 'date', i ? 'Дата окончания' : 'Дата начала') +
                            field(k + 'Time', 'time', i ? 'Время окончания' : 'Время начала') +
                            '</div></div>'
                    )
                    .join('') +
                '</div>' +
                '<div><label><input type="checkbox" data-move-device ' + (d.device ? 'checked' : '') +
                '> Только зарегистрированные компьютеры</label><div class="ub-muted" data-device-note></div></div>' +
                '<label><input type="checkbox" data-move-auto ' +
                (d.auto ? 'checked' : '') +
                '> Автосохранение после одного подтверждения списка</label></div>' +
                '<div class="ub-card"><div class="ub-row ub-spread"><input class="ub-input" type="search" data-move-search placeholder="Найти тест" value="' +
                html(d.query) +
                '">' +
                button('move-clear', 'Снять все', 'ub-btn-sm') +
                '</div><div class="ub-muted">Сгруппировано по текущим срокам. Галочка у даты выбирает видимые тесты без попыток. Пропуски и начатые тесты отметьте отдельно.</div><div data-move-list></div></div>' +
                '<div class="ub-actions"><div class="ub-row ub-spread"><div><strong data-move-count></strong><div class="ub-muted" data-move-note></div></div>' +
                button('move-run', 'Перенести', 'ub-btn-primary') +
                '</div></div>'
        );
        const get = (sel) => root.querySelector(sel),
            list = get('[data-move-list]'),
            run = get('[data-ub-move-run]');
        const groups = new Map();
        rows.forEach((r, i) => {
            const name = (r.missed ? 'Пропущено · ' : '') + (r.start || '?') + ' → ' + (r.deadline || '?');
            if (!groups.has(name)) groups.set(name, []);
            groups.get(name).push(i);
        });
        const update = () => {
            const dates = { ...DEFAULT_CFG, ...d.dates, useToday: false },
                { startStr, endStr } = resolveWindowStrings(dates);
            const reason = validateWindowCfg(dates, true);
            const picked = rows.filter((r, i) => d.selected.has(ids[i]));
            const count = picked.length;
            const hint = get('[data-device-note]');
            hint.textContent = d.device ? 'Включить для всех выбранных тестов, даже при тех же датах.' :
                'Отключить для всех выбранных тестов, даже при тех же датах. Другие ограничения сохранятся.';
            hint.style.color = d.device ? '' : '#994000';
            const hidden = picked.length - list.querySelectorAll('[data-move-item]:checked').length;
            get('[data-move-count]').textContent =
                'Выбрано ' + picked.length + (hidden ? ' · вне поиска ' + hidden : '');
            get('[data-move-note]').textContent =
                reason ||
                (startStr + ' → ' + endStr + (d.device ? ' · Только зарегистрированные ПК' : ' · Снять требование регистрации ПК'));
            run.disabled = !!reason || !count || busy();
            run.textContent = (d.auto ? 'Перенести' : 'Начать перенос') + ' · ' + count;
        };
        const draw = () => {
            list.replaceChildren();
            const query = foldKazCyr(d.query).split(' ').filter(Boolean);
            for (const [name, indices] of groups) {
                const visible = indices.filter((i) => query.every((w) => foldKazCyr(rows[i].title).includes(w)));
                if (!visible.length) continue;
                const part = document.createElement('section');
                part.className = 'ub-batch';
                part.innerHTML =
                    '<div class="ub-row ub-spread"><label><input type="checkbox" data-move-all> ' +
                    html(name) +
                    ' · ' +
                    visible.length +
                    '</label>' +
                    '</div>';
                const all = part.querySelector('input');
                const eligible = visible.filter((i) => !rows[i].reason && !rows[i].started && !rows[i].missed);
                const sync = () => {
                    const n = eligible.filter((i) => d.selected.has(ids[i])).length;
                    all.checked = !!n && n === eligible.length;
                    all.indeterminate = !!n && !all.checked;
                    all.disabled = !eligible.length;
                };
                all.onchange = () => {
                    for (const i of eligible) d.selected[all.checked ? 'add' : 'delete'](ids[i]);
                    draw();
                };
                sync();
                for (const i of visible) {
                    const r = rows[i],
                        label = document.createElement('label');
                    label.innerHTML =
                        '<input type="checkbox" data-move-item="' +
                        i +
                        '"><span>' +
                        html(r.title || 'Без названия') +
                        '</span><small>' +
                        html(r.reason || r.status + (r.used ? ' · попыток ' + r.used : '')) +
                        '</small>';
                    const input = label.firstChild;
                    input.checked = d.selected.has(ids[i]);
                    input.disabled = !!r.reason;
                    input.onchange = () => {
                        d.selected[input.checked ? 'add' : 'delete'](ids[i]);
                        sync();
                        update();
                    };
                    part.append(label);
                }
                list.append(part);
            }
            if (!list.childElementCount) list.textContent = 'Нет совпадений';
            update();
        };
        for (const el of root.querySelectorAll('[data-move-date]'))
            el.oninput = () => {
                d.dates[el.dataset.moveDate] = el.value;
                update();
            };
        get('[data-move-device]').onchange = (e) => {
            d.device = e.target.checked;
            update();
        };
        get('[data-move-auto]').onchange = (e) => {
            d.auto = e.target.checked;
            update();
        };
        get('[data-move-search]').oninput = (e) => {
            d.query = e.target.value;
            draw();
        };
        get('[data-ub-move-clear]').onclick = () => {
            d.selected.clear();
            draw();
        };
        for (const [i, attr] of ['today', 'tomorrow'].entries())
            get('[data-ub-move-' + attr + ']').onclick = () => {
                const day = new Date();
                day.setDate(day.getDate() + i);
                d.dates.startDate = d.dates.endDate =
                    day.getFullYear() + '-' + pad2(day.getMonth() + 1) + '-' + pad2(day.getDate());
                renderPanelBody();
            };
        run.onclick = () => startMoves(d);
        draw();
    }
    function renderJob(container, job) {
        const item = job.items[job.currentIdx];
        const { startStr, endStr } = resolveWindowStrings(job.cfg);
        container.innerHTML = `<div class="ub-card">
            <strong>Перенос дат · ${job.currentIdx + 1} из ${job.items.length}</strong>
            <div>${html(job.studentName)} · ${html(job.groupName)}</div>
            <b>${html(item.title)}</b><progress style="width:100%" max="${job.items.length}" value="${job.currentIdx}"></progress>${item.start ? '<div class=ub-muted>Было · ' + html(item.start) + ' — ' + html(item.deadline) + '</div>' : ''}<div>Новые сроки · ${html(startStr)} — ${html(endStr)}</div>
            ${job.applyDevice ? '<div>Только зарегистрированные компьютеры — ' + (job.cfg.requireDevice ? 'включить' : 'выключить') + '</div>' : ''}
            <div>Сохранено ${job.saved} · Пропущено ${job.skipped} · ${job.cfg.autoConfirm ? 'Автосохранение' : 'Проверьте форму и сохраните в UTS'}</div>
            <div class="ub-row">${button('job-retry', 'Проверить снова')}${button('job-skip', 'Пропустить')}
                ${button('job-cancel', 'Завершить перенос', 'ub-btn-danger')}</div></div>`;
        container.querySelector('[data-ub-job-retry]').onclick = () => {
            if (isAnyAntModalVisible()) return setPanelStatus('Сначала закройте окно редактирования.', true);
            clearRescheduleWatchTimer();
            processRescheduleOnCurrentPage();
        };
        container.querySelector('[data-ub-job-skip]').onclick = () => advanceRescheduleQueue(job);
        container.querySelector('[data-ub-job-cancel]').onclick = () => {
            if (isAnyAntModalVisible() || busy())
                return setPanelStatus('Сначала закройте окно редактирования.', true);
            clearRescheduleQueue();
            gmSet(KEY_PENDING_SEARCH, {
                reopenOnly: true,
                move: job.move,
                studentUrl: job.studentUrl,
                statusMessage: 'Перенос остановлен. Сохранено ' + job.saved + '.',
                ts: Date.now(),
            });
            location.assign(safeRoute(job.studentUrl, true));
        };
    }

    function rowNeedsCheck(row) {
        return !row.autoUnchecked && !row.test;
    }

    function subjectLabel(row) {
        const s = row.subject;
        return '«' + s.raw + '»' + (s.sourceRow ? ' (строка ' + s.sourceRow + ')' : '');
    }
    function duplicateGroups(items) {
        const groups = new Map();
        for (const row of items) {
            const key = testKey(row.test);
            if (!groups.has(key)) groups.set(key, []);
            groups.get(key).push(row);
        }
        for (const [key, group] of groups) if (group.length < 2) groups.delete(key);
        return groups;
    }
    function duplicateMessage(group) {
        return (
            (group.length === 2 ? 'Две дисциплины' : 'Несколько дисциплин') +
            ' выбраны для теста «' +
            group[0].test.title +
            '» — ' +
            group.map(subjectLabel).join(', ') +
            '. Оставьте одну галочку или замените тест.'
        );
    }
    function selectedElsewhere(test, row) {
        return state.rows.filter(
            (other) =>
                other !== row &&
                other.checked &&
                !other.autoUnchecked &&
                other.test &&
                testKey(other.test) === testKey(test)
        );
    }
    function attemptsLabel(info) {
        if (!info?.attempts) return '';
        const { used, limit } = info.attempts;
        if (limit === '∞') return 'Попытки без лимита';
        if (Number(limit) < used || Number(limit) === 0) return '';
        return Number(limit) === used
            ? 'Попытки закончились'
            : 'Осталось попыток — ' + (Number(limit) - used) + ' из ' + limit;
    }
    function checkRow(row, cfg, lang, spec, duplicates) {
        const errors = [],
            warnings = [],
            why = [];
        const t = row.test,
            raw = row.subject.raw;
        if (duplicates.has(row)) errors.push('Тест выбран несколько раз');
        if (rowNeedsCheck(row)) warnings.push(row.deptNote || 'Тест не выбран');
        if (!t) return { errors, warnings, why };
        if (row.checked && Number(cfg.questionCount) > t.questions)
            errors.push('В банке ' + t.questions + ' вопросов, требуется ' + cfg.questionCount);
        const { variants, kazRusMode } = resolveSpecialQuery(raw, lang);
        const queries = [...new Set([raw, ...variants].map(subjectKey))].filter(Boolean);
        const disc = subjectKey(t.discipline),
            title = subjectKey(t.title);
        const exactDisc = !!disc && queries.includes(disc),
            exactTitle = !!title && queries.includes(title);
        const compatible = compatibleLanguage(t, lang, kazRusMode);
        const codes = profileCodes(t, spec);
        if (exactDisc) why.push('Совпала дисциплина');
        if (exactTitle) why.push('Совпало название');
        if (t.manualDuplicate) warnings.push('Дубли в UTS · язык и автор не подтверждены');
        else if (!compatible) warnings.push('Другое отделение или язык предмета · ' + (t.lang || t.title));
        else if (lang && inferTestStreamLang(t) === lang) why.push('Совпало отделение');
        if (codes.size && !codes.has(spec?.code)) warnings.push('Другая специальность');
        else if (codes.size) why.push('Совпала специальность');
        const source = subjectKey(raw);
        const contrast =
            (/общая часть/.test(source) && /особенная часть/.test(title)) ||
            (/особенная часть/.test(source) && /общая часть/.test(title));
        const score = Math.max(
            0,
            ...queries.flatMap((q) => [title, disc].map((n) => tokenSimilarityFromTokens(tokenize(q), tokenize(n))))
        );
        if (contrast) warnings.push('Разные части дисциплины');
        else if (!exactTitle && !exactDisc && score < 65 && row.status !== 'auto')
            warnings.push('Слабое совпадение с предметом');
        if (row.similar) warnings.push('Есть похожее назначение');
        const pref = preference(raw, lang, spec, t, getPreparedBank(loadBank()));
        if (row.deptNote) why.push(row.deptNote);
        if (pref.note) why.push(pref.note);
        if (row.autoUnchecked) return { errors, warnings: [], why: [...new Set(why)] };
        return {
            errors,
            warnings,
            why: [...new Set(why)],
            diff: contrast || (!exactTitle && !exactDisc && score < 65 && row.status !== 'auto'),
        };
    }
    function highlightWords(text, other, show) {
        if (!show) return html(text);
        const words = new Set(subjectKey(other).split(' '));
        return String(text)
            .split(/([\p{L}\d]+)/u)
            .map((w) => {
                const key = subjectKey(w);
                return key && !words.has(key) ? '<mark class="ub-word">' + html(w) + '</mark>' : html(w);
            })
            .join('');
    }
    function generalWarnings(cfg) {
        const notes = [];
        const { startStr, endStr } = resolveWindowStrings(cfg);
        const start = parseRuDateTime(startStr),
            end = parseRuDateTime(endStr);
        if (start && end && end > start && end > Date.now()) {
            const minutes = (end - Math.max(Date.now(), start.getTime())) / 60000;
            if (minutes < Number(cfg.timeLimitMinutes))
                notes.push(
                    'До закрытия доступно ' +
                        Math.floor(minutes) +
                        ' мин. На попытку задано ' +
                        cfg.timeLimitMinutes +
                        ' мин.'
                );
        }
        const meta = loadBankMeta();
        const day = meta?.fileName?.match(/20\d\d-\d\d-\d\d/)?.[0];
        const date = (day && parseRuDateTime(isoToRuDate(day) + ' 00:00')) || parseRuDateTime(meta?.updatedAt);
        if (date && getCalendarDaysAgo(date) >= 14)
            notes.push('Банку тестов уже две недели или больше. Загрузите свежую выгрузку.');
        return notes;
    }
    function assignmentRow(r, i, duplicates, check) {
        const conflict = duplicates.get(r);
        const info = r.existingInfo;
        const tag = r.autoUnchecked
            ? info?.isRecentMissed
                ? 'Перенос'
                : /^сдано/i.test(info?.status)
                  ? 'Уже назначен · сдано'
                  : 'Уже назначен'
            : { auto: 'Подобран', dict: 'Словарь', manual: 'Вручную' }[r.status] || 'Уточнить';
        const color = r.autoUnchecked ? 'blue' : r.test ? 'green' : 'yellow';
        const status = info
            ? `<div class="ub-muted">${html([info.howAssigned, info.status, info.stage, info.percentText].filter(Boolean).join(' · '))}</div>`
            : '';
        const meta = r.subject.sourceRow ? 'Строка ' + r.subject.sourceRow : '';
        const attempts = attemptsLabel(info);
        const edited =
            r.test && activeSheetNow()?.edits?.some((e) => e.raw === r.subject.raw && e.test === testKey(r.test));
        const shown = r.test
            ? `<strong>${highlightWords(r.test.title, r.subject.raw, check.diff)}</strong><div class="ub-muted">${html(r.test.type)} · ${r.test.questions} вопр. · ${r.test.equivalents ? 'Любой из ' + r.test.equivalents : html(r.test.updatedRaw || 'без даты')}</div>`
            : `<span>${html(r.deptNote || 'Выберите тест')}</span>${r.staleDictTitle ? '<div class="ub-muted">Раньше — ' + html(r.staleDictTitle) + '</div>' : ''}`;
        const box = `<input type="checkbox" aria-label="Выдать тест по предмету ${html(r.subject.raw)}" data-ub-row-check="${i}"
            ${r.checked ? 'checked' : ''} ${!r.test || r.autoUnchecked ? 'disabled' : ''}>`;
        return `<tr data-ub-line="${i}" tabindex="-1" class="${conflict || check.errors.length ? 'ub-duplicate' : r.autoUnchecked ? 'ub-row-muted' : !r.test ? 'ub-row-warn' : r.checked ? 'ub-row-ok' : ''} ${state.openPickerIdx === i ? 'ub-editing' : ''}">
            <td>${box}</td>
            <td>${highlightWords(r.subject.raw, r.test?.title, check.diff)}<div class="ub-muted">${html(meta)}
              ${r.subject.splitFrom ? '<span class="ub-inline-tag" title="' + html(r.subject.splitFrom) + '">Модуль</span>' : ''}</div></td>
            <td><div class="ub-test-row"><div>${shown}</div>${button('open-picker="' + i + '"', r.test ? 'Заменить' : 'Выбрать', 'ub-btn-sm')}</div>
            ${check.errors
                .filter((x) => !conflict || !x.startsWith('Тест выбран'))
                .map((x) => '<div class="ub-conflict">' + html(x) + '</div>')
                .join('')}
            ${check.warnings
                .filter((x) => r.test && x !== 'Есть похожее назначение')
                .map((x) => '<div class="ub-possible">' + html(x) + '</div>')
                .join('')}
            ${r.similar ? '<details class="ub-possible"><summary>Есть похожее назначение</summary>' + html([r.similar.assignmentTitle, r.similar.howAssigned, r.similar.status, r.similar.deadlineRaw].filter(Boolean).join(' · ')) + '</details>' : ''}</td>
            <td>${
                conflict
                    ? '<strong class="ub-conflict">Повтор теста</strong><div class="ub-muted">Также у ' +
                      html(
                          conflict
                              .filter((x) => x !== r)
                              .map(subjectLabel)
                              .join(', ')
                      ) +
                      '</div>'
                    : '<span tabindex="0" class="ub-badge ub-badge-' +
                      color +
                      '" title="' +
                      html(check.why.join('\n')) +
                      '">' +
                      tag +
                      '</span>'
            }${edited ? '<div class="ub-edited">Выбрано вручную</div>' : ''}${status}${attempts ? '<div class="ub-muted">' + html(attempts) + '</div>' : ''}${r.test && !info && !conflict ? '<div class="ub-muted">' + html(r.deptNote) + '</div>' : ''}</td>
        </tr>${state.openPickerIdx === i ? '<tr><td colspan="4">' + pickerMarkup(r) + '</td></tr>' : ''}`;
    }

    function pickerMarkup(row) {
        return `<div class="ub-picker-box">
            <div class="ub-row"><b>${html(row.subject.raw)}</b>
            ${button('picker-close', 'Закрыть выбор', 'ub-btn-sm')}</div>
            <input type="search" class="ub-input" placeholder="Название теста, предмет или автор" aria-label="Поиск в банке" value="${html(state.pickerQuery)}" data-ub-picker-search>
            <div class="ub-row">
            ${loadDict()[row.dictKey]?.pinned ? '<div class="ub-muted">В словаре закреплён тест. Замена действует только для этого листа.</div>' : ''}
            <label><input type="checkbox" data-ub-remember ${state.remember ? 'checked' : ''}> Сохранить в словарь отделения</label>
            <label><input type="checkbox" data-ub-picker-spec ${state.pickerUseSpec ? 'checked' : ''} ${state.remember ? '' : 'disabled'}> Только для этой специальности</label>
            </div>
            <div class="ub-muted">Процент — сходство с предметом. При сортировке отдельно учитываются бонусы за автора и ваши прошлые выборы.</div><div class="ub-cand-list"></div>
        </div>`;
    }

    function useSpecialtyRule(row, spec) {
        // Разные уровни или версии сами по себе не означают специализацию.
        return Boolean(spec && (row.dictKey?.endsWith('||' + spec.code) || row.hasDeptVariants));
    }

    function updatePicker(container, lang, spec) {
        const row = state.rows[state.openPickerIdx];
        const area = container.querySelector('.ub-cand-list');
        if (!area || !row) return;
        const bank = loadBank();
        const explicitSearch = Boolean(normText(state.pickerQuery));
        const results = rankPicker(row, bank, lang, spec, state.pickerQuery);
        const { kazRusMode } = resolveSpecialQuery(row.subject.raw, lang);
        const index = getPreparedBank(bank).keyIndex;
        const groups = new Map();
        const ratings = new Map();
        for (const rating of results) {
            const item = rating.t;
            const key = testKey(item);
            const matches = index.get(key);
            const common =
                equivalentTest(matches) ||
                (matches?.length > 1 && matches.every(validTest)
                    ? {
                          ...item,
                          lang: '',
                          author: '',
                          discipline: '',
                          updatedRaw: '',
                          updatedTs: 0,
                          equivalents: matches.length,
                          manualDuplicate: true,
                      }
                    : null);
            const value = common || item;
            groups.set(common ? key : item, value);
            ratings.set(value, rating);
            if (!explicitSearch && groups.size >= 25) break;
        }
        const tests = Array.from(groups.values());
        area.innerHTML =
            tests
                .map((test, n) => {
                    const rating = ratings.get(test);
                    const bad = test.manualDuplicate
                        ? ''
                        : !findBankMatchForDictEntry(test, bank)
                          ? 'Разные данные'
                          : !explicitSearch && !compatibleLanguage(test, lang, kazRusMode)
                            ? 'Другое отделение'
                            : '';
                    const owners = selectedElsewhere(test, row);
                    const current = row.test && testKey(test) === testKey(row.test);
                    return `<div class="ub-cand-item ${owners.length ? 'ub-duplicate' : current ? 'ub-current-test' : ''}">
                <div>${owners.length ? '<div class="ub-conflict">Уже выбран для ' + html(owners.map(subjectLabel).join(', ')) + '</div>' : ''}
                ${current ? '<div class="ub-success">✓ Текущий вариант</div>' : ''}
                <div class="ub-muted"><span class="ub-badge ub-badge-${rating.score >= 85 ? 'green' : 'blue'}">${rating.score}%</span> ${html(rating.reason)}</div><strong>${html(test.title)}</strong>
                <div class="ub-muted">${html([test.type, test.questions + ' вопр.', test.lang, test.updatedRaw, test.author].filter(Boolean).join(' · '))}</div>
                <div class="ub-muted">${html(test.discipline)}</div>
                ${
                    test.manualDuplicate
                        ? '<div class="ub-conflict">UTS не различает эти варианты. Выбор только вручную, без словаря.</div>' +
                          index
                              .get(testKey(test))
                              .map((t) => html([t.lang, t.author, t.discipline].filter(Boolean).join(' · ')))
                              .join('<br>')
                        : test.equivalents
                          ? '<div class="ub-muted">UTS не указывает автора. Подойдёт один из вариантов<br>' +
                            index
                                .get(testKey(test))
                                .map((t) => html([t.author, t.updatedRaw].filter(Boolean).join(' · ')))
                                .join('<br>') +
                            '</div>'
                          : ''
                }</div>
                ${button('pick="' + n + '"', test.manualDuplicate ? 'Выбрать с риском' : bad || (!rating.compatible ? 'Выбрать разово' : test.equivalents ? 'Любой из ' + test.equivalents : 'Выбрать'), 'ub-btn-sm', !!bad)}</div>`;
                })
                .join('') || '<div class="ub-muted">Совпадений нет. Сократите запрос или обновите банк.</div>';
        area.querySelectorAll('[data-ub-pick]').forEach(
            (btn) =>
                (btn.onclick = () => {
                    const test = tests[Number(btn.dataset.ubPick)];
                    if (
                        !sameQueue() ||
                        bankVersion(gmGet(KEY_BANK_META, null)) !== bankVersion(loadBankMeta()) ||
                        state.contextKey !== pageKey(readStudentPageContext(activeSheetNow()))
                    )
                        return setPanelStatus('Данные изменились. Обновите панель и повторите выбор.', true);
                    if (!test || (!test.manualDuplicate && !findBankMatchForDictEntry(test, bank))) return;
                    const already = selectedElsewhere(test, row);
                    if (
                        already.length &&
                        !window.confirm(
                            duplicateMessage([...already, { subject: row.subject, test }]) +
                                '\nВсё равно выбрать этот тест?'
                        )
                    )
                        return;
                    if (
                        test.manualDuplicate &&
                        !window.confirm(
                            '«' +
                                test.title +
                                '» · ' +
                                test.type +
                                ' · ' +
                                test.questions +
                                ' вопр.\n\n' +
                                index
                                    .get(testKey(test))
                                    .map((t) => [t.lang, t.author, t.discipline].filter(Boolean).join(' · '))
                                    .join('\n') +
                                '\n\nUTS показывает одинаковые варианты. В форму попадёт первый доступный. Язык, автор и дисциплина могут отличаться от нужных.\n\nВыбрать разово без сохранения в словарь?'
                        )
                    )
                        return;
                    const otherLanguage = !test.manualDuplicate && !compatibleLanguage(test, lang, kazRusMode);
                    if (otherLanguage && !explicitSearch) return;
                    const codes = profileCodes(test, spec);
                    const conflicting = otherLanguage || (codes.size && !codes.has(spec?.code));
                    if (
                        !test.manualDuplicate &&
                        conflicting &&
                        !window.confirm(
                            '«' +
                                test.title +
                                '» · ' +
                                test.lang +
                                '\n' +
                                (otherLanguage ? 'Другое отделение или язык предмета. ' : '') +
                                (codes.size && !codes.has(spec?.code) ? 'Другая специальность. ' : '') +
                                'Выбрать только для этого листа без записи в словарь?'
                        )
                    )
                        return;
                    const finishEdit = beforeEdit('замена теста');
                    const remember = state.remember && !conflicting && !test.manualDuplicate;
                    if (test.manualDuplicate)
                        confirmedDuplicates.set(test, { bank, subject: row.subject.raw, key: state.selectionKey });
                    if (remember && (!lang || (state.pickerUseSpec && !spec)))
                        return setPanelStatus(
                            'Сначала укажите отделение и специальность или снимите «Сохранить в словарь».',
                            true
                        );
                    let scope = '';
                    if (remember) {
                        const code = state.pickerUseSpec || codes.size ? spec.code : '';
                        const k = buildDictKey(normText(row.subject.raw), lang, code);
                        const dict = cleanDictionary(gmGet(KEY_DICT, {}));
                        const old = dict[k];
                        const different = old && testKey(old) !== testKey(test);
                        const narrower =
                            row.dictKey && row.dictKey !== k && row.dictKey.endsWith('||' + spec?.code) && !code
                                ? row.dictKey
                                : '';
                        if ((old?.pinned && (different || isDictEntryStale(old, bank))) || dict[narrower]?.pinned)
                            return setPanelStatus(
                                'Запись закреплена. Снимите «Сохранить в словарь» для разового выбора или открепите запись во вкладке «Банк и словарь».',
                                'warn'
                            );
                        if (narrower) {
                            if (
                                !window.confirm(
                                    'Заменить отдельную запись для этой специальности общей для отделения? Другие отдельные записи сохранятся.'
                                )
                            )
                                return;
                            delete dict[narrower];
                        }
                        if (
                            different &&
                            !window.confirm('Заменить в словаре «' + old.title + '» на «' + test.title + '»?')
                        )
                            return;
                        if (
                            !old &&
                            !narrower &&
                            subjectKey(test.discipline) !== subjectKey(row.subject.raw) &&
                            subjectKey(test.title) !== subjectKey(row.subject.raw) &&
                            !window.confirm(
                                'Названия дисциплин различаются. Запомнить «' +
                                    row.subject.raw +
                                    '» → «' +
                                    test.title +
                                    '» для ' +
                                    (code ? 'этой специальности' : 'всего отделения') +
                                    '? Для разового выбора снимите галочку сохранения.'
                            )
                        )
                            return;
                        dict[k] = {
                            ...test,
                            originalSubject: row.subject.raw,
                            specialtyCode: code,
                            savedAt: new Date().toISOString(),
                            pinned: !!old?.pinned,
                            choices: different ? 1 : (old?.choices || 0) + 1,
                            changes: (old?.changes || 0) + Number(!!different),
                            previous: different
                                ? [
                                      old.title + ' · ' + old.type + ' · ' + old.questions + ' вопр.',
                                      ...old.previous,
                                  ].slice(0, 3)
                                : old?.previous || [],
                        };
                        const verify = matchSubject(row.subject.raw, lang, spec, bank, dict);
                        if (
                            verify.status !== 'dict' ||
                            verify.dictKey !== k ||
                            testKey(verify.test) !== testKey(test)
                        )
                            return setPanelStatus(
                                'Выбор перекрыт другой записью. Проверьте «Только для этой специальности» или снимите сохранение.',
                                'warn'
                            );
                        saveDict(dict);
                        scope = code
                            ? 'для этой специальности'
                            : 'для всех специальностей ' + (lang === 'RU' ? 'РО' : 'КО');
                        state.manual.delete(row.subject.raw);
                    } else
                        state.manual.set(row.subject.raw, otherLanguage ? { ...test, manualLanguage: lang } : test);
                    state.openPickerIdx = -1;
                    recomputeMatches();
                    const next = state.rows.find((x) => x.subject.raw === row.subject.raw);
                    if (next?.test && testKey(next.test) === testKey(test) && !next.autoUnchecked)
                        next.checked = true;
                    const sheet = activeSheetNow();
                    sheet.edits = (sheet.edits || []).filter((e) => e.raw !== row.subject.raw);
                    if (next?.test && testKey(next.test) === testKey(test))
                        sheet.edits.push({ raw: row.subject.raw, test: testKey(test) });
                    if (!saveRowChoices()) return;
                    if (
                        !test.manualDuplicate &&
                        !conflicting &&
                        lang &&
                        next?.checked &&
                        testKey(next.test) === testKey(test)
                    )
                        noteChoice(row.subject.raw, lang, spec, test);
                    finishEdit();
                    if (state.filter === 'check' && !state.rows.some(rowNeedsCheck)) state.filter = 'all';
                    renderPanelBody();
                    if (!next?.test || testKey(next.test) !== testKey(test))
                        return setPanelStatus(
                            'Для предмета есть более точное правило. Проверьте специальность в словаре.',
                            'warn'
                        );
                    if (test.manualDuplicate)
                        return setPanelStatus('Дубль выбран разово. Язык и автор в UTS не подтверждены.', 'warn');
                    setPanelStatus(
                        remember
                            ? 'В словаре — «' + row.subject.raw + '» → «' + test.title + '» · ' + scope + '.'
                            : 'Выбор сохранён для этого листа.'
                    );
                })
        );
    }

    function renderAssignTab(container) {
        const bank = loadBank(),
            queue = loadQueue(),
            sheet = activeSheetNow(),
            cfg = loadCfg();
        const ctx = readStudentPageContext(sheet),
            match = isSheetOpenOnPage(sheet, ctx);
        const lang = state.langOverride === 'AUTO' ? ctx.lang : state.langOverride;
        const spec = resolveEffectiveSpecialty(ctx);
        const page = match ? historyPage() : null;
        const fullHistory = cachedHistory(ctx, page);
        const needsScan = match && !fullHistory && (page?.paged || !page || historyFiltered());
        const historyNotice = needsScan
            ? state.scanning
                ? 'Проверяю страницы назначений…'
                : !page
                  ? 'Дождитесь загрузки таблицы назначений.'
                  : historyFiltered()
                    ? 'Снимите фильтры в карточке для проверки всех страниц.'
                    : page.unknown
                      ? 'Не удалось определить страницы. Обновите карточку.'
                      : historyFailure
                        ? 'Неполная история. Нажмите «Обновить статусы».'
                        : 'Ожидаю загрузки истории назначений…'
            : '';
        const problem = contextProblem(sheet, ctx) || historyNotice || validateWindowCfg(cfg, true);
        const on = (name, fn) => {
            const el = container.querySelector('[data-ub-' + name + ']');
            if (el) el.onclick = fn;
        };
        const help = !bank.length
            ? filePicker('bank', '1. Загрузить банк тестов', 'Полная выгрузка UTS в Excel. Перетащите файл сюда.')
            : `<div class="ub-row ub-spread"><span>Банк · ${bank.length} тестов ${loadBankMeta()?.partial ? ' · Проверьте полноту выгрузки' : ''}</span>${button('to-bank', 'Обновить банк', 'ub-btn-sm')}</div>`;
        if (!sheet) {
            container.innerHTML = `<div class="ub-card">${help}</div>
                ${filePicker('transcript', '2. Открыть транскрипт', 'Одна книга Excel. Каждый студент на отдельном листе.')}
                <div class="ub-card"><strong>3. Сверить студента и тесты</strong>
                <div>Скрипт подберёт тесты и покажет спорные строки. Вы сможете заменить любой вариант.</div>
                <div class="ub-muted">${cfg.autoConfirm ? 'Включена автоматическая отправка. Проверьте настройки.' : 'После заполнения нажмите «Назначить» в UTS самостоятельно.'}</div></div>`;
            on('to-bank', () => switchTab('bank'));
            bindFile(container, 'bank', handleBankFile);
            bindFile(container, 'transcript', handleTranscriptFile);
            return;
        }

        const ready = state.rows.filter((r) => r.test && r.checked && !r.autoUnchecked);
        const groups = duplicateGroups(ready);
        const duplicates = new Map();
        for (const group of groups.values()) for (const row of group) duplicates.set(row, group);
        if (state.filter === 'duplicates' && !duplicates.size) state.filter = 'all';
        const selectable = state.rows.filter((r) => r.test && !r.autoUnchecked);
        const unresolved = state.rows.filter(rowNeedsCheck).length;
        const warnings = state.rows.filter((r) => r.similar).length;
        const checks = state.rows.map((r) => checkRow(r, cfg, lang, spec, duplicates));
        const notices = generalWarnings(cfg);
        const problems = checks.map((c, i) => ({ ...c, i })).filter((c) => c.errors.length || c.warnings.length);
        const errors = problems.filter((c) => c.errors.length);
        const warnRows = problems.filter((c) => c.warnings.length);
        const globalIssues = [
            ...new Set([contextProblem(sheet, ctx), historyNotice, validateWindowCfg(cfg, true)].filter(Boolean)),
        ];
        const errorCount = errors.length + globalIssues.length,
            warningCount = warnRows.length + notices.length;
        const modes = { issues: problems, errors, warn: warnRows };
        if (modes[state.filter] && !modes[state.filter].length) state.filter = 'all';
        const reviewBar =
            errorCount || warningCount
                ? '<div class="ub-reviewbar">' +
                  (errorCount
                      ? button('review-errors', 'Ошибки · ' + errorCount, 'ub-btn-sm ub-review-errors')
                      : '') +
                  (warningCount
                      ? button('review-warn', 'Проверить · ' + warningCount, 'ub-btn-sm ub-review-warn')
                      : '') +
                  (problems.length
                      ? button(
                            'review-all',
                            modes[state.filter] ? 'Все предметы' : 'Только проблемы',
                            'ub-btn-sm ub-btn-ghost'
                        )
                      : '') +
                  '</div>'
                : '<span class="ub-success">✓ Проверка пройдена</span>';
        const issueList =
            modes[state.filter]
                ?.map(
                    ({ i, errors, warnings }) =>
                        '<div class="ub-issue"><div><b>' +
                        html(subjectLabel(state.rows[i])) +
                        '</b><div class="ub-muted">' +
                        html([...errors, ...warnings].join(' · ')) +
                        '</div></div>' +
                        button('goto-row="' + i + '"', 'К строке ↓', 'ub-btn-sm') +
                        button('fix-row="' + i + '"', state.rows[i].test ? 'Заменить' : 'Выбрать', 'ub-btn-sm') +
                        '</div>'
                )
                .join('') || '';

        if (!warnings && state.filter === 'similar') state.filter = 'all';
        const visible = (r) =>
            state.filter === 'all' ||
            modes[state.filter]?.some((c) => state.rows[c.i] === r) ||
            (state.filter === 'duplicates' && duplicates.has(r)) ||
            (state.filter === 'similar' && r.similar) ||
            (state.filter === 'check' && rowNeedsCheck(r)) ||
            (state.filter === 'chosen' && r.checked);
        const reschedules = new Map();
        for (const r of state.rows) {
            const rec = r.existingInfo;
            if (rec?.isRecentMissed && rec.assignmentHref)
                reschedules.set(rec.assignmentHref, {
                    title: rec.assignmentTitle,
                    href: rec.assignmentHref,
                    deadline: rec.deadlineRaw,
                    test: r.test,
                    subject: r.subject.raw,
                });
        }
        const { startStr, endStr } = resolveWindowStrings(cfg);
        const chips = queue.sheets
            .map(
                (s, i) => `<button type="button" data-ub-sheet="${i}" aria-pressed="${i === queue.activeIndex}"
            class="ub-chip ${i === queue.activeIndex ? 'ub-chip-active' : ''} ${s.done ? 'ub-chip-done' : ''}"
            title="${html(s.studentName)}">${s.done ? '✓ ' : ''}${html(formatSheetChipLabel(s, i))}</button>`
            )
            .join('');
        const missing = queue.skipped?.length ? 'Не разобраны листы — ' + queue.skipped.join(', ') : '';
        const filterButton = (key, label) =>
            button(
                'filter="' + key + '" aria-pressed="' + (state.filter === key) + '"',
                label,
                'ub-btn-sm' +
                    (state.filter === key ? ' ub-filter-active' : '') +
                    ((key === 'check' && unresolved) || key === 'similar' ? ' ub-attention' : '')
            );
        if (
            state.openPickerIdx >= 0 &&
            (!state.rows[state.openPickerIdx] || !visible(state.rows[state.openPickerIdx]))
        )
            state.openPickerIdx = -1;
        const rowHtml = state.rows
            .map((r, i) => (visible(r) ? assignmentRow(r, i, duplicates, checks[i]) : ''))
            .join('');
        const mode = cfg.autoConfirm ? 'Автоотправка включена' : '';
        const next = nextPendingIndex(queue);
        const finished = sheet.done && next < 0;
        const needName =
            sheet.nameFromTab || personKey(sheet.studentName).split(' ').length < 2 || sheet.studentNames?.length > 1;
        const needData = needName || (match && !!contextProblem(sheet, ctx));
        const aliasMatch = !match && ctx.isStudentPage && listedSurname(sheet, ctx.studentName);
        const language = (code) => ({ RU: 'РО · русский', KK: 'КО · казахский' })[code] || 'язык не указан';
        const program = ctx.opText.replace(
            /\s*\((?:Russian|Kazakh|русский|казахский|қазақша|қазақ|ро|[кқ]о)\)\s*$/i,
            ''
        );
        const langDiff = match && ctx.siteLang && sheet.excelLang && ctx.siteLang !== sheet.excelLang;
        const siteProgram = programFrom(program, '', false),
            excelProgram = programFrom(sheet.excelSpecialty, '', false);
        const programDiff =
            match &&
            siteProgram &&
            excelProgram &&
            (siteProgram.code !== excelProgram.code ||
                (siteProgram.markers[1] &&
                    excelProgram.markers[1] &&
                    siteProgram.markers[1] !== excelProgram.markers[1]));
        const compareField = (value, diff, field) =>
            diff
                ? '<mark class="ub-difference" title="' +
                  field +
                  ' различается в карточке и Excel">' +
                  html(value) +
                  '</mark>'
                : html(value);
        const siteLine = match
            ? [
                  html(ctx.groupName),
                  compareField(language(ctx.siteLang), langDiff, 'Язык'),
                  compareField(program || 'программа не указана', programDiff, 'Программа'),
              ]
                  .filter(Boolean)
                  .join(' · ')
            : 'Откройте карточку для сверки';
        const excelLine = [
            compareField(language(sheet.excelLang), langDiff, 'Язык'),
            compareField(sheet.excelSpecialty || 'программа не указана', programDiff, 'Программа'),
        ].join(' · ');
        const manualLine = [
            state.langOverride !== 'AUTO' && language(lang),
            state.specOverride !== 'AUTO' && (spec?.label || 'Общие тесты'),
        ]
            .filter(Boolean)
            .join(' · ');
        const primary = (id, label, disabled = false) => button(id, label, 'ub-btn-primary', disabled);
        let mainAction,
            summary,
            reviewPrimary = false;
        const canJump =
            unresolved > 0 &&
            (state.openPickerIdx < 0 ||
                unresolved > 1 ||
                !state.rows[state.openPickerIdx] ||
                !rowNeedsCheck(state.rows[state.openPickerIdx]));
        const jumpLabel = state.openPickerIdx >= 0 ? 'Следующий предмет →' : 'К проверке · ' + unresolved;
        const details = sheet.done ? (sheet.autoDone ? 'Все тесты назначены' : 'Отмечено вручную') : '';
        if (sheet.done) {
            mainAction = finished
                ? primary('new-workbook', 'Открыть следующую книгу')
                : primary('next-student', 'Следующий студент →');
            summary = `<b class="ub-success">✓ ${finished ? 'Все студенты обработаны' : details}</b><div class="ub-muted">${finished ? html(queue.fileName) : 'Далее — ' + html(queue.sheets[next].studentName || queue.sheets[next].sheetName)}</div>`;
        } else {
            summary = `<button type="button" data-ub-dates class="ub-dates" title="Открыть настройки сроков">${html(startStr)} — ${html(endStr)}</button><div class="ub-muted">${html(mode)}</div>`;
            if (!bank.length) mainAction = primary('bank-action', 'Загрузить банк');
            else if (needName) mainAction = primary('fix-data', 'Уточнить ФИО');
            else if (aliasMatch) mainAction = primary('confirm-surname', 'Подтвердить фамилию');
            else if (!match)
                mainAction = primary('find-student', state.isSearchingStudent ? 'Ищу студента…' : 'Найти студента');
            else if (needData) mainAction = primary('fix-data', 'Сверить данные');
            else if (needsScan)
                mainAction = primary(
                    'check-pages',
                    state.scanning ? 'Проверяю…' : 'Проверить страницы',
                    !page || !!page.unknown || historyFiltered()
                );
            else if (problem) mainAction = primary('edit-window', 'Проверить сроки');
            else if (duplicates.size)
                mainAction = primary('show-duplicates', 'Показать повторы · ' + duplicates.size);
            else if (errors.length) mainAction = primary('resolve-errors', 'Исправить ошибки');
            else if (ready.length)
                mainAction = primary(
                    'fill-modal',
                    state.isRunning
                        ? 'Заполняю…'
                        : cfg.autoConfirm
                          ? 'Заполнить и отправить · ' + ready.length
                          : 'Заполнить форму · ' + ready.length,
                    state.openPickerIdx >= 0
                );
            else if (reschedules.size) mainAction = primary('reschedule', 'Перенести даты · ' + reschedules.size);
            else if (unresolved) {
                reviewPrimary = true;
                mainAction = canJump ? primary('jump-review', jumpLabel) : button('end-review', 'Закрыть выбор');
            } else if (selectable.length)
                mainAction = primary('choose-all', 'Отметить доступные · ' + selectable.length);
            else mainAction = primary('fix-data', 'Проверить отметку');
        }
        container.innerHTML = `
          ${!bank.length || loadBankMeta()?.partial ? help : ''}
          <div class="ub-file-bar">
            <div class="ub-row ub-spread"><span class="ub-filename" title="${html(queue.fileName)}">${html(queue.fileName)}</span>
            <div class="ub-row"><span class="ub-muted">Лист ${queue.activeIndex + 1} из ${queue.sheets.length} · ${cfg.personalOnly ? 'Только личные' : 'Все назначения'}</span>
            ${button('replace-trigger', 'Сменить транскрипт', 'ub-btn-sm')}</div></div>
            ${missing ? '<div class="ub-mismatch-bar">' + html(missing) + '</div>' : ''}
            ${queue.sheets.length > 1 ? '<div class="ub-chips" aria-label="Листы">' + chips + '</div>' : ''}
            ${queue.sheets.length > 1 ? '<div class="ub-queue-line" aria-hidden="true"><span style="width:' + (100 * queue.sheets.filter((s) => s.done).length) / queue.sheets.length + '%"></span></div>' : ''}
          </div>
          <div class="ub-card ub-student">
            <div class="ub-row ub-spread">
              <div><strong class="ub-name ${sheet.done ? 'ub-success' : ''}">${sheet.done ? '✓ ' : ''}${html(sheet.studentName || 'ФИО не найдено')}</strong>
              <div class="ub-muted" data-ub-source-site><b>Сайт</b><span>${siteLine}</span></div>
              <div class="ub-muted" data-ub-source-excel><b>Excel</b><span>${excelLine}</span></div>
              ${manualLine ? '<div class="ub-muted">Вручную · ' + html(manualLine) + '</div>' : ''}</div>
              <div class="ub-row">${button('to-student', 'ФИО и отделение', 'ub-btn-sm ub-btn-ghost')}
              ${match ? button('refresh', 'Обновить статусы', 'ub-btn-sm') : sheet.done ? button('find-student', 'Открыть карточку', 'ub-btn-sm') : ''}</div>
            </div>
            ${fullHistory ? '<div class="ub-muted ub-success">✓ Проверены все страницы · ' + fullHistory.pages.size + ' из ' + fullHistory.pages.size + ' · Учтено назначений — ' + fullHistory.records.length + '</div>' : ''}
            ${aliasMatch ? '<div class="ub-mismatch-bar">Фамилия указана в Excel. Сверьте карточку — ' + html(ctx.studentName) + ' · ' + html(ctx.groupName) + ' · ' + html(ctx.opText) + '</div>' : !match && ctx.studentName ? '<div class="ub-mismatch-bar">Открыта другая карточка — ' + html(ctx.studentName) + '</div>' : ''}
            <div class="ub-card" data-ub-data hidden>
                                    <div class="ub-ctx-bar">
              <div class="ub-ctx-field"><span>Отделение</span><div class="ub-seg">
              ${['AUTO', 'RU', 'KK'].map((v) => `<button type="button" data-ub-lang="${v}" aria-pressed="${state.langOverride === v}" class="${state.langOverride === v ? 'ub-seg-active' : ''}">${v === 'AUTO' ? 'Авто' + (ctx.lang ? (ctx.lang === 'RU' ? ' · РО' : ' · КО') : '') : v === 'RU' ? 'РО' : 'КО'}</button>`).join('')}
              </div></div>
              <label class="ub-ctx-field">Специальность
              <select class="ub-select" data-ub-spec-override>
              ${[
                  ['AUTO', 'Авто · ' + (ctx.specialty?.label || 'не определена')],
                  ['NONE', 'Общие тесты'],
                  ...specialtyOptions().map((d) => [d.code, d.label]),
              ]
                  .map(
                      ([v, label]) =>
                          `<option value="${v}" ${v === state.specOverride ? 'selected' : ''}>${html(label)}</option>`
                  )
                  .join('')}
              </select></label>
            </div>
            <div class="ub-muted">Автовыбор отделения · ${html(ctx.langSource || 'нет данных')}</div>


            <div class="ub-row ub-spread">${button('edit-name', 'Уточнить ФИО', 'ub-btn-sm')}${button('clear-queue', 'Убрать файл из очереди', 'ub-btn-sm ub-btn-ghost')}</div>
            </div>
          </div>
          <div class="ub-row ub-spread">
            <div class="ub-row ub-filters" role="group" aria-label="Фильтры дисциплин">${filterButton('all', 'Все · ' + state.rows.length)}${filterButton('check', 'Уточнить · ' + unresolved)}${filterButton('chosen', 'Выбрано · ' + ready.length)}
            ${duplicates.size ? filterButton('duplicates', 'Повторы · ' + duplicates.size) : ''}
            ${warnings ? filterButton('similar', 'Похожие · ' + warnings) : ''}</div>
            ${button('toggle-done', sheet.done ? 'Вернуть в работу' : 'Отметить обработанным', sheet.done ? 'ub-btn-sm' : 'ub-btn-sm ub-btn-done-pill')}
          </div>
          ${issueList ? '<div class="ub-card ub-issue-list">' + issueList + '</div>' : ''}
          <div class="ub-grid"><table class="ub-table"><thead><tr>
            <th style="width:34px"><input type="checkbox" data-ub-check-all aria-label="Выбрать все доступные тесты" ${selectable.length === ready.length && ready.length ? 'checked' : ''} ${!selectable.length || state.filter !== 'all' ? 'disabled' : ''}></th>
            <th style="width:30%">Предмет из Excel</th><th>Тест в UTS</th><th style="width:19%">Статус</th></tr></thead>
            <tbody>${rowHtml || '<tr><td colspan="4">В этом разделе нет строк. Выберите «Все».</td></tr>'}</tbody></table></div>
          <div class="ub-actions">
            ${!sheet.done && groups.size ? '<div role="alert" class="ub-duplicate-alert">' + [...groups.values()].map((group) => '<div>' + html(duplicateMessage(group)) + '</div>').join('') + '</div>' : ''}
            ${!sheet.done && !state.isRunning ? '<div class="ub-review-head">' + reviewBar + '</div>' : ''}
            ${!sheet.done && !state.isRunning ? '<div class="ub-notices">' + globalIssues.map((msg) => '<div class="ub-mismatch-bar">' + html(msg) + '</div>').join('') + notices.map((msg) => button('notice="' + (msg.startsWith('Банк') ? 'bank' : 'settings') + '"', msg + ' →', 'ub-btn-sm ub-review-warn')).join('') + '</div>' : ''}
            <div class="ub-row ub-spread">
              <div>${summary}</div>
              <div class="ub-row">${!sheet.done && reschedules.size && ready.length ? button('reschedule', 'Перенести даты · ' + reschedules.size, '', !!problem) : ''}
              ${!sheet.done && bank.length && canJump && !reviewPrimary ? button('jump-review', jumpLabel, 'ub-review') : ''}
              ${mainAction}</div>
            </div>
          </div>`;
        const reviewFilter = (key) => {
            state.filter = modes[key]?.length ? key : 'all';
            state.openPickerIdx = -1;
            renderPanelBody();
            container.querySelector('.ub-issue-list,.ub-notices')?.scrollIntoView({ block: 'nearest' });
        };
        on('review-all', () => reviewFilter(modes[state.filter] ? 'all' : 'issues'));
        on('review-errors', () => reviewFilter('errors'));
        on('resolve-errors', () => reviewFilter('errors'));
        on('review-warn', () => reviewFilter('warn'));
        for (const b of container.querySelectorAll('[data-ub-notice]'))
            b.onclick = () => switchTab(b.dataset.ubNotice);
        for (const b of container.querySelectorAll('[data-ub-goto-row],[data-ub-fix-row]'))
            b.onclick = () => {
                const idx = b.dataset.ubGotoRow ?? b.dataset.ubFixRow;
                state.openPickerIdx = -1;
                renderPanelBody();
                const line = container.querySelector('[data-ub-line="' + idx + '"]');
                line?.focus({ preventScroll: true });
                line?.scrollIntoView({ block: 'center' });
                if (b.dataset.ubFixRow !== undefined) line?.querySelector('[data-ub-open-picker]')?.click();
            };
        on('show-duplicates', () => {
            state.filter = 'duplicates';
            state.openPickerIdx = -1;
            renderPanelBody();
            container.querySelector('tr.ub-duplicate')?.scrollIntoView({ block: 'center' });
        });
        on('replace-trigger', () => {
            if (!busy()) document.getElementById(PANEL_ID).querySelector('[data-ub-replace-input]').click();
        });
        on('new-workbook', () => document.getElementById(PANEL_ID).querySelector('[data-ub-replace-input]').click());
        on('bank-action', () => container.querySelector('[data-ub-bank-input]').click());
        const dataBox = container.querySelector('[data-ub-data]');
        const dataButton = container.querySelector('[data-ub-to-student]');
        const showData = (open) => {
            dataBox.hidden = !open;
            dataButton.setAttribute('aria-expanded', String(open));
            if (open) dataBox.scrollIntoView({ block: 'nearest' });
        };
        on('to-student', () => showData(dataBox.hidden));
        on('fix-data', () => (needName ? container.querySelector('[data-ub-edit-name]').click() : showData(true)));
        on('edit-window', () => switchTab('settings'));
        on('dates', () => switchTab('settings'));
        on('jump-review', () => {
            const pending = state.rows.map((r, i) => (rowNeedsCheck(r) ? i : -1)).filter((i) => i >= 0);
            const idx = pending.find((i) => i > state.openPickerIdx) ?? pending[0];
            if (idx === undefined) return;
            if (state.filter !== 'check') state.filter = 'all';
            state.openPickerIdx = -1;
            renderPanelBody();
            container.querySelector('[data-ub-open-picker="' + idx + '"]')?.click();
        });
        on('end-review', () => container.querySelector('[data-ub-picker-close]')?.click());
        on('choose-all', () => {
            state.filter = 'all';
            state.openPickerIdx = -1;
            renderPanelBody();
            container.querySelector('[data-ub-check-all]')?.click();
        });
        bindFile(container, 'bank', handleBankFile);
        bindDropZone(container.querySelector('.ub-file-bar'), handleTranscriptFile);
        on('to-bank', () => switchTab('bank'));
        on('find-student', () => findAndOpenStudent(sheet));
        const refreshHistory = () => {
            if (busy() || isAnyAntModalVisible()) return setPanelStatus('Сначала закройте форму UTS.', 'warn');
            state.openPickerIdx = -1;
            forgetHistory();
            syncStorageFromGM();
            recomputeMatches();
            renderPanelBody();
            setPanelStatus('Данные обновлены.');
            scanHistory(true);
        };
        on('refresh', refreshHistory);
        on('check-pages', refreshHistory);
        const switchSheet = (idx, forceSearch = false) => {
            if (busy() || idx === queue.activeIndex || !queue.sheets[idx]) return;
            if (!sameQueue() || isAnyAntModalVisible())
                return setPanelStatus('Закройте форму UTS и обновите панель перед переходом.', true);
            queue.activeIndex = idx;
            saveQueue(queue);
            clearRescheduleQueue();
            resetSelection();
            recomputeMatches();
            renderPanelBody();
            container.scrollTop = 0;
            if (forceSearch || cfg.autoFindStudent) findAndOpenStudent(queue.sheets[idx], { isAuto: true });
        };
        container
            .querySelectorAll('[data-ub-sheet]')
            .forEach((b) => (b.onclick = () => switchSheet(Number(b.dataset.ubSheet))));
        on('next-student', () => switchSheet(next, true));
        on('clear-queue', () => {
            if (!sameQueue() || isAnyAntModalVisible())
                return setPanelStatus('Закройте форму и обновите панель.', true);
            if (!window.confirm('Убрать транскрипт и отметки из очереди? Файл на диске сохранится.')) return;
            clearRescheduleQueue();
            gmSet(KEY_PENDING_SEARCH, null);
            saveQueue({ fileName: '', activeIndex: 0, sheets: [] });
            resetSelection();
            switchTab('assign');
        });
        const applyStudentName = (value, studentGroup = '') => {
            if (!value) return;
            if (value.split(' ').length < 2) return setPanelStatus('Введите фамилию и имя.', true);
            if (!sameQueue()) return setPanelStatus('Очередь изменилась. Обновите панель.', true);
            Object.assign(sheet, {
                studentName: value,
                directoryGroup: studentGroup ? directoryGroup(studentGroup) : '',
                studentNames: [value],
                nameFromTab: false,
                corrected: true,
                done: false,
                autoDone: false,
                manualUndone: false,
                excluded: [],
                choices: null,
            });
            saveQueue(queue);
            resetSelection();
            switchTab('assign');
        };
        const studentButton = container.querySelector('[data-ub-edit-name]');
        if (studentButton) {
            const picker = document.createElement('details');
            picker.innerHTML =
                '<summary style="cursor:pointer">Найти в базе студентов</summary><input type="search" class="ub-input" placeholder="ФИО и/или группа" style="width:100%"><div style="display:grid;gap:4px"></div>';
            studentButton.parentElement.after(picker);
            if (!match && state.failedStudent === sheet && directoryRead()) {
                dataButton.insertAdjacentHTML(
                    'beforebegin',
                    button('suggest-name', 'Похожие ФИО', 'ub-btn-sm ub-review')
                );
                on('suggest-name', () => {
                    showData(true);
                    picker.open = true;
                    picker.scrollIntoView({ block: 'nearest' });
                });
            }
            const field = picker.querySelector('input'),
                out = picker.querySelector('div');
            field.oninput = () => {
                const index = directoryData();
                out.replaceChildren();
                if (!index) {
                    out.textContent = 'Загрузите список во вкладке «Банк и словарь».';
                    return;
                }
                const hits = directorySearch(index, field.value);
                if (!hits.length) out.textContent = 'Введите часть ФИО или группу. Можно вместе.';
                drawStudents(out, hits, (r) => {
                    if (directoryRead()?.version !== index.version || activeSheetNow() !== sheet || !sameQueue())
                        return setPanelStatus('Данные изменились. Откройте панель заново.', true);
                    applyStudentName(r.name, r.group);
                    if (cfg.autoFindStudent) findAndOpenStudent(sheet, { isAuto: true });
                });
            };
            picker.ontoggle = () => {
                if (!picker.open) return;
                field.value = sheet.studentName;
                field.oninput();
                field.select();
            };
        }
        on('edit-name', () =>
            applyStudentName(
                cleanText(
                    window.prompt(
                        'Введите полное ФИО по карточке UTS. Изменение действует только в этой очереди.',
                        sheet.studentName
                    )
                )
            )
        );
        on('confirm-surname', () => {
            const live = readStudentPageContext(sheet);
            if (
                busy() ||
                isAnyAntModalVisible() ||
                !live.groupName ||
                isStudentsTableSpinning() ||
                activeSheetNow() !== sheet ||
                !listedSurname(sheet, live.studentName) ||
                pageKey(ctx) !== pageKey(live) ||
                (state.searchGroup && personKey(state.searchGroup) !== personKey(live.groupName))
            )
                return setPanelStatus('Сверьте карточку и группу. Обновите панель.', 'warn');
            applyStudentName(live.studentName);
        });
        on('toggle-done', () => {
            if (!sameQueue()) return setPanelStatus('Обновите панель.', true);
            if (busy() || isAnyAntModalVisible()) return setPanelStatus('Сначала закройте форму UTS.', true);
            const finishEdit = beforeEdit('изменение отметки');
            sheet.done = !sheet.done;
            sheet.autoDone = false;
            sheet.manualUndone = !sheet.done;
            saveQueue(queue);
            finishEdit();
            state.openPickerIdx = -1;
            state.statusText = '';
            recomputeMatches();
            renderPanelBody();
        });
        const resetContext = () => {
            state.openPickerIdx = -1;
            state.rows = [];
            state.filter = 'all';
            state.selectionKey = '';
            recomputeMatches();
            renderPanelBody();
        };
        container.querySelectorAll('[data-ub-lang]').forEach(
            (b) =>
                (b.onclick = () => {
                    state.langOverride = b.dataset.ubLang;
                    resetContext();
                })
        );
        container.querySelector('[data-ub-spec-override]').onchange = (e) => {
            state.specOverride = e.target.value;
            resetContext();
        };
        container.querySelectorAll('[data-ub-filter]').forEach(
            (b) =>
                (b.onclick = () => {
                    state.filter = b.dataset.ubFilter;
                    state.openPickerIdx = -1;
                    renderPanelBody();
                })
        );
        const all = container.querySelector('[data-ub-check-all]');
        all.indeterminate = ready.length > 0 && ready.length < selectable.length;
        all.onchange = () => {
            const finishEdit = beforeEdit('выбор всех тестов');
            for (const r of selectable) r.checked = all.checked;
            if (!saveRowChoices()) return;
            finishEdit();
            renderPanelBody();
        };
        container.querySelectorAll('[data-ub-row-check]').forEach(
            (cb) =>
                (cb.onchange = () => {
                    const r = state.rows[Number(cb.dataset.ubRowCheck)];
                    const finishEdit = beforeEdit('изменение галочки');
                    if (r.test && !r.autoUnchecked) r.checked = cb.checked;
                    if (!saveRowChoices()) return;
                    finishEdit();
                    if (
                        state.filter === 'chosen' &&
                        !cb.checked &&
                        state.openPickerIdx === Number(cb.dataset.ubRowCheck)
                    )
                        state.openPickerIdx = -1;
                    renderPanelBody();
                })
        );
        container.querySelectorAll('[data-ub-open-picker]').forEach(
            (b) =>
                (b.onclick = () => {
                    const idx = Number(b.dataset.ubOpenPicker);
                    state.openPickerIdx = state.openPickerIdx === idx ? -1 : idx;
                    state.pickerQuery = '';
                    state.remember = Boolean(lang) && !loadDict()[state.rows[idx].dictKey]?.pinned;
                    state.pickerUseSpec = useSpecialtyRule(state.rows[idx], spec);
                    renderPanelBody();
                    const search = container.querySelector('[data-ub-picker-search]');
                    search?.focus();
                    search?.closest('.ub-picker-box')?.scrollIntoView({ block: 'nearest' });
                })
        );
        if (state.openPickerIdx >= 0 && container.querySelector('.ub-picker-box')) {
            on('picker-close', () => {
                state.openPickerIdx = -1;
                renderPanelBody();
            });
            container.querySelector('[data-ub-picker-search]').oninput = (e) => {
                state.pickerQuery = e.target.value;
                updatePicker(container, lang, spec);
                container.querySelector('.ub-cand-list').scrollTop = 0;
            };
            const specBox = container.querySelector('[data-ub-picker-spec]');
            specBox.disabled = !state.remember || !spec;
            container.querySelector('[data-ub-remember]').onchange = (e) => {
                state.remember = e.target.checked;
                specBox.disabled = !state.remember || !spec;
            };
            specBox.onchange = () => {
                state.pickerUseSpec = specBox.checked;
            };
            updatePicker(container, lang, spec);
        }
        on('reschedule', () => startRescheduleQueue([...reschedules.values()]));
        on('fill-modal', () => runSelection(ready, cfg, unresolved));
    }

    async function runSelection(ready, cfg, unresolved) {
        if (busy() || !ready.length) return;
        const { startStr, endStr } = resolveWindowStrings(cfg);
        const sheet = activeSheetNow();
        if (
            cfg.autoConfirm &&
            !window.confirm(
                [
                    sheet.studentName + ' · ' + readStudentPageContext(sheet).groupName,
                    startStr + ' — ' + endStr,
                    'Попытки — ' +
                        (cfg.maxAttempts || 'как в форме') +
                        ' · минут — ' +
                        (cfg.timeLimitMinutes || 'как в форме') +
                        ' · вопросов — ' +
                        (cfg.questionCount || 'как в форме'),
                    cfg.resultsVisibility,
                    cfg.requireDevice ? 'Только зарегистрированные компьютеры' : 'Ограничения как в UTS',
                    ...ready.map((r) => r.test.title + ' · ' + r.test.type + ' · ' + r.test.questions),
                    'Без выбора осталось ' +
                        unresolved +
                        '. После проверки возможна автоматическая отправка. Продолжить?',
                ].join('\n')
            )
        )
            return;
        state.isRunning = true;
        state.stop = false;
        state.changed = false;
        state.sent = false;
        renderPanelBody();
        try {
            const report = (msg, completed) => {
                if (completed !== undefined) updateFillProgress(completed, ready.length);
                if (msg) setPanelStatus(msg);
            };
            report('Подготовка формы…', 0);
            const result = await fillModalWithSelected(ready, cfg, report);
            if (result.confirmed) {
                recomputeMatches();
                setPanelStatus('В карточке подтверждено назначений — ' + result.count + '.');
            } else {
                setPanelStatus(
                    (result.limited ? 'История видна частично. ' : '') +
                        'Заполнено ' +
                        result.count +
                        '. Сверьте получателя и тесты, затем нажмите «Назначить» в UTS.',
                    result.limited ? 'warn' : false
                );
                const panel = document.getElementById(PANEL_ID);
                positionBesideForm(panel, findActiveAssignModal());
            }
        } catch (err) {
            setPanelStatus(
                err.message + (findActiveAssignModal() ? ' Проверьте черновик. Перед повтором закройте форму.' : ''),
                true
            );
        } finally {
            state.isRunning = false;
            state.sent = false;
            renderPanelBody();
        }
    }
    function updateFillProgress(completed, total) {
        const progress = document.querySelector('#' + PANEL_ID + ' [data-ub-progress]');
        const bar = progress.querySelector('progress');
        bar.max = total;
        bar.value = completed;
        progress.style.setProperty('--ub-filled', (100 * completed) / total + '%');
    }

    // A single write replaces the entire directory. No logins, phones or worksheet rows are retained.
    const DIRECTORY = 'uts_student_directory_v1';
    let directoryIndex = null;
    const directoryRead = () => gmGet(DIRECTORY, null);
    function parseDirectory(wb) {
        const tables = [];
        for (const [i, n] of wb.SheetNames.entries()) {
            if (wb.Workbook?.Sheets?.[i]?.Hidden) continue;
            const rows = sheetRows(wb.Sheets[n]);
            for (let j = 0; j < Math.min(30, rows.length); j++) {
                const headers = rows[j].map((v) => normText(v).replace(/\s/g, ''));
                const find = (re) => headers.findIndex((h) => re.test(h));
                const name = find(/^(фио|фиостудента|фиополностью|студент|атыжөні)$/);
                const group = find(/^(группа|учебнаягруппа|названиегруппы|топ|тобы)$/);
                if (name < 0 || group < 0) continue;
                if (headers.some((h) => /^(дисциплина|названиетеста|тест)$/.test(h))) break;
                tables.push({ rows, j, name, group, status: find(/^(статус|статусстудента)$/) });
                break;
            }
        }
        insist(tables.length === 1, 'Нужна одна таблица со столбцами «ФИО» и «Группа».');
        const { rows, j, name, group, status } = tables[0];
        const entries = [],
            groups = new Set(),
            seen = new Set();
        let duplicates = 0,
            skipped = 0;
        for (const row of rows.slice(j + 1)) {
            const n = cleanText(row[name]),
                g = cleanText(row[group]);
            if (!n && !g) continue;
            if (status >= 0 && !/^(активный|активен|активна|active|обучается)$/.test(normText(row[status]))) {
                skipped++;
                continue;
            }
            if (!/\p{L}/u.test(n) || !/\p{L}|\d/u.test(g) || n.length > 180 || g.length > 80) {
                skipped++;
                continue;
            }
            const key = personKey(n) + '|' + directoryGroup(g);
            if (seen.has(key)) duplicates++;
            seen.add(key);
            groups.add(directoryGroup(g));
            entries.push([n, g]);
        }
        insist(entries.length, 'Нет студентов с ФИО и группой. Проверьте заголовки и статус.');
        return { entries, groups: groups.size, duplicates, skipped, hasStatus: status >= 0 };
    }
    function directorySave(data) {
        gmSet(DIRECTORY, data);
        directoryIndex = null;
    }
    async function importDirectory(file) {
        if (busy()) return;
        state.importing = true;
        let msg,
            error = false;
        try {
            const old = directoryRead();
            insist(
                file.size && file.size <= 25 * 1024 * 1024 && /\.xlsx?$/i.test(file.name),
                'Выберите Excel до 25 МБ.'
            );
            setPanelStatus('Читаю список студентов…');
            const data = parseDirectory(
                XLSX.read(await file.arrayBuffer(), {
                    type: 'array',
                    cellHTML: false,
                    cellFormula: false,
                    codepage: 65001,
                })
            );
            if (
                old &&
                data.entries.length < old.entries.length &&
                !window.confirm(
                    'В новой базе меньше строк (' +
                        data.entries.length +
                        ' вместо ' +
                        old.entries.length +
                        '). Полностью заменить справочник?'
                )
            ) {
                msg = 'Обновление отменено. Сохранена прежняя база.';
                return;
            }
            insist(
                old?.version === directoryRead()?.version,
                'База уже обновлена в другой вкладке. Повторите импорт.'
            );
            directorySave({
                ...data,
                version: revision(),
                file: file.name,
                updated: new Date().toLocaleString('ru-RU'),
            });
            msg = 'Загружено строк · ' + data.entries.length + ' · групп · ' + data.groups;
        } catch (e) {
            error = true;
            msg = 'База не обновлена. ' + e.message;
        } finally {
            state.importing = false;
            renderPanelBody();
            setPanelStatus(msg, error);
        }
    }
    // Только для ручной выдачи. Проверка получателя и автоподбор остаются строгими.
    function searchFold(value) {
        const chars = {
            a: 'а',
            b: 'в',
            c: 'с',
            e: 'е',
            h: 'н',
            i: 'и',
            k: 'к',
            m: 'м',
            o: 'о',
            p: 'р',
            t: 'т',
            x: 'х',
            y: 'у',
        };
        return foldKazCyr(value).replace(/[abcehikmoptxy]/g, (c) => chars[c]);
    }
    function nearWord(word, token) {
        if (word.length < 5 || Math.abs(word.length - token.length) > 1) return false;
        if (levenshtein(word, token) <= 1) return true;
        if (word.length !== token.length) return false;
        let i = 0;
        while (i < word.length && word[i] === token[i]) i++;
        return word[i] === token[i + 1] && word[i + 1] === token[i] && word.slice(i + 2) === token.slice(i + 2);
    }
    function testSearchTier(item, words, folded) {
        if (words.every((w) => item.hay.includes(w))) return 0;
        const text = (item.foldedHay ??= searchFold(item.hay));
        const missing = folded.filter((w) => !text.includes(w));
        if (!missing.length) return 1;
        if (missing.length !== 1 || missing[0].length < 5) return -1;
        const parts = (item.searchTokens ??= Array.from(new Set(text.split(' '))));
        return parts.some((t) => nearWord(missing[0], t)) ? 2 : -1;
    }
    function directoryFold(value) {
        return searchFold(value).replace(/\s/g, '');
    }
    function directoryData() {
        const db = directoryRead();
        if (!db) return null;
        if (directoryIndex?.version === db.version) return directoryIndex;
        const pairs = new Map();
        const rows = db.entries.map(([name, group]) => {
            const key = personKey(name) + '|' + directoryGroup(group);
            pairs.set(key, (pairs.get(key) || 0) + 1);
            return {
                name,
                group,
                key,
                exactName: personKey(name),
                words: searchFold(name).split(' '),
                g: directoryFold(group),
            };
        });
        directoryIndex = { version: db.version, rows, pairs };
        return directoryIndex;
    }
    function directorySearch(db, name, group = '') {
        if (!db) return [];
        const words = searchFold(name).split(' ').filter(Boolean),
            g = directoryFold(group);
        if (!g && words.join('').length < 2) return [];
        const exact = [],
            approx = [];
        const raw = personKey(name);
        for (const row of db.rows) {
            if (g && !row.g.includes(g)) continue;
            let score = row.exactName === raw ? 100 : 0;
            let typo = false,
                ok = true;
            for (const w of words) {
                if (row.words.includes(w)) score += 6;
                else if (row.words.some((t) => t.startsWith(w))) score += 3;
                else if (row.g.includes(w)) score += 2;
                else if (!typo && w.length >= 5 && row.words.some((t) => nearWord(w, t))) typo = true;
                else {
                    ok = false;
                    break;
                }
            }
            if (ok) (typo ? approx : exact).push({ row, score });
        }
        const matches = exact.length ? exact : approx;
        return matches
            .sort((a, b) => b.score - a.score)
            .slice(0, 12)
            .map(({ row }) => ({ ...row, approx: !exact.length, duplicate: db.pairs.get(row.key) > 1 }));
    }

    function renderBankTab(container) {
        const db = directoryRead();
        const bank = loadBank(),
            meta = loadBankMeta(),
            dict = loadDict();
        const stale = Object.keys(dict).filter((k) => isDictEntryStale(dict[k], bank));
        container.innerHTML = `
          <div class="ub-card">
            <div class="ub-row ub-spread"><strong>${bank.length ? 'Доступно тестов · ' + bank.length : 'Банк не загружен'}</strong>
              ${button('resume', 'К назначению', 'ub-btn-sm')}</div>
            ${meta ? '<div class="ub-muted">' + html(meta.fileName) + ' · Загружен ' + html(meta.updatedAt) + '</div>' : ''}
            ${filePicker('bank', bank.length ? 'Заменить банк из Excel' : 'Загрузить банк тестов', 'Перетащите полную выгрузку из UTS. Словарь сохранится.')}
          </div>
          <div class="ub-card">
            <div class="ub-spread"><strong>База студентов ${db ? '· ' + db.entries.length + ' строк · ' + db.groups + ' групп' : ''}</strong>
            ${db ? button('students-clear', 'Удалить базу', 'ub-btn-sm ub-btn-danger') : ''}</div>
            ${db ? '<div class="ub-muted">' + html(db.file) + ' · ' + html(db.updated) + '<br>Повторы ФИО и группы · ' + db.duplicates + ' · Пропущено строк · ' + db.skipped + (db.hasStatus ? '' : ' · В файле нет статуса') + '</div>' : ''}
            ${filePicker('students', db ? 'Обновить базу из Excel' : 'Загрузить список студентов', 'Перетащите выгрузку студентов UTS. Сохраняются только ФИО и группа.')}
            ${db ? '<input class="ub-input" data-dir-find placeholder="Найти по ФИО и/или группе"><div data-dir-hits></div>' : ''}
          </div>
          <div class="ub-card">
            <div class="ub-row ub-spread"><b>Словарь · ${Object.keys(dict).length}</b>
              <div class="ub-row">${button('dict-export', 'Экспорт JSON', 'ub-btn-sm')}${button('dict-import', 'Импорт JSON', 'ub-btn-sm')}
              <input type="file" accept=".json" data-ub-dict-file hidden></div></div>
            <input class="ub-input" type="search" aria-label="Поиск в словаре" placeholder="Поиск по предмету или тесту" data-ub-dict-search value="${html(state.dictSearch)}">
            <div data-ub-dict-list></div>
            <div class="ub-row">${stale.length ? button('dict-clear-stale', 'Убрать устаревшие · ' + stale.length, 'ub-btn-sm ub-btn-danger') : ''}
              ${button('dict-clear', 'Очистить словарь', 'ub-btn-sm ub-btn-ghost', !Object.keys(dict).length)}</div>
          </div>`;
        bindFile(container, 'bank', handleBankFile);
        bindFile(container, 'students', importDirectory);
        if (db) {
            const input = container.querySelector('[data-dir-find]');
            input.oninput = () => {
                const q = input.value.trim(),
                    index = directoryData();
                const rows = directorySearch(index, q, '');

                container.querySelector('[data-dir-hits]').innerHTML =
                    rows
                        .map(
                            (r) =>
                                '<div>' +
                                (r.approx ? 'Похожее ФИО · ' : '') +
                                html(r.name) +
                                ' · ' +
                                html(r.group) +
                                (r.duplicate ? ' · дубль' : '') +
                                '</div>'
                        )
                        .join('') || (q.length > 1 ? 'Нет совпадений' : '');
            };
            container.querySelector('[data-ub-students-clear]').onclick = () => {
                if (
                    !busy() &&
                    db.version === directoryRead()?.version &&
                    window.confirm('Удалить локальную базу студентов? Банк тестов и словарь сохранятся.')
                ) {
                    directorySave(null);
                    renderPanelBody();
                    setPanelStatus('База студентов удалена.');
                }
            };
        }
        const get = (key) => container.querySelector('[data-ub-' + key + ']');
        get('resume').onclick = () => switchTab('assign');
        const update = () => {
            const q = normText(state.dictSearch);
            const keys = Object.keys(dict)
                .filter((k) => normText([k, dict[k].title].join(' ')).includes(q))
                .sort((a, b) => Number(stale.includes(b)) - Number(stale.includes(a)));
            get('dict-list').innerHTML =
                keys
                    .map((k) => {
                        const v = dict[k],
                            [, lang, code] = k.split('||');
                        const label = { RU: 'РО', KK: 'КО', ANY: 'Все отделения' }[lang];
                        return `<div class="ub-cand-item"><div>
                    <strong>${html(v.originalSubject)}</strong> · ${html(label)} · ${html(code || 'Все специальности')}
                        <div>${html(v.title)} · ${html(v.type)} · ${v.questions} вопр.${v.equivalents ? ' · Любой из ' + v.equivalents : ''}</div>
                    ${stale.includes(k) ? '<span class="ub-badge ub-badge-yellow">Проверьте по новому банку</span>' : ''}
                    <div class="ub-muted">${v.pinned ? 'Закреплено · ' : ''}Ручных сохранений текущего варианта · ${v.choices} · Замен · ${v.changes}${Number.isFinite(Date.parse(v.savedAt)) ? ' · ' + html(new Date(v.savedAt).toLocaleString('ru-RU')) : ''}</div>
                    ${v.previous.length ? '<details><summary>Что выбирали раньше</summary>' + v.previous.map((x) => '<div>' + html(x) + '</div>').join('') + '</details>' : ''}
                </div><div class="ub-row">${button('dict-pin="' + html(k) + '"', v.pinned ? 'Открепить' : 'Закрепить', 'ub-btn-sm')}${button('dict-del="' + html(k) + '"', 'Удалить', 'ub-btn-sm', v.pinned)}</div></div>`;
                    })
                    .join('') ||
                '<div class="ub-muted">' +
                    (q
                        ? 'Совпадений нет.'
                        : 'Выбор через «Выбрать» и «Заменить» сохраняется здесь. Для разового выбора снимите галочку в списке вариантов.') +
                    '</div>';
            get('dict-list')
                .querySelectorAll('[data-ub-dict-pin]')
                .forEach(
                    (b) =>
                        (b.onclick = () => {
                            const k = b.dataset.ubDictPin;
                            if (commit({ ...dict, [k]: { ...dict[k], pinned: !dict[k].pinned } }))
                                setPanelStatus(
                                    dict[k].pinned
                                        ? 'Запись откреплена.'
                                        : 'Закреплено. Случайная замена, очистка и импорт не затронут эту запись.'
                                );
                        })
                );
            get('dict-list')
                .querySelectorAll('[data-ub-dict-del]')
                .forEach((b) => (b.onclick = () => remove([b.dataset.ubDictDel])));
        };
        const commit = (next) => {
            if (JSON.stringify(dict) !== JSON.stringify(cleanDictionary(gmGet(KEY_DICT, {}))))
                return setPanelStatus('Словарь изменился в другой вкладке. Откройте панель заново.', true);
            const finishEdit = beforeEdit('изменение словаря');
            saveDict(next);
            finishEdit();
            recomputeMatches();
            renderPanelBody();
            return true;
        };
        const remove = (keys) => {
            keys = keys.filter((k) => !dict[k].pinned);
            if (!keys.length) return setPanelStatus('Сначала открепите записи, которые хотите удалить.', 'warn');
            if (!window.confirm('Удалить правил из словаря — ' + keys.length + '?')) return;
            const next = { ...dict };
            for (const k of keys) delete next[k];
            if (commit(next)) setPanelStatus('Удалено правил — ' + keys.length + '.');
        };
        get('dict-search').oninput = (e) => {
            state.dictSearch = e.target.value;
            update();
        };
        update();
        get('dict-clear').onclick = () => remove(Object.keys(dict));
        if (get('dict-clear-stale')) get('dict-clear-stale').onclick = () => remove(stale);
        get('dict-export').onclick = () => {
            const url = URL.createObjectURL(new Blob([JSON.stringify(dict, null, 2)], { type: 'application/json' }));
            const a = document.createElement('a');
            a.href = url;
            a.download = 'uts-dictionary-' + getTodayIsoDate() + '.json';
            a.click();
            setTimeout(() => URL.revokeObjectURL(url), 1000);
        };
        get('dict-import').onclick = () => get('dict-file').click();
        get('dict-file').onchange = async (e) => {
            const file = e.target.files[0];
            e.target.value = '';
            if (!file) return;
            try {
                insist(file.size <= 5000000, 'Слишком большой словарь.');
                const raw = JSON.parse(await file.text());
                const clean = cleanDictionary(raw);
                for (const k of Object.keys(clean)) if (dict[k]?.pinned) delete clean[k];
                const keys = Object.keys(clean);
                insist(keys.length, 'Нет подходящих записей для импорта. Закреплённые записи защищены.');
                const count = keys.filter((k) => dict[k]).length;
                if (count && !window.confirm('Заменить существующих правил — ' + count + '?')) return;
                if (commit({ ...dict, ...clean }))
                    setPanelStatus(
                        'Добавлено или обновлено ' +
                            keys.length +
                            '. Пропущено ' +
                            (Object.keys(raw).length - keys.length) +
                            '.'
                    );
            } catch (error) {
                setPanelStatus('Проверьте JSON. ' + error.message, true);
            }
        };
    }
    function renderSettingsTab(container) {
        const cfg = loadCfg();
        const field = (key, type, value, attr = '') =>
            `<input class="ub-input" data-ub-cfg="${key}" type="${type}" value="${html(value)}" ${attr}>`;
        const check = (key, label) =>
            `<label><input type="checkbox" data-ub-cfg="${key}" ${cfg[key] ? 'checked' : ''}> ${label}</label>`;
        container.innerHTML = `
          <div class="ub-card">
            <strong>Параметры тестов</strong>
            <label>Добавить к названию ${field('titleSuffix', 'text', cfg.titleSuffix)}</label>
            <div class="ub-row ub-spread">${check('useToday', 'Каждый раз подставлять сегодняшнюю дату')}</div>
            <div class="ub-setting-grid">
            ${[
                ['start', 'Начало'],
                ['end', 'Крайний срок'],
            ]
                .map(
                    ([k, l]) => `<div><b>${l}</b>
                <div class="ub-row">${field(k + 'Date', 'date', cfg[k + 'Date'] || getTodayIsoDate(), 'aria-label="' + l + ' — дата"')}
                    ${field(k + 'Time', 'time', cfg[k + 'Time'], 'aria-label="' + l + ' — время"')}</div></div>`
                )
                .join('')}
            </div>
            <div class="ub-setting-grid">${LIMITS.map(([key, label, min, max]) => `<label>${label} ${field(key, 'number', cfg[key], `min="${min}" max="${max}" step="1"`)}</label>`).join('')}</div>
            <div class="ub-muted">Пустое числовое поле сохраняет значение UTS. Ноль попыток означает отсутствие лимита.</div>
            <label>После сдачи студент увидит
              <select class="ub-select" data-ub-cfg="resultsVisibility">${RESULTS_VISIBILITY_OPTIONS.map((v) => `<option ${v === cfg.resultsVisibility ? 'selected' : ''}>${html(v)}</option>`).join('')}</select>
            </label>
          </div>
          <div class="ub-card"><strong>Как работать с UTS</strong>
            ${check('personalOnly', 'Учитывать только личные назначения')}
            <div class="ub-muted">Общие, открытые и групповые тесты не влияют на галочки, предупреждения и готовность листа.</div>
            ${check('autoFindStudent', 'Искать студента при загрузке файла и смене листа')}
            ${check('requireDevice', 'Включать «Только зарегистрированные компьютеры»')}
            <div class="ub-muted">Только для новых назначений. В «Переносе времени» есть отдельная галочка.</div>
            <div class="ub-danger-row">${check('autoConfirm', 'Автоматически нажимать «Назначить» и «Сохранить»')}
              <div class="ub-muted">Для вкладки «Назначение». На вкладке «Перенос времени» автосохранение включается отдельно.</div></div>
          </div>
          <div class="ub-card"><strong>Подбор тестов</strong>
            <div class="ub-muted">Каждый ручной выбор добавляет 3 балла для этого предмета, отделения и специальности. Максимум — 15 баллов. Правила словаря имеют приоритет.</div>
            <div>${button('clear-frequency', 'Сбросить статистику выбора', 'ub-btn-sm')}</div>
          </div>
          <div class="ub-actions ub-row ub-spread">${button('cfg-reset', 'По умолчанию')}${button('cfg-save', 'Сохранить настройки', 'ub-btn-primary')}</div>`;
        container.querySelector('[data-ub-clear-frequency]').onclick = () => {
            if (!window.confirm('Сбросить частоту ручных выборов? Словарь и очередь сохранятся.')) return;
            gmSet(KEY_FREQUENCY, {});
            frequencyCache = {};
            matchMemo.map.clear();
            setPanelStatus('Статистика выбора сброшена.');
        };
        const get = (k) => container.querySelector('[data-ub-cfg="' + k + '"]');
        const toggle = () => {
            for (const k of ['startDate', 'endDate']) {
                const el = get(k);
                el.disabled = get('useToday').checked;
                el.value = el.disabled ? getTodayIsoDate() : el.dataset.manual || cfg[k] || getTodayIsoDate();
                el.onchange = () => {
                    el.dataset.manual = el.value;
                };
            }
        };
        get('useToday').onchange = toggle;
        toggle();
        container.querySelector('[data-ub-cfg-save]').onclick = () => {
            const next = { ...loadCfg() };
            for (const input of container.querySelectorAll('[data-ub-cfg]')) {
                if (!input.disabled && !input.checkValidity()) return input.reportValidity();
                next[input.dataset.ubCfg] = input.type === 'checkbox' ? input.checked : input.value.trim();
            }
            const issue = validateWindowCfg(next);
            if (issue) return setPanelStatus(issue, true);
            if (
                next.autoConfirm &&
                !cfg.autoConfirm &&
                !window.confirm(
                    'Включить отправку после проверки полей? Скрипт сможет сам назначать тесты и сохранять перенос дат.'
                )
            )
                return;
            saveCfg(next);
            recomputeMatches();
            renderPanelBody();
            setPanelStatus('Настройки сохранены.');
        };
        container.querySelector('[data-ub-cfg-reset]').onclick = () => {
            if (!window.confirm('Восстановить параметры по умолчанию?')) return;
            saveCfg({ ...DEFAULT_CFG });
            const p = document.getElementById(PANEL_ID);
            for (const key of ['left', 'top', 'right', 'bottom']) p.style[key] = '';
            renderPanelBody();
            setPanelStatus('Параметры восстановлены.');
        };
    }

    // -------------------- Импорт из Excel --------------------

    function chooseTranscriptStudent(fileName, sheet) {
        return new Promise((resolve) => {
            const dialog = document.createElement('dialog');
            dialog.setAttribute('aria-label', 'Выбор студента');
            dialog.style.cssText =
                'margin:auto;padding:22px;width:min(440px,90vw);max-height:80vh;overflow:auto;border:1px solid #bed2fa;border-radius:14px;background:white;color:#163359;box-shadow:0 12px 60px #10234a44;font:14px/1.5 system-ui;overflow-wrap:anywhere';
            dialog.innerHTML =
                '<strong style="font-size:17px">Чьи дисциплины на листе?</strong>' +
                '<p>' +
                escapeHtml(fileName) +
                ' · ' +
                escapeHtml(sheet.sheetName) +
                '</p>' +
                '<p>В шапке несколько ФИО. Excel может скрывать строки после переноса. Выберите одного студента для всех дисциплин листа.</p>';
            let selected = null;
            for (const name of [...sheet.studentNames, null]) {
                const button = document.createElement('button');
                button.type = 'button';
                button.textContent = name ?? 'Отменить импорт';
                button.style.cssText =
                    'display:block;width:100%;padding:10px 12px;margin-top:9px;border-radius:8px;border:1px solid #bfd4fa;color:#174cba;cursor:pointer;font:inherit;text-align:left;overflow-wrap:anywhere;background:' +
                    (name ? '#eff5ff' : 'white');
                button.onclick = () => {
                    selected = name;
                    dialog.close();
                };
                dialog.appendChild(button);
            }
            dialog.onclose = () => {
                dialog.remove();
                resolve(selected);
            };
            document.body.appendChild(dialog);
            dialog.showModal();
            dialog.lastElementChild.focus();
        });
    }

    async function importFile(file, bankMode) {
        if (busy()) return;
        state.importing = true;
        let search = null,
            msg = '',
            level = false;
        try {
            insist(typeof XLSX !== 'undefined', 'Не загрузилась библиотека SheetJS. Проверьте установку скрипта.');
            insist(
                file.size &&
                    file.size <= 25 * 1024 * 1024 &&
                    (bankMode ? /\.xlsx?$/i : /\.(?:xlsx?|csv)$/i).test(file.name),
                'Нужен непустой файл Excel до 25 МБ.'
            );
            insist(!isAnyAntModalVisible(), 'Сначала закройте окно UTS.');
            const old = loadQueue().revision;
            const bankRev = bankVersion(loadBankMeta());
            setPanelStatus('Читаю файл…');
            const buf = await file.arrayBuffer();
            const wb = XLSX.read(buf, { type: 'array', cellHTML: false, cellFormula: false, codepage: 65001 });
            insist(
                old === gmGet(KEY_QUEUE, null)?.revision && bankRev === bankVersion(gmGet(KEY_BANK_META, null)),
                'Данные изменились в другой вкладке. Обновите панель.'
            );
            if (bankMode) {
                const items = parseTestBankWorkbook(wb);
                insist(items.length, 'Нет допустимых готовых тестов. Банк сохранён без изменений.');
                const prev = loadBank().length;
                const partial = items.length < 50 || items.length < prev * 0.8;
                if (
                    partial &&
                    !window.confirm(
                        `В файле ${items.length} тестов, сейчас в банке ${prev}. Возможно, выгружена одна страница. Использовать этот файл?`
                    )
                ) {
                    msg = 'Загрузка отменена. Прежний банк сохранён.';
                    return;
                }
                const now = new Date();
                saveBank(items, {
                    fileName: file.name,
                    partial,
                    updatedAt: `${isoToRuDate(getTodayIsoDate())} ${pad2(now.getHours())}:${pad2(now.getMinutes())}`,
                });
                const stale = getCachedStaleDictCount(items, loadDict());
                msg = `Банк обновлён. Допущено ${items.length} тестов.${stale ? ' Проверьте правил словаря — ' + stale + '.' : ''}`;
                level = partial || stale ? 'warn' : false;
                if (!loadQueue().sheets.length) state.activeTab = 'assign';
            } else {
                const sheets = parseTranscriptWorkbook(wb, true);
                insist(sheets.length, 'Нет таблицы дисциплин. Проверьте заголовки и тип файла.');
                for (const sheet of sheets) {
                    if (sheet.studentNames.length < 2) continue;
                    const name = await chooseTranscriptStudent(file.name, sheet);
                    if (!name) {
                        msg = 'Импорт отменён. Прежняя очередь сохранена.';
                        return;
                    }
                    sheet.studentName = name;
                    sheet.studentNames = [name];
                }
                insist(
                    old === gmGet(KEY_QUEUE, null)?.revision && bankRev === bankVersion(gmGet(KEY_BANK_META, null)),
                    'Данные изменились в другой вкладке. Обновите панель.'
                );
                clearRescheduleQueue();
                gmSet(KEY_PENDING_SEARCH, null);
                saveQueue({ fileName: file.name, activeIndex: 0, sheets, skipped: sheets.skipped });
                state.activeTab = 'assign';
                resetSelection();
                msg = `Прочитано листов — ${sheets.length}. На первом листе ${sheets[0].subjects.length} дисциплин.`;
                if (sheets.skipped.length) level = 'warn';
                if (loadCfg().autoFindStudent && loadBank().length) search = sheets[0];
            }
            recomputeMatches();
        } catch (err) {
            msg = 'Импорт не завершён. ' + err.message;
            level = true;
        } finally {
            state.importing = false;
            renderPanelBody();
            setPanelStatus(msg, level);
        }
        if (search) await findAndOpenStudent(search, { isAuto: true });
    }

    function handleBankFile(file) {
        return importFile(file, true);
    }
    function handleTranscriptFile(file) {
        return importFile(file, false);
    }
    function switchTab(tab) {
        if (busy()) return;
        state.activeTab = tab;
        state.statusText = '';
        state.openPickerIdx = -1;
        if (tab === 'assign') recomputeMatches();
        renderPanelBody();
        document.querySelector('#' + PANEL_ID + ' .ub-content').scrollTop = 0;
    }

    function showLauncher() {
        const button = document.getElementById(FAB_ID);
        const panel = document.getElementById(PANEL_ID);
        if (button) button.hidden = panel?.style.display === 'flex' || isAnyAntModalVisible();
    }

    function ensureFloatingUI() {
        if (document.getElementById(PANEL_ID)) return;
        injectStyles();
        const fab = document.createElement('button');
        fab.id = FAB_ID;
        fab.type = 'button';
        fab.innerHTML =
            '<svg aria-hidden="true" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M10 9v12"/></svg>Тесты из Excel';
        fab.onclick = openPanel;
        document.body.appendChild(fab);
        const panel = document.createElement('section');
        panel.id = PANEL_ID;
        panel.setAttribute('aria-label', 'Назначение тестов из Excel');
        panel.innerHTML = `
          <input type="file" accept=".xlsx,.xls,.csv" hidden data-ub-replace-input>
          <div class="ub-header" data-ub-drag title="Перетащите панель за заголовок">
            <div class="ub-header-title-wrap"><span class="ub-brand"><svg aria-hidden="true" viewBox="0 0 20 20"><rect x="2" y="2" width="16" height="16" rx="2"/><path d="M2 7h16M7 7v11M10 12l2 2 4-4"/></svg>Тесты из Excel</span><button type="button" class="ub-current" title="К началу списка"></button><span class="ub-header-meta" data-ub-header-meta></span></div>
            <div class="ub-header-actions">
              <button type="button" class="ub-btn ub-btn-sm ub-btn-danger" data-ub-stop hidden>Остановить</button>
              <button type="button" class="ub-icon-btn" data-ub-collapse aria-label="Свернуть" title="Свернуть">−</button>
              <button type="button" class="ub-icon-btn" data-ub-close aria-label="Закрыть" title="Закрыть">×</button>
            </div>
          </div>
          <div class="ub-tabs">
            <button type="button" class="ub-tab" data-ub-tab="assign">Назначение</button>
            <button type="button" class="ub-tab" data-ub-tab="move">Перенос времени</button>

                <button type="button" class="ub-tab" data-ub-tab="bank">Банк и словарь<span class="ub-tab-badge" data-ub-bank-badge></span></button>
            <button type="button" class="ub-tab" data-ub-tab="settings">Настройки</button>
          </div>
          <div class="ub-content" data-ub-content></div>
          <div class="ub-progress" data-ub-progress hidden><span role="status" aria-live="polite"></span><progress aria-label="Заполнение тестов" value="0" max="1"></progress><div class="ub-track" aria-hidden="true"><i></i></div></div>
          <div class="ub-status-bar" data-ub-status role="status" aria-live="polite"></div>`;

        document.body.appendChild(panel);
        panel.querySelector('.ub-current').onclick = () => {
            panel.querySelector('[data-ub-content]').scrollTop = 0;
            updateScrolledName(panel);
        };
        panel
            .querySelector('[data-ub-content]')
            .addEventListener('scroll', () => updateScrolledName(panel), { passive: true });
        const replaceInput = panel.querySelector('[data-ub-replace-input]');
        replaceInput.onchange = () => {
            const file = replaceInput.files[0];
            replaceInput.value = '';
            if (file && !busy()) handleTranscriptFile(file);
        };
        stopPanelPropagation(panel);
        makeDraggable(panel, panel.querySelector('[data-ub-drag]'));
        document.addEventListener(
            'keydown',
            (e) => {
                if (
                    !undoEntry ||
                    panel.style.display !== 'flex' ||
                    busy() ||
                    isAnyAntModalVisible() ||
                    e.repeat ||
                    e.shiftKey ||
                    e.altKey ||
                    !(e.ctrlKey || e.metaKey) ||
                    e.code !== 'KeyZ' ||
                    e.target.closest?.('input:not([type=checkbox]),textarea,select,[contenteditable]')
                )
                    return;
                if (!panel.contains(e.target) && e.target !== document.body) return;
                e.preventDefault();
                e.stopPropagation();
                undoEdit();
            },
            true
        );
        panel.querySelector('[data-ub-stop]').onclick = () => {
            if (state.sent) return setPanelStatus('Запрос уже отправлен. Проверяю карточку…', 'warn');
            state.stop = true;
            setPanelStatus('Останавливаю…', 'warn');
        };
        const toggle = () => {
            if (panel._ubBeforeForm) {
                panel._ubBeforeForm.manual = true;
                panel.classList.remove('ub-edge', 'ub-side-small');
                panel.style.width = '';
            }
            setPanelCollapsed(panel, !panel.classList.contains('ub-collapsed'), false);
            fitPanel(panel);
        };
        panel.querySelector('[data-ub-collapse]').onclick = toggle;
        panel.querySelector('[data-ub-drag]').ondblclick = (e) => {
            if (!e.target.closest('button')) toggle();
        };
        const close = () => {
            if (busy()) return;
            panel._ubStopDrag?.();
            positionBesideForm(panel, null);
            panel.style.display = 'none';
            showLauncher();
            if (!fab.hidden) fab.focus();
        };
        panel.querySelector('[data-ub-close]').onclick = close;
        panel.addEventListener('keydown', (e) => {
            if (e.key !== 'Escape') return;
            if (state.openPickerIdx >= 0) {
                state.openPickerIdx = -1;
                renderPanelBody();
            } else close();
        });
        panel.querySelectorAll('[data-ub-tab]').forEach((btn) => (btn.onclick = () => switchTab(btn.dataset.ubTab)));
        window.addEventListener('resize', () => {
            if (panel._ubBeforeForm) positionBesideForm(panel, findActiveAssignModal() || findActiveDateEditModal());
            fitPanel(panel);
        });
        showLauncher();
    }

    function openPanel() {
        ensureFloatingUI();
        const p = document.getElementById(PANEL_ID);
        if (!busy()) {
            if (lastUrl !== location.href) resetSelection();
            lastUrl = location.href;
            syncStorageFromGM();
            if (state.activeTab !== 'move') recomputeMatches();
        }
        p.style.display = 'flex';
        setPanelCollapsed(p, false, false);
        applySavedPanelPosition(p);
        renderPanelBody();
        positionBesideForm(p, findActiveAssignModal() || findActiveDateEditModal());
        showLauncher();
    }

    let lastUrl = location.href;
    function watchRouteChanges() {
        let oldModal = false,
            oldData = '',
            changedAt = 0;
        setInterval(() => {
            const p = document.getElementById(PANEL_ID);
            if (!p) return;
            const modal = isAnyAntModalVisible();
            if (modal !== oldModal) showLauncher();
            const closed = oldModal && !modal;
            oldModal = modal;
            if ((closed || !isStudentPath()) && !state.scanning && !state.sent) forgetHistory();
            if (p.style.display === 'flex')
                positionBesideForm(p, modal ? findActiveAssignModal() || findActiveDateEditModal() : null);
            if (p.style.display !== 'flex' || busy()) return;
            if (isCurrentPageMatchingRescheduleItem(loadRescheduleQueue())) return;
            const changed =
                lastUrl !== location.href && (!isStudentPath() || new URL(lastUrl).pathname !== location.pathname);
            lastUrl = location.href;
            if (changed) {
                moveReport = null;
                moveDraft = null;
                forgetHistory();
                state.openPickerIdx = -1;
                state.statusText = '';
                state.langOverride = state.specOverride = 'AUTO';
                state.searchGroup = '';
                state.selectionKey = '';
            }
            if (closed && state.statusText.includes('нажмите «Назначить»'))
                setPanelStatus('Форма закрыта. Сверьте статусы в карточке UTS.');
            if (state.activeTab === 'move') {
                if (!modal) watchMoves(changed || closed);
                return;
            }
            if (state.activeTab !== 'assign' || state.openPickerIdx >= 0 || !activeSheetNow()) return;
            const ctx = readStudentPageContext(activeSheetNow());
            const page = isSheetOpenOnPage(activeSheetNow(), ctx) ? historyPage() : null;
            if (historyOwner && historyOwner !== historyKey(ctx)) forgetHistory();
            if (
                !modal &&
                page?.paged &&
                !page.unknown &&
                !historyFailure &&
                !isStudentsTableSpinning() &&
                !historyFiltered() &&
                !cachedHistory(ctx, page) &&
                ctx.groupName &&
                sameQueue()
            ) {
                scanHistory();
                return;
            }
            if (!modal && page && !page.paged && !isStudentsTableSpinning() && (historyCache || historyFailure))
                forgetHistory();
            const signature = JSON.stringify([
                page?.number,
                page?.total,
                page?.unknown,
                page ? historyFiltered() : false,
                pageKey(ctx),
                isStudentsTableSpinning(),
                getTodayIsoDate(),
                validateWindowCfg(loadCfg(), true),
                isStudentPath()
                    ? Array.from(document.querySelectorAll('.ant-table tbody tr[data-row-key]'), (r) => r.textContent)
                    : [],
            ]);
            if (signature !== oldData || closed || changed) {
                oldData = signature;
                if (!changedAt) changedAt = Date.now();
            }
            if (changedAt && Date.now() - changedAt > 260) {
                changedAt = 0;
                recomputeMatches();
                renderPanelBody();
            }
        }, 500);
    }

    function directoryGroup(value) {
        return personKey(value)
            .replace(/\s*-\s*/g, '-')
            .replace(/^(\p{L}+)\s+(\d+)/u, '$1-$2');
    }
    function drawStudents(container, rows, select) {
        for (const row of rows) {
            const b = document.createElement('button');
            b.type = 'button';
            b.className = 'ub-btn ub-btn-sm';
            b.style.cssText =
                'white-space:normal;height:auto;min-height:30px;text-align:left;justify-content:flex-start';
            b.textContent =
                (row.approx ? 'Похожее ФИО · ' : '') +
                row.name +
                ' · ' +
                row.group +
                (row.duplicate ? ' · дубль' : '');
            b.disabled = !!row.duplicate;
            b.onclick = () => {
                if (!busy()) select(row);
            };
            container.append(b);
        }
    }
    // Удаление устаревших настроек 2.13. Восстанавливаем отложенный Excel и привязки групп.
    function migrate214() {
        if (gmGet('uts_migrated_214', false)) return;
        let q = gmGet(KEY_QUEUE, null);
        const restore = q?.telegram;
        if (restore) q = gmGet('uts_photo_excel_v1', null);
        let changed = !!restore;
        for (const sheet of q?.sheets || []) {
            if (sheet.photoGroup) {
                sheet.directoryGroup = sheet.photoGroup;
                delete sheet.photoGroup;
                changed = true;
            }
        }
        if (changed) saveQueue(q || { fileName: '', sheets: [], activeIndex: 0 });
        for (const key of ['uts_photo_v1', 'uts_photo_excel_v1', 'uts_reading_dictionary_v1'])
            if (gmGet(key, null) != null) gmSet(key, null);
        try {
            window.caches?.delete('uts-paper-v1').catch(() => {});
        } catch {}
        gmSet('uts_migrated_214', true);
    }
    function init() {
        migrate214();
        if (document.getElementById(PANEL_ID)) return;
        ensureFloatingUI();
        if (typeof GM_registerMenuCommand === 'function') GM_registerMenuCommand('Тесты из Excel', openPanel);
        watchRouteChanges();
        const job = loadRescheduleQueue();
        if (job && currentJob(job)) {
            if (job.move) state.activeTab = 'move';
            setTimeout(() => {
                openPanel();
                if (!currentJob(job)) return;
                if (job.inProgress)
                    return setPanelStatus(
                        'Этот шаг уже открывался. Проверьте результат и нажмите «Проверить снова».',
                        'warn'
                    );
                processRescheduleOnCurrentPage();
            }, 400);
            return;
        }
        const pending = gmGet(KEY_PENDING_SEARCH, null);
        if (!pending) return;
        gmSet(KEY_PENDING_SEARCH, null);
        if (Date.now() - pending.ts > 60000) return;
        setTimeout(() => {
            if (pending.expectedName && pending.revision === loadQueue().revision)
                state.searchGroup = pending.expectedGroup;
            if (pending.move) {
                if (location.pathname !== pending.studentUrl) return;
                state.activeTab = 'move';
                moveReport = { url: pending.studentUrl, text: pending.statusMessage };
            }
            openPanel();
            if (pending.expectedName) {
                if (pending.revision !== loadQueue().revision) return;
                until(() => {
                    const ctx = readStudentPageContext(activeSheetNow());
                    return ctx.studentName && ctx.groupName && !isStudentsTableSpinning() ? ctx : null;
                }, 'Карточка не загрузилась. Проверьте ФИО.')
                    .then((ctx) => {
                        if (
                            !samePerson(ctx.studentName, pending.expectedName) ||
                            (pending.expectedGroup && personKey(ctx.groupName) !== personKey(pending.expectedGroup))
                        )
                            throw Error('Карточка отличается от результата поиска. Сверьте ФИО и группу.');
                        recomputeMatches();
                        renderPanelBody();
                        setPanelStatus('Открыта карточка · ' + ctx.studentName);
                    })
                    .catch((err) => setPanelStatus(err.message, true));
            } else if (pending.reopenOnly) {
                if (!pending.move) setPanelStatus(pending.statusMessage || '');
            } else if (
                pending.revision === loadQueue().revision &&
                /^\/home\/tests\/assignments\/?$/.test(location.pathname)
            )
                executeStudentSearchOnPage(activeSheetNow());
        }, 450);
    }

    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', init, { once: true });
    } else {
        init();
    }
})();
