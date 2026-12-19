// ===== 出題順序核心(無 DOM,瀏覽器與 node 測試共用) =====
// 子題題號格式「主號-子號」(如 19-2):同組子題一律相鄰、依子號遞增出題
(function (root) {
    function parseSub(qNum) {
        const m = String(qNum ?? '').trim().match(/^(\d+)-(\d+)$/);
        return m ? { main: m[1], sub: parseInt(m[2], 10) } : null;
    }

    // 把題目切成「組」:子題依主號歸組,其餘每題自成一組;組的位置取第一次出現處
    function groupQuestions(questions) {
        const groups = [];
        const byMain = new Map();
        questions.forEach(q => {
            const p = parseSub(q.qNum);
            if (!p) {
                groups.push([q]);
                return;
            }
            if (!byMain.has(p.main)) {
                const g = [];
                byMain.set(p.main, g);
                groups.push(g);
            }
            byMain.get(p.main).push(q);
        });
        byMain.forEach(g => g.sort((a, b) => parseSub(a.qNum).sub - parseSub(b.qNum).sub));
        return groups;
    }

    function shuffle(arr, rng) {
        for (let i = arr.length - 1; i > 0; i--) {
            const j = Math.floor(rng() * (i + 1));
            [arr[i], arr[j]] = [arr[j], arr[i]];
        }
        return arr;
    }

    // mode: 'random' 只打亂組的順序;'sequential' 保留組的原位置
    function orderQuestions(questions, mode, rng = Math.random) {
        const groups = groupQuestions(questions);
        if (mode === 'random') shuffle(groups, rng);
        return groups.flat();
    }

    // 同組中排在 index 之前的子題(出題順序已保證同組相鄰)
    function previousSubquestions(list, index) {
        const cur = parseSub(list[index] && list[index].qNum);
        if (!cur) return [];
        const prev = [];
        for (let i = index - 1; i >= 0; i--) {
            const p = parseSub(list[i].qNum);
            if (!p || p.main !== cur.main) break;
            prev.unshift(list[i]);
        }
        return prev;
    }

    // 錯題含子題時帶入整組(第一個子題常含閱讀文章);一般題只帶自己
    function withWholeGroups(wrong, pool) {
        const mains = new Set(wrong.map(q => parseSub(q.qNum)).filter(Boolean).map(p => p.main));
        const picked = new Set(wrong);
        pool.forEach(q => {
            const p = parseSub(q.qNum);
            if (p && mains.has(p.main)) picked.add(q);
        });
        return pool.filter(q => picked.has(q));
    }

    // 題號欄只允許「純數字」或「數字-數字」;日期(cellDates 讀成 Date)、全形、文字、空白都不合法
    // rows: sheet_to_json 的二維陣列;回傳 [{ row: Excel 列號(1 起算), value }]
    function findInvalidQNums(rows, numCol, startIdx) {
        const bad = [];
        for (let i = startIdx; i < rows.length; i++) {
            const row = rows[i];
            if (!row || row.every(c => c === undefined || c === null || String(c).trim() === '')) continue;
            const cell = row[numCol];
            const value = cell instanceof Date ? cell.toLocaleDateString() : String(cell ?? '').trim();
            if (cell instanceof Date || !/^\d+(-\d+)?$/.test(value)) bad.push({ row: i + 1, value });
        }
        return bad;
    }

    // ===== xlsx 表頭與列(匯出錯題、範例檔共用) =====
    const OPTION_KEYS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'];
    const SHEET_HEADER = ['題號', '題目', ...OPTION_KEYS.map(k => '選項' + k), '正確答案', '題型', '解釋'];

    function toSheetRows(questions) {
        return [SHEET_HEADER].concat(questions.map((q, i) => [
            q.qNum || String(i + 1),
            q.question,
            ...OPTION_KEYS.map(k => q.options[k] ?? null),
            q.answerKeys.join(','),
            q.type,
            q.explanation || ''
        ]));
    }

    // 範例檔內容:中性的合成題目,涵蓋四種題型與一組閱讀子題
    const SAMPLE_QUESTIONS = [
        { qNum: '1', type: 'single', question: '(單選)下列何者是水果?',
          options: { A: '蘋果', B: '鉛筆', C: '桌子', D: '雨傘' }, answerKeys: ['A'],
          explanation: '單選題:正確答案填一個字母。' },
        { qNum: '2', type: 'multi', question: '(多選)下列哪些是偶數?',
          options: { A: '2', B: '3', C: '4', D: '5' }, answerKeys: ['A', 'C'],
          explanation: '多選題:答案用逗號分隔,順序不拘。' },
        { qNum: '3', type: 'tf', question: '(是非)一週有七天。',
          options: { A: '是', B: '否' }, answerKeys: ['A'],
          explanation: '是非題:選項A/選項B 填是/否,選項不會被打亂。' },
        { qNum: '4', type: 'order', question: '(排序)請依時間先後排列一天的三餐:',
          options: { A: '午餐', B: '早餐', C: '晚餐' }, answerKeys: ['B', 'A', 'C'],
          explanation: '排序題:答案依正確順序填寫字母。' },
        { qNum: '5-1', type: 'single',
          question: '【閱讀文章】小明每天早上七點起床,先去公園慢跑三十分鐘,回家後吃早餐再出門上學。\n\n(子題 5-1)小明起床後先做什麼?',
          options: { A: '吃早餐', B: '慢跑', C: '上學' }, answerKeys: ['B'],
          explanation: '子題:題號寫成「主號-子號」,文章只要放在第一個子題。' },
        { qNum: '5-2', type: 'single', question: '(子題 5-2)小明慢跑多久?',
          options: { A: '十分鐘', B: '三十分鐘', C: '一小時' }, answerKeys: ['B'],
          explanation: '作答 5-2 時,可展開「查看前面子題」回看 5-1 的文章。' }
    ];

    // ===== 考試模式:判分 =====
    // order 有序;multi 無序;其餘取單一答案。selected 為空 = 未作答,一律不算對
    function gradeSelection(type, correctKeys, selected) {
        if (!selected || selected.length === 0 || selected.length !== correctKeys.length) return false;
        if (type === 'order') return selected.every((k, i) => k === correctKeys[i]);
        const want = [...correctKeys].sort();
        return [...selected].sort().every((k, i) => k === want[i]);
    }

    function summarizeExam(items) {
        const correct = items.filter(it => it.correct).length;
        const unanswered = items.filter(it => !it.answered).length;
        return { total: items.length, correct, wrong: items.length - correct - unanswered, unanswered };
    }

    // ===== 考試模式:計時(時間戳記相減,背景分頁被節流也準) =====
    // limitMs = null 表示不限時
    function createExamClock(count, limitMs, now) {
        return { spent: new Array(count).fill(0), current: 0, enteredAt: now, startAt: now, limitMs };
    }

    function clampNow(clock, now) {
        return clock.limitMs === null ? now : Math.min(now, clock.startAt + clock.limitMs);
    }

    // 離開目前題目:把停留時間記到該題,再切到 idx
    function examSwitch(clock, idx, now) {
        const t = clampNow(clock, now);
        clock.spent[clock.current] += Math.max(0, t - clock.enteredAt);
        clock.current = idx;
        clock.enteredAt = t;
        return clock;
    }

    function examFinish(clock, now) {
        examSwitch(clock, clock.current, now);
        return { spent: clock.spent.slice(), totalMs: clock.spent.reduce((a, b) => a + b, 0) };
    }

    function examRemaining(clock, now) {
        if (clock.limitMs === null) return null;
        return Math.max(0, clock.startAt + clock.limitMs - now);
    }

    function formatDuration(ms) {
        const s = Math.floor(ms / 1000);
        const h = Math.floor(s / 3600);
        const mm = String(Math.floor((s % 3600) / 60)).padStart(h ? 2 : 1, '0');
        const ss = String(s % 60).padStart(2, '0');
        return h ? `${h}:${mm}:${ss}` : `${mm}:${ss}`;
    }

    // ===== 練習計時與成績頁解析 =====
    // 練習模式:題目出現 → 按確認答案;看答案的時間不算
    function practiceElapsed(shownAt, submittedAt) {
        return Math.max(0, submittedAt - shownAt);
    }

    function sumTimes(items) {
        return items.reduce((a, it) => a + (it.ms || 0), 0);
    }

    // filter: 'all' | 'wrong'(答錯與未作答);保留出題順序
    function filterReview(items, filter) {
        return filter === 'wrong' ? items.filter(it => !it.userCorrect) : items.slice();
    }

    const api = { practiceElapsed, sumTimes, filterReview, orderQuestions, previousSubquestions, withWholeGroups, findInvalidQNums,
                  SHEET_HEADER, toSheetRows, SAMPLE_QUESTIONS,
                  gradeSelection, summarizeExam, createExamClock, examSwitch, examFinish,
                  examRemaining, formatDuration };
    if (typeof module !== 'undefined' && module.exports) module.exports = api;
    else root.QuizCore = api;
})(this);
