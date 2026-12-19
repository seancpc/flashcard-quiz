// ===== 考試模式 =====
// 不翻卡、不揭曉對錯;可跳題修改;交卷或時間到才計分。計時邏輯在 quiz-core.js
let exam = null;   // { questions, shuffled[], answers[], clock, tick, finished }

// ----- 首頁:模式與時間設定 -----
document.getElementById('mode-practice').addEventListener('click', () => setStudyMode('practice'));
document.getElementById('mode-exam').addEventListener('click', () => setStudyMode('exam'));

function setStudyMode(mode) {
    studyMode = mode;
    document.getElementById('mode-practice').classList.toggle('active', mode === 'practice');
    document.getElementById('mode-exam').classList.toggle('active', mode === 'exam');
    document.getElementById('exam-time-options').hidden = mode !== 'exam';
}

function readExamLimitMs() {
    const raw = document.getElementById('exam-minutes').value.trim();
    if (!raw) return null;
    const min = Number(raw);
    return min > 0 ? Math.round(min * 60000) : null;
}

// ----- 開始 -----
function startExam(questions) {
    if (exam) clearInterval(exam.tick);
    exam = {
        questions,
        shuffled: questions.map(q => shuffleOptions(q)),   // 每題固定一次,回頭看時選項不換位
        answers: questions.map(() => []),                   // 顯示用字母(單選也存成陣列)
        clock: QuizCore.createExamClock(questions.length, readExamLimitMs(), Date.now()),
        finished: false
    };
    results = [];
    buildExamNav();
    showScreen('exam');
    renderExamQuestion();
    exam.tick = setInterval(updateExamClock, 250);
    updateExamClock();
}

// ----- 切題 -----
function goToExamQuestion(idx) {
    if (!exam || exam.finished || idx < 0 || idx >= exam.questions.length) return;
    QuizCore.examSwitch(exam.clock, idx, Date.now());
    renderExamQuestion();
}

function renderExamQuestion() {
    const i = exam.clock.current;
    const q = exam.questions[i];
    const sh = exam.shuffled[i];
    const n = exam.questions.length;

    document.getElementById('exam-counter').textContent = `${i + 1} / ${n}`;
    const badge = document.getElementById('exam-type-badge');
    badge.textContent = TYPE_LABELS[q.type] || '';
    badge.className = 'card-type-badge ' + q.type;
    const qnumEl = document.getElementById('exam-qnum');
    qnumEl.textContent = q.qNum ? `題號 ${q.qNum}` : '';
    qnumEl.style.display = q.qNum ? 'inline-block' : 'none';
    document.getElementById('exam-question-text').textContent = q.question;
    renderExamPrevSubs(i);

    const optionsDiv = document.getElementById('exam-options');
    optionsDiv.innerHTML = '';
    const marker = q.type === 'multi' ? 'option-checkbox' : q.type === 'order' ? 'option-order-num' : 'option-radio';
    sh.displayKeys.forEach(key => {
        const item = document.createElement('div');
        item.className = 'option-item selectable';
        item.dataset.key = key;
        item.innerHTML = `<div class="${marker}"></div>
            <span class="option-label">${key}.</span>
            <span class="option-text">${escapeHtml(sh.newOptions[key])}</span>`;
        item.addEventListener('click', () => toggleExamOption(key));
        optionsDiv.appendChild(item);
    });
    paintExamSelection();

    document.getElementById('exam-hint').textContent = q.type === 'order'
        ? `依正確順序點選 ${q.answerKeys.length} 個選項（再點一次可取消）`
        : q.type === 'multi' ? '可複選，再點一次取消' : '點選一個答案，可隨時回來修改';
    document.getElementById('exam-prev-btn').disabled = i === 0;
    document.getElementById('exam-next-btn').textContent = i === n - 1 ? '📝 交卷' : '下一題 →';
    paintExamNav();
    window.scrollTo({ top: 0 });
}

// 同組前面子題:考試中只給題目(含文章),不顯示答案對錯
function renderExamPrevSubs(i) {
    const box = document.getElementById('exam-prev-subs');
    const prev = QuizCore.previousSubquestions(exam.questions, i);
    box.open = false;
    box.hidden = prev.length === 0;
    box.innerHTML = prev.length === 0 ? '' :
        `<summary>📖 查看前面子題（${prev.map(p => escapeHtml(p.qNum)).join('、')}）</summary>` +
        prev.map(p => `<div class="prev-sub">
            <div class="prev-sub-num">題號 ${escapeHtml(p.qNum)}</div>
            <div class="explain-text">${escapeHtml(p.question)}</div>
        </div>`).join('');
}

function toggleExamOption(key) {
    if (exam.finished) return;
    const i = exam.clock.current;
    const type = exam.questions[i].type;
    let sel = exam.answers[i];
    if (type === 'multi' || type === 'order') {
        sel = sel.includes(key) ? sel.filter(k => k !== key) : sel.concat(key);
        if (type === 'multi') sel.sort();
    } else {
        sel = [key];
    }
    exam.answers[i] = sel;
    paintExamSelection();
    paintExamNav();
}

function paintExamSelection() {
    const i = exam.clock.current;
    const sel = exam.answers[i];
    const isOrder = exam.questions[i].type === 'order';
    document.querySelectorAll('#exam-options .option-item').forEach(el => {
        const pos = sel.indexOf(el.dataset.key);
        el.classList.toggle('selected', pos >= 0);
        if (isOrder) el.querySelector('.option-order-num').textContent = pos >= 0 ? pos + 1 : '';
    });
}

// ----- 題號列 -----
function buildExamNav() {
    const grid = document.getElementById('exam-nav-grid');
    grid.innerHTML = '';
    exam.questions.forEach((q, i) => {
        const b = document.createElement('button');
        b.className = 'exam-nav-btn';
        b.textContent = q.qNum || String(i + 1);
        b.addEventListener('click', () => goToExamQuestion(i));
        grid.appendChild(b);
    });
    document.getElementById('exam-nav').open = false;
}

function paintExamNav() {
    const done = exam.answers.filter(a => a.length > 0).length;
    document.getElementById('exam-nav-summary').textContent =
        `題號列（已作答 ${done} / ${exam.questions.length}）`;
    document.getElementById('exam-progress-fill').style.width = `${(done / exam.questions.length) * 100}%`;
    document.querySelectorAll('#exam-nav-grid .exam-nav-btn').forEach((b, i) => {
        b.classList.toggle('answered', exam.answers[i].length > 0);
        b.classList.toggle('current', i === exam.clock.current);
    });
}

// ----- 時間 -----
function updateExamClock() {
    if (!exam || exam.finished) return;
    const now = Date.now();
    const el = document.getElementById('exam-clock');
    const remaining = QuizCore.examRemaining(exam.clock, now);
    if (remaining === null) {
        el.textContent = `⏱ 已用 ${QuizCore.formatDuration(now - exam.clock.startAt)}`;
        el.classList.remove('urgent');
        return;
    }
    el.textContent = `⏳ 剩餘 ${QuizCore.formatDuration(remaining + 999)}`;   // 無條件進位:顯示 0:00 時才真的到時
    el.classList.toggle('urgent', remaining <= 60000);
    if (remaining === 0) finishExam(true);
}

// ----- 交卷 -----
document.getElementById('exam-prev-btn').addEventListener('click', () => goToExamQuestion(exam.clock.current - 1));
document.getElementById('exam-next-btn').addEventListener('click', () => {
    if (exam.clock.current === exam.questions.length - 1) confirmSubmitExam();
    else goToExamQuestion(exam.clock.current + 1);
});
document.getElementById('exam-submit-btn').addEventListener('click', confirmSubmitExam);
document.getElementById('exam-back-btn').addEventListener('click', () => {
    if (!confirm('確定要離開考試嗎？目前作答不會記錄。')) return;
    clearInterval(exam.tick);
    exam.finished = true;
    fileInput.value = '';
    showScreen('import');
});

function confirmSubmitExam() {
    const left = exam.answers.filter(a => a.length === 0).length;
    const msg = left > 0 ? `還有 ${left} 題沒作答（會算錯），確定交卷嗎？` : '確定交卷嗎？';
    if (confirm(msg)) finishExam(false);
}

function finishExam(timeUp) {
    if (exam.finished) return;
    exam.finished = true;
    clearInterval(exam.tick);
    const timing = QuizCore.examFinish(exam.clock, Date.now());

    // 轉成與練習模式相同的 results 形狀,沿用成績頁、重練錯題、匯出錯題
    const items = exam.questions.map((q, i) => {
        const sh = exam.shuffled[i];
        const sel = exam.answers[i];
        const answered = sel.length > 0;
        const correct = QuizCore.gradeSelection(q.type, sh.newAnswerKeys, sel);
        const sep = q.type === 'order' ? ' → ' : ', ';
        return {
            q, answered, correct, ms: timing.spent[i],
            userAnswer: answered ? sel.map(k => `${k}. ${sh.newOptions[k]}`).join(sep) : '未作答',
            correctAnswer: sh.newAnswerKeys.map(k => `${k}. ${sh.newOptions[k]}`).join(sep)
        };
    });
    results = items.map(it => ({
        question: it.q.question,
        correctAnswer: it.correctAnswer,
        explanation: it.q.explanation || '',
        userCorrect: it.correct,
        userAnswer: it.userAnswer
    }));

    if (timeUp) alert('時間到！已自動交卷。');
    showResults();
    renderExamSummary(items, timing.totalMs, timeUp);
}

function renderExamSummary(items, totalMs, timeUp) {
    const s = QuizCore.summarizeExam(items);
    document.getElementById('wrong-count').textContent = s.wrong + s.unanswered;
    document.getElementById('wrong-list-section').style.display = 'none';   // 下方逐題清單已包含
    const box = document.getElementById('exam-summary');
    box.hidden = false;
    box.innerHTML = `
        <h2>📝 考試結果${timeUp ? '（時間到，自動交卷）' : ''}</h2>
        <div class="exam-total">總作答時間 <strong>${QuizCore.formatDuration(totalMs)}</strong>
            ｜ 答對 ${s.correct} ｜ 答錯 ${s.wrong} ｜ 未作答 ${s.unanswered}</div>
        ${items.map((it, i) => {
            const status = it.correct ? ['ok', '✅ 答對'] : it.answered ? ['bad', '❌ 答錯'] : ['skip', '⬜ 未作答'];
            return `<div class="exam-item ${status[0]}">
                <div class="exam-item-head">
                    <span>${i + 1}.${it.q.qNum ? ` 題號 ${escapeHtml(it.q.qNum)}` : ''} ${status[1]}</span>
                    <span class="exam-item-time">⏱ ${QuizCore.formatDuration(it.ms)}</span>
                </div>
                <div class="wrong-q">${escapeHtml(it.q.question)}</div>
                <div class="exam-item-answer">你的答案：${escapeHtml(it.userAnswer)}</div>
                <div class="wrong-a">正確答案：${escapeHtml(it.correctAnswer)}</div>
                ${it.q.explanation ? `<details class="explain-box">
                    <summary>💡 查看解析</summary>
                    <div class="explain-text">${escapeHtml(it.q.explanation)}</div>
                </details>` : ''}
            </div>`;
        }).join('')}`;
}
