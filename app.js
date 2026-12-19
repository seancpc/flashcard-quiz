// ===== 狀態管理 =====
let allQuestions = [];      // 原始完整題庫
let studyQuestions = [];    // 本輪學習的題目
let currentIndex = 0;
let isFlipped = false;
let hasSubmitted = false;   // 是否已確認答案
let singleSelected = null;  // 單選/是非題使用者選的選項 key
let multiSelected = [];     // 多選題使用者勾選的選項
let orderSelected = [];     // 排序題使用者依序點選的選項(有序)
let results = [];           // 本輪每題結果
let shuffleMode = 'random';  // 'random' | 'sequential'
let studyMode = 'practice';  // 'practice' | 'exam'(考試流程在 exam.js)
let history = JSON.parse(localStorage.getItem('studyHistory') || '[]');

const ALL_KEYS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H'];
const TYPE_LABELS = { single: '單選題', multi: '多選題', tf: '是非題', order: '排序題' };

// ===== DOM 元素 =====
const screens = {
    import: document.getElementById('import-screen'),
    study: document.getElementById('study-screen'),
    exam: document.getElementById('exam-screen'),
    result: document.getElementById('result-screen')
};

// ===== 畫面切換 =====
function showScreen(name) {
    Object.values(screens).forEach(s => s.classList.remove('active'));
    screens[name].classList.add('active');
}

// ===== HTML 跳脫(選項/解析可能含引號、括號等符號) =====
function escapeHtml(str) {
    return String(str)
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');
}

// ===== Excel 匯入 =====
// 支援三種格式:
//   1. 具名表頭格式(建議):含「題目」「選項A~F」「正確答案」欄,可另有「題型」「解釋」;欄位順序不限
//   2. 8 欄舊格式:題目, A, B, C, D, E, 答案, 題型
//   3. 6 欄舊格式:題目, A, B, C, D, 答案
const dropZone = document.getElementById('drop-zone');
const fileInput = document.getElementById('file-input');
const browseBtn = document.getElementById('browse-btn');

browseBtn.addEventListener('click', (e) => {
    e.stopPropagation();
    fileInput.click();
});

dropZone.addEventListener('click', () => fileInput.click());

// ===== 排序模式切換 =====
document.getElementById('order-random').addEventListener('click', () => {
    shuffleMode = 'random';
    document.getElementById('order-random').classList.add('active');
    document.getElementById('order-sequential').classList.remove('active');
});
document.getElementById('order-sequential').addEventListener('click', () => {
    shuffleMode = 'sequential';
    document.getElementById('order-sequential').classList.add('active');
    document.getElementById('order-random').classList.remove('active');
});

dropZone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropZone.classList.add('drag-over');
});

dropZone.addEventListener('dragleave', () => {
    dropZone.classList.remove('drag-over');
});

dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('drag-over');
    const file = e.dataTransfer.files[0];
    if (file) processFile(file);
});

fileInput.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (file) processFile(file);
});

function processFile(file) {
    const reader = new FileReader();
    reader.onload = (e) => {
        try {
            const data = new Uint8Array(e.target.result);
            // cellDates:被 Excel 轉成日期的題號讀成 Date,才能和合法的純數字題號區分
            const workbook = XLSX.read(data, { type: 'array', cellDates: true });
            const sheet = workbook.Sheets[workbook.SheetNames[0]];
            const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

            const questions = [];
            const skipped = [];   // [列號, 原因]

            let colMap = null;
            let startIdx = 0;
            if (rows.length > 0 && isHeaderRow(rows[0])) {
                colMap = buildColMap(rows[0]);
                startIdx = 1;
            }

            if (colMap && colMap.num !== null) {
                const bad = QuizCore.findInvalidQNums(rows, colMap.num, startIdx);
                if (bad.length > 0) {
                    const detail = bad.slice(0, 10).map(b => `第 ${b.row} 列：「${b.value}」`).join('\n');
                    alert(`題號欄有 ${bad.length} 列無法辨識，已中止匯入。\n題號只能是純數字（如 31）或子題（如 31-1）；` +
                        `可能被 Excel 自動轉成日期，請把題號欄設為「文字」格式後重新輸入。\n${detail}${bad.length > 10 ? '\n…' : ''}`);
                    return;
                }
            }

            for (let i = startIdx; i < rows.length; i++) {
                const row = rows[i];
                if (!row || row.length === 0) continue;
                const parsed = colMap ? parseMappedRow(row, colMap) : parseLegacyRow(row);
                if (parsed === null) continue;          // 空列,靜默略過
                if (typeof parsed === 'string') {
                    skipped.push([i + 1, parsed]);       // 有內容但格式不合
                    continue;
                }
                questions.push(parsed);
            }

            if (questions.length === 0) {
                alert('未能從檔案中讀取到有效題目，請確認格式是否正確。');
                return;
            }
            if (skipped.length > 0) {
                const detail = skipped.slice(0, 10).map(([r, why]) => `第 ${r} 列：${why}`).join('\n');
                alert(`已匯入 ${questions.length} 題；${skipped.length} 列格式不合被跳過：\n${detail}${skipped.length > 10 ? '\n…' : ''}`);
            }

            const ranged = applyRangeFilter(questions);
            if (ranged === null) return;   // 範圍格式錯誤,已提示

            allQuestions = ranged;
            startStudy(allQuestions);
        } catch (err) {
            alert('讀取檔案失敗：' + err.message);
        }
    };
    reader.readAsArrayBuffer(file);
}

// ===== 題目範圍篩選 =====
// 優先依「題號欄」篩選:子題(如 19-1)取主號 19 比對,跳號/亂序不影響,保留檔案原順序
// 檔案無題號欄時退回「題庫內第幾題」(解析後順序,1 起算);支援「1,10」「1-10」「1~10」「5」
// 回傳:篩選後陣列;格式錯誤或範圍內無題目時提示並回傳 null(中止匯入)
function applyRangeFilter(questions) {
    const raw = document.getElementById('range-input').value.trim();
    if (!raw) return questions;

    const m = raw.match(/^(\d+)(?:\s*[,\-~]\s*(\d+))?$/);
    if (!m) {
        alert(`題目範圍「${raw}」格式無法辨識。\n請輸入如 1,10 或 1-10（或留空練習全部）。`);
        return null;
    }
    let start = parseInt(m[1], 10);
    let end = m[2] !== undefined ? parseInt(m[2], 10) : start;
    if (start > end) [start, end] = [end, start];

    const hasNum = questions.some(q => q.qNum);
    if (hasNum) {
        // 主號 = 題號開頭的連續數字("19-1" → 19);無法解析出主號的題目不納入
        const ranged = questions.filter(q => {
            const main = parseInt(q.qNum, 10);
            return !isNaN(main) && main >= start && main <= end;
        });
        if (ranged.length === 0) {
            alert(`題號範圍 ${start}~${end} 內沒有任何題目，請確認檔案的題號欄。`);
            return null;
        }
        return ranged;
    }

    // 無題號欄:退回位置式篩選
    if (start < 1 || start > questions.length) {
        alert(`題目範圍 ${start}~${end} 超出題庫範圍（本檔共 ${questions.length} 題）。`);
        return null;
    }
    if (end > questions.length) {
        end = questions.length;   // 尾端超出時自動收斂到最後一題
    }
    return questions.slice(start - 1, end);
}

function isHeaderRow(row) {
    const first = String(row[0]).trim().toLowerCase();
    return ['題目', 'question', '題號', '序號'].some(k => first.includes(k));
}

// 由表頭列建立欄位對照;找不到「題目」或選項欄不足時回傳 null(改走位置式舊格式)
function buildColMap(header) {
    const map = { num: null, question: null, options: {}, answer: null, type: null, explanation: null };
    header.forEach((cell, idx) => {
        const h = String(cell || '').trim();
        if (!h) return;
        let m;
        if (/^(題號|序號|no\.?)$/i.test(h)) map.num = idx;
        else if (/^(題目|question)$/i.test(h)) map.question = idx;
        else if ((m = h.match(/^(?:選項|option\s*)([A-H])$/i))) map.options[m[1].toUpperCase()] = idx;
        else if (/^(正確答案|答案|answer)$/i.test(h)) map.answer = idx;
        else if (/^(題型|type)$/i.test(h)) map.type = idx;
        else if (/^(解釋|解析|explanation)$/i.test(h)) map.explanation = idx;
    });
    if (map.question === null || map.answer === null || Object.keys(map.options).length < 2) return null;
    return map;
}

// 回傳:題目物件 | null(空列) | string(跳過原因)
function parseMappedRow(row, map) {
    const qText = String(row[map.question] ?? '').trim();
    if (!qText) return null;

    const options = {};
    for (const k of ALL_KEYS) {
        const idx = map.options[k];
        if (idx === undefined) continue;
        const v = row[idx];
        if (v !== undefined && v !== null && String(v).trim()) options[k] = String(v).trim();
    }
    const optKeys = Object.keys(options);
    if (optKeys.length < 2) return '選項不足 2 個';
    const validLetters = ALL_KEYS.slice(0, optKeys.length);
    if (optKeys.join('') !== validLetters.join('')) return '選項欄不連續（' + optKeys.join(',') + '）';

    const ansRaw = String(row[map.answer] ?? '').trim().toUpperCase();
    const answerKeys = ansRaw.split(',').map(s => s.trim()).filter(s => s);
    if (answerKeys.length === 0) return '無正確答案';
    for (const k of answerKeys) {
        if (!validLetters.includes(k)) return `答案 ${k} 超出選項範圍`;
    }

    let type = map.type !== null ? String(row[map.type] ?? '').trim().toLowerCase() : '';
    if (!['single', 'multi', 'tf', 'order'].includes(type)) {
        type = answerKeys.length > 1 ? 'multi' : 'single';   // 題型空白時依答案數推斷
    }
    if ((type === 'single' || type === 'tf') && answerKeys.length !== 1) return `${type} 題答案應為單一選項（${ansRaw}）`;
    if ((type === 'multi' || type === 'order') && answerKeys.length < 2) return `${type} 題答案至少 2 個（${ansRaw}）`;

    const explanation = map.explanation !== null ? String(row[map.explanation] ?? '').trim() : '';
    const qNum = map.num !== null ? String(row[map.num] ?? '').trim() : '';

    return { question: qText, options, answerKeys, type, explanation, qNum };
}

// 位置式舊格式(6 欄 / 8 欄),統一轉為新內部結構
function parseLegacyRow(row) {
    if (row.length < 6) return null;
    const qText = String(row[0] ?? '').trim();
    if (!qText) return null;

    if (row.length >= 8 && row[7]) {
        // 8 欄:題目, A, B, C, D, E, 答案, 題型
        const qType = String(row[7]).trim().toLowerCase();
        const answerRaw = String(row[6]).trim().toUpperCase();
        const options = {};
        ['A', 'B', 'C', 'D', 'E'].forEach((k, idx) => {
            const val = row[idx + 1];
            if (val !== undefined && val !== null && String(val).trim()) options[k] = String(val).trim();
        });
        const answerKeys = answerRaw.split(',').map(s => s.trim()).filter(s => /^[A-E]$/.test(s));
        if (qType === 'multi') {
            if (answerKeys.length < 2 || Object.keys(options).length < 4) return '多選題格式不合';
            return { question: qText, options, answerKeys, type: 'multi', explanation: '' };
        }
        if (answerKeys.length !== 1 || !options[answerKeys[0]]) return '單選題格式不合';
        return { question: qText, options, answerKeys, type: 'single', explanation: '' };
    }

    // 6 欄:題目, A, B, C, D, 答案
    const answerKey = String(row[5]).trim().toUpperCase();
    if (!['A', 'B', 'C', 'D'].includes(answerKey)) return '答案須為 A/B/C/D';
    return {
        question: qText,
        options: {
            A: String(row[1]).trim(),
            B: String(row[2]).trim(),
            C: String(row[3]).trim(),
            D: String(row[4]).trim()
        },
        answerKeys: [answerKey],
        type: 'single',
        explanation: ''
    };
}

// ===== 範例題目 =====
document.getElementById('demo-btn').addEventListener('click', () => {
    allQuestions = [
        {
            question: '在 OSI 模型中，負責端對端傳輸的是哪一層？',
            options: { A: '網路層', B: '傳輸層', C: '會議層', D: '資料鏈結層' },
            answerKeys: ['B'],
            type: 'single',
            explanation: '傳輸層（第 4 層）負責端對端的資料傳輸與流量控制，代表協定為 TCP/UDP。'
        },
        {
            question: 'HTTP 是無狀態（stateless）協定。',
            options: { A: '是', B: '否' },
            answerKeys: ['A'],
            type: 'tf',
            explanation: 'HTTP 本身不保存請求間的狀態，需靠 Cookie / Session 等機制補足。'
        },
        {
            question: 'Which components are essential parts of the NVIDIA software stack in an AI environment? (Select two)',
            options: { A: 'NVIDIA GameWorks', B: 'NVIDIA CUDA Toolkit', C: 'NVIDIA TensorRT', D: 'NVIDIA Shield', E: 'NVIDIA G-Sync', F: 'NVIDIA Broadcast' },
            answerKeys: ['B', 'C'],
            type: 'multi',
            explanation: 'CUDA Toolkit 提供 GPU 運算基礎，TensorRT 負責推論最佳化；其餘皆為消費端產品。'
        },
        {
            question: '請依正確順序排列 CI/CD 的三個階段（點選其中三個選項）：',
            options: { A: '部署（Deploy）', B: '建置（Build)', C: '需求訪談', D: '測試（Test）', E: '尾牙' },
            answerKeys: ['B', 'D', 'A'],
            type: 'order',
            explanation: '標準流程為 Build → Test → Deploy；需求訪談屬開發前期活動，不在 CI/CD 管線內。'
        },
        {
            question: 'TCP 三向交握的順序是？',
            options: { A: 'SYN → ACK → FIN', B: 'SYN → SYN-ACK → ACK', C: 'ACK → SYN → FIN', D: 'FIN → ACK → SYN' },
            answerKeys: ['B'],
            type: 'single',
            explanation: ''
        },
        {
            question: '下列何者不是關聯式資料庫？',
            options: { A: 'MySQL', B: 'PostgreSQL', C: 'MongoDB', D: 'Oracle' },
            answerKeys: ['C'],
            type: 'single',
            explanation: 'MongoDB 為文件導向的 NoSQL 資料庫。'
        }
    ];
    startStudy(allQuestions);
});

// ===== 開始學習 =====
function startStudy(questions) {
    studyQuestions = QuizCore.orderQuestions(questions, shuffleMode);
    if (studyMode === 'exam') {
        startExam(studyQuestions);
        return;
    }
    currentIndex = 0;
    results = [];
    isFlipped = false;
    hasSubmitted = false;
    singleSelected = null;
    multiSelected = [];
    orderSelected = [];
    showScreen('study');
    renderCard();
}

// ===== 洗牌演算法 (Fisher-Yates) =====
function shuffleArray(arr) {
    for (let i = arr.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [arr[i], arr[j]] = [arr[j], arr[i]];
    }
    return arr;
}

// ===== 隨機打亂選項(最多 A~F;是非題不洗牌以維持「是/否」直覺) =====
function shuffleOptions(question) {
    const origKeys = Object.keys(question.options);
    const displayKeys = ALL_KEYS.slice(0, origKeys.length);

    const entries = origKeys.map(k => ({ origKey: k, text: question.options[k] }));
    const arranged = question.type === 'tf' ? entries : shuffleArray([...entries]);

    const newOptions = {};
    const keyMapping = {}; // origKey -> newKey
    arranged.forEach((entry, idx) => {
        const newKey = displayKeys[idx];
        newOptions[newKey] = entry.text;
        keyMapping[entry.origKey] = newKey;
    });

    // 注意:order 題答案序列有序,禁止 sort;multi 無序,排序後便於顯示與比對
    let newAnswerKeys = question.answerKeys.map(k => keyMapping[k]);
    if (question.type === 'multi') newAnswerKeys = newAnswerKeys.sort();

    return { newOptions, newAnswerKeys, displayKeys, type: question.type };
}

// ===== 渲染字卡 =====
let currentShuffled = null; // 儲存本題的打亂結果
let cardShownAt = 0;        // 本題出現時間(練習模式作答計時起點)

function renderCard() {
    const q = studyQuestions[currentIndex];
    const shuffled = shuffleOptions(q);
    currentShuffled = shuffled;

    // 更新計數
    document.getElementById('card-counter').textContent =
        `${currentIndex + 1} / ${studyQuestions.length}`;
    document.getElementById('progress-fill').style.width =
        `${((currentIndex + 1) / studyQuestions.length) * 100}%`;

    // 題型標籤
    const badge = document.getElementById('card-type-badge');
    badge.textContent = TYPE_LABELS[q.type] || '';
    badge.className = 'card-type-badge ' + q.type;

    // 原題號標註(檔案無題號欄時隱藏)
    const qnumEl = document.getElementById('card-qnum');
    qnumEl.textContent = q.qNum ? `題號 ${q.qNum}` : '';
    qnumEl.style.display = q.qNum ? 'inline-block' : 'none';

    renderPrevSubs();

    // 正面:題目與選項
    document.getElementById('question-text').textContent = q.question;
    const optionsDiv = document.getElementById('options');
    optionsDiv.innerHTML = '';
    singleSelected = null;
    multiSelected = [];
    orderSelected = [];

    shuffled.displayKeys.forEach(key => {
        const item = document.createElement('div');
        item.className = 'option-item selectable';
        item.dataset.key = key;

        if (q.type === 'multi') {
            // 多選題:checkbox 樣式
            item.innerHTML = `
                <div class="option-checkbox"></div>
                <span class="option-label">${key}.</span>
                <span class="option-text">${escapeHtml(shuffled.newOptions[key])}</span>
            `;
            item.addEventListener('click', () => {
                if (isFlipped) return;
                item.classList.toggle('selected');
                if (item.classList.contains('selected')) {
                    multiSelected.push(key);
                } else {
                    multiSelected = multiSelected.filter(k => k !== key);
                }
            });
        } else if (q.type === 'order') {
            // 排序題:依點選順序標號,再點一次取消並重新編號
            item.innerHTML = `
                <div class="option-order-num"></div>
                <span class="option-label">${key}.</span>
                <span class="option-text">${escapeHtml(shuffled.newOptions[key])}</span>
            `;
            item.addEventListener('click', () => {
                if (isFlipped) return;
                const pos = orderSelected.indexOf(key);
                if (pos >= 0) {
                    orderSelected.splice(pos, 1);
                } else {
                    orderSelected.push(key);
                }
                updateOrderBadges(optionsDiv);
            });
        } else {
            // 單選 / 是非題:radio 樣式(只能選一個)
            item.innerHTML = `
                <div class="option-radio"></div>
                <span class="option-label">${key}.</span>
                <span class="option-text">${escapeHtml(shuffled.newOptions[key])}</span>
            `;
            item.addEventListener('click', () => {
                if (isFlipped) return;
                optionsDiv.querySelectorAll('.option-item').forEach(el => el.classList.remove('selected'));
                item.classList.add('selected');
                singleSelected = key;
            });
        }

        optionsDiv.appendChild(item);
    });

    // 提示文字
    const hintFront = document.getElementById('card-hint-front');
    if (q.type === 'order') {
        hintFront.textContent = `依正確順序點選 ${q.answerKeys.length} 個選項（再點一次可取消），完成後按「確認答案」或 Enter`;
    } else {
        hintFront.textContent = '選擇答案後點擊「確認答案」或按 Enter';
    }

    // 背面:先清空
    document.getElementById('answer-display').innerHTML = '';
    const autoResult = document.getElementById('auto-result');
    autoResult.style.display = 'none';
    autoResult.className = 'auto-result';
    autoResult.innerHTML = '';

    // 重置狀態
    isFlipped = false;
    hasSubmitted = false;
    document.getElementById('card-inner').classList.remove('flipped');
    updateLiveScore();
    cardShownAt = Date.now();
    window.scrollTo({ top: 0 });   // 新題目從頂端開始
}

// ===== 前面子題(唯讀;第一個子題常含閱讀文章) =====
// results[i] 對應 studyQuestions[i]:前面子題必已作答
function renderPrevSubs() {
    const box = document.getElementById('prev-subs');
    const prev = QuizCore.previousSubquestions(studyQuestions, currentIndex);
    box.open = false;
    box.hidden = prev.length === 0;
    if (box.hidden) {
        box.innerHTML = '';
        return;
    }
    const startIdx = currentIndex - prev.length;
    box.innerHTML = `<summary>📖 查看前面子題（${prev.map(p => escapeHtml(p.qNum)).join('、')}）</summary>` +
        prev.map((p, i) => {
            const r = results[startIdx + i];
            const mark = r.userCorrect ? '✅' : '❌';
            return `<div class="prev-sub">
                <div class="prev-sub-num">題號 ${escapeHtml(p.qNum)}</div>
                <div class="explain-text">${escapeHtml(p.question)}</div>
                <div class="prev-sub-answer">${mark} 你的選擇：${escapeHtml(r.userAnswer)}</div>
            </div>`;
        }).join('');
}

// ===== 即時成績(學習中顯示) =====
function updateLiveScore() {
    const el = document.getElementById('live-score');
    const answered = results.length;
    if (answered === 0) {
        el.textContent = '';
        return;
    }
    const correct = results.filter(r => r.userCorrect).length;
    const wrong = answered - correct;
    const acc = Math.round((correct / answered) * 100);
    el.innerHTML = `<span class="ls-correct">✅ ${correct}</span> <span class="ls-wrong">❌ ${wrong}</span> <span class="ls-acc">${acc}%</span>`;
}

// 排序題:更新各選項的順序標號
function updateOrderBadges(optionsDiv) {
    optionsDiv.querySelectorAll('.option-item').forEach(el => {
        const pos = orderSelected.indexOf(el.dataset.key);
        const numDiv = el.querySelector('.option-order-num');
        if (pos >= 0) {
            el.classList.add('selected');
            numDiv.textContent = pos + 1;
        } else {
            el.classList.remove('selected');
            numDiv.textContent = '';
        }
    });
}

// ===== 確認答案 =====
document.getElementById('btn-submit').addEventListener('click', (e) => {
    e.stopPropagation();
    submitAnswer();
});

function submitAnswer() {
    if (isFlipped) return;
    if (hasSubmitted) return;

    const q = studyQuestions[currentIndex];

    if (q.type === 'multi') {
        if (multiSelected.length === 0) {
            alert('請至少勾選一個選項！');
            return;
        }
    } else if (q.type === 'order') {
        if (orderSelected.length !== q.answerKeys.length) {
            alert(`此題需依序點選 ${q.answerKeys.length} 個選項（目前已選 ${orderSelected.length} 個）`);
            return;
        }
    } else {
        if (singleSelected === null) {
            alert('請先選擇一個答案！');
            return;
        }
    }

    hasSubmitted = true;
    isFlipped = true;
    document.getElementById('card-inner').classList.add('flipped');
    renderBack();
    window.scrollTo({ top: 0, behavior: 'smooth' });   // 長題目翻面後回到答案頂端
}

// ===== 渲染背面 =====
function renderBack() {
    const shuffled = currentShuffled;
    const q = studyQuestions[currentIndex];
    const answerDisplay = document.getElementById('answer-display');
    const autoResult = document.getElementById('auto-result');

    let isCorrect;
    let userAnswerStr;
    let correctAnswerStr;
    let answerHtml;

    if (q.type === 'multi') {
        const userSorted = [...multiSelected].sort();
        const correctSorted = [...shuffled.newAnswerKeys].sort();
        isCorrect = userSorted.length === correctSorted.length &&
                    userSorted.every((v, i) => v === correctSorted[i]);
        userAnswerStr = userSorted.join(', ');
        correctAnswerStr = correctSorted.join(', ');

        answerHtml = `
            <div class="answer-line correct-answer">✅ 正確答案：${correctSorted.join(', ')}</div>
            <div style="margin-top:16px; color:#888; font-size:14px;">全部選項：</div>
            ${shuffled.displayKeys.map(k => {
                const isCorr = shuffled.newAnswerKeys.includes(k);
                return `<div class="answer-line all-options" style="${isCorr ? 'color:#2ecc71;font-weight:bold;' : ''}">
                    ${k}. ${escapeHtml(shuffled.newOptions[k])}
                </div>`;
            }).join('')}
        `;
    } else if (q.type === 'order') {
        // 排序題:序列完全一致(含順序)才算對
        isCorrect = orderSelected.length === shuffled.newAnswerKeys.length &&
                    orderSelected.every((v, i) => v === shuffled.newAnswerKeys[i]);
        userAnswerStr = orderSelected.join(' → ');
        correctAnswerStr = shuffled.newAnswerKeys.join(' → ');

        answerHtml = `
            <div class="answer-line correct-answer">✅ 正確順序：${correctAnswerStr}</div>
            ${shuffled.newAnswerKeys.map((k, i) =>
                `<div class="answer-line all-options" style="color:#2ecc71;font-weight:bold;">
                    第 ${i + 1} 步：${k}. ${escapeHtml(shuffled.newOptions[k])}
                </div>`
            ).join('')}
            <div style="margin-top:16px; color:#888; font-size:14px;">全部選項：</div>
            ${shuffled.displayKeys.map(k => {
                const inAns = shuffled.newAnswerKeys.includes(k);
                return `<div class="answer-line all-options" style="${inAns ? '' : 'color:#aaa;'}">
                    ${k}. ${escapeHtml(shuffled.newOptions[k])}
                </div>`;
            }).join('')}
        `;
    } else {
        // 單選 / 是非題
        const correctKey = shuffled.newAnswerKeys[0];
        isCorrect = singleSelected === correctKey;
        userAnswerStr = `${singleSelected}. ${shuffled.newOptions[singleSelected]}`;
        correctAnswerStr = `${correctKey}. ${shuffled.newOptions[correctKey]}`;

        answerHtml = `
            <div class="answer-line correct-answer">✅ 正確答案：${correctKey}. ${escapeHtml(shuffled.newOptions[correctKey])}</div>
            <div style="margin-top:16px; color:#888; font-size:14px;">本次選項對應：</div>
            ${shuffled.displayKeys.map(k =>
                `<div class="answer-line all-options" style="${k === correctKey ? 'color:#2ecc71;font-weight:bold;' : ''}">
                    ${k}. ${escapeHtml(shuffled.newOptions[k])}
                </div>`
            ).join('')}
        `;
    }

    // 解析區:可展開/收合,不想看可直接無視
    if (q.explanation) {
        answerHtml += `
            <details class="explain-box">
                <summary>💡 查看解析</summary>
                <div class="explain-text">${escapeHtml(q.explanation)}</div>
            </details>
        `;
    }

    answerDisplay.innerHTML = answerHtml;

    // 記錄結果:答案字母與本次顯示的選項一致,成績頁「你的答案 / 正確答案」才對得起來
    results.push({
        question: q.question,
        correctAnswer: correctAnswerStr,
        explanation: q.explanation || '',
        userCorrect: isCorrect,
        userAnswer: userAnswerStr,
        qNum: q.qNum || '',
        ms: QuizCore.practiceElapsed(cardShownAt, Date.now())
    });
    const timeLine = `<div class="your-answer">⏱ 本題用時 ${QuizCore.formatDuration(results[results.length - 1].ms)}</div>`;

    // 顯示自動判斷結果
    autoResult.style.display = 'block';
    if (isCorrect) {
        autoResult.className = 'auto-result result-correct';
        autoResult.innerHTML = `✅ 答對了！<div class="your-answer">你的選擇：${escapeHtml(userAnswerStr)}</div>`;
    } else {
        autoResult.className = 'auto-result result-wrong';
        autoResult.innerHTML = `❌ 答錯了<div class="your-answer">你的選擇：${escapeHtml(userAnswerStr)} ｜ 正確答案：${escapeHtml(correctAnswerStr)}</div>`;
    }
    autoResult.innerHTML += timeLine;
    updateLiveScore();   // 作答完立即更新目前成績
}

// ===== 翻轉字卡(正面↔背面) =====
function toggleFlip() {
    if (!hasSubmitted) return; // 還沒確認答案不能翻
    isFlipped = !isFlipped;
    if (isFlipped) {
        document.getElementById('card-inner').classList.add('flipped');
    } else {
        document.getElementById('card-inner').classList.remove('flipped');
    }
}

// ===== 下一題 =====
function nextCard() {
    if (!hasSubmitted) return; // 還沒確認答案不能跳下一題

    if (currentIndex < studyQuestions.length - 1) {
        currentIndex++;
        renderCard();
    } else {
        showResults();
    }
}

// ===== 鍵盤操作 =====
document.addEventListener('keydown', (e) => {
    if (!screens.study.classList.contains('active')) return;

    if (e.code === 'Space') {
        e.preventDefault();
        if (!hasSubmitted) return; // 尚未確認答案
        toggleFlip();
    } else if (e.code === 'ArrowRight') {
        e.preventDefault();
        nextCard();
    } else if (e.code === 'Enter') {
        e.preventDefault();
        if (!hasSubmitted) {
            submitAnswer();
        }
    }
});

// 下一題按鈕(手機無鍵盤,不能只靠向右鍵)
document.getElementById('btn-next').addEventListener('click', nextCard);

// 滑鼠左鍵翻轉(只在已確認答案後才能翻轉)
document.getElementById('flashcard').addEventListener('click', (e) => {
    if (e.target.closest('.btn')) return;
    if (e.target.closest('.option-item.selectable')) return;
    if (e.target.closest('.explain-box')) return;   // 含前面子題收合區塊
    if (window.getSelection().toString()) return;   // 正在選取文字複製,不觸發翻卡
    if (!hasSubmitted) return;
    toggleFlip();
});

// ===== 顯示結果 =====
function showResults() {
    showScreen('result');
    document.getElementById('exam-summary').hidden = true;   // 考試模式由 exam.js 之後再填

    const total = results.length;
    const correctCount = results.filter(r => r.userCorrect).length;
    const wrongCount = total - correctCount;
    const accuracy = total > 0 ? Math.round((correctCount / total) * 100) : 0;

    document.getElementById('total-cards').textContent = total;
    document.getElementById('correct-count').textContent = correctCount;
    document.getElementById('wrong-count').textContent = wrongCount;
    document.getElementById('accuracy-rate').textContent = accuracy + '%';

    document.getElementById('review-total').textContent =
        `總作答時間 ${QuizCore.formatDuration(QuizCore.sumTimes(results))}`;
    setReviewFilter('wrong');

    const record = {
        date: new Date().toLocaleString('zh-TW'),
        total,
        correct: correctCount,
        wrong: wrongCount,
        accuracy: accuracy + '%'
    };
    history.push(record);
    localStorage.setItem('studyHistory', JSON.stringify(history));
    renderHistory();
}

// ===== 成績頁逐題解析(練習、考試共用;results 每筆可含 answered=false 表示未作答) =====
let reviewFilter = 'wrong';
document.getElementById('review-all-btn').addEventListener('click', () => setReviewFilter('all'));
document.getElementById('review-wrong-btn').addEventListener('click', () => setReviewFilter('wrong'));

function setReviewFilter(filter) {
    reviewFilter = filter;
    document.getElementById('review-all-btn').classList.toggle('active', filter === 'all');
    document.getElementById('review-wrong-btn').classList.toggle('active', filter === 'wrong');
    renderReview();
}

function renderReview() {
    const list = document.getElementById('review-list');
    const shown = QuizCore.filterReview(results.map((r, i) => ({ ...r, no: i + 1 })), reviewFilter);
    if (shown.length === 0) {
        list.innerHTML = `<div class="review-empty">${reviewFilter === 'wrong' ? '🎉 沒有答錯的題目' : '沒有作答紀錄'}</div>`;
        return;
    }
    list.innerHTML = shown.map(it => {
        const unanswered = it.answered === false;
        const [cls, label] = it.userCorrect ? ['ok', '✅ 答對'] : unanswered ? ['skip', '⬜ 未作答'] : ['bad', '❌ 答錯'];
        return `<div class="exam-item ${cls}">
            <div class="exam-item-head">
                <span>${it.no}.${it.qNum ? ` 題號 ${escapeHtml(it.qNum)}` : ''} ${label}</span>
                <span class="exam-item-time">⏱ ${QuizCore.formatDuration(it.ms || 0)}</span>
            </div>
            <div class="wrong-q">${escapeHtml(it.question)}</div>
            <div class="exam-item-answer">你的答案：${escapeHtml(it.userAnswer || '')}</div>
            <div class="wrong-a">正確答案：${escapeHtml(it.correctAnswer)}</div>
            ${it.explanation ? `<details class="explain-box">
                <summary>💡 查看解析</summary>
                <div class="explain-text">${escapeHtml(it.explanation)}</div>
            </details>` : ''}
        </div>`;
    }).join('');
}

function renderHistory() {
    const tbody = document.getElementById('history-body');
    tbody.innerHTML = history.map((h, i) => `
        <tr>
            <td>${i + 1}</td>
            <td>${h.date}</td>
            <td>${h.total}</td>
            <td style="color:#2ecc71">${h.correct}</td>
            <td style="color:#e74c3c">${h.wrong}</td>
            <td style="color:#4361ee;font-weight:bold">${h.accuracy}</td>
        </tr>
    `).join('');
}

// ===== 結果頁按鈕 =====
document.getElementById('retry-wrong-btn').addEventListener('click', () => {
    const wrongQuestions = QuizCore.withWholeGroups(results
        .filter(r => !r.userCorrect)
        .map(r => allQuestions.find(q => q.question === r.question))
        .filter(Boolean), allQuestions);

    if (wrongQuestions.length === 0) {
        alert('恭喜你全部答對了，沒有需要複習的題目！');
        return;
    }
    startStudy(wrongQuestions);
});

// 結果頁匯出按鈕:整輪的錯題
document.getElementById('export-wrong-btn').addEventListener('click', () => {
    const outcome = exportWrongQuestions();
    if (outcome) {
        alert(`已匯出 ${outcome.count} 題錯題至「${outcome.fname}」。\n可於匯入頁直接拖入此檔案重練!`);
    }
});

// ===== 匯出錯題 Excel(TTT.xlsx 同款格式:題號|題目|選項A~F|正確答案|題型|解釋) =====
// 可隨時呼叫:答題中匯出「目前已作答」的錯題;結果頁匯出整輪錯題
// 回傳匯出題數;無錯題時回傳 0 並提示
function exportWrongQuestions() {
    const wrongResults = results.filter(r => !r.userCorrect);
    if (wrongResults.length === 0) {
        alert('目前沒有答錯的題目,無法匯出!');
        return 0;
    }

    // 題目可能重複,用 Set 防止同一題匯出兩次
    const seen = new Set();
    const wrongQuestions = QuizCore.withWholeGroups(wrongResults
        .map(r => allQuestions.find(q => q.question === r.question))
        .filter(q => {
            if (!q || seen.has(q.question)) return false;
            seen.add(q.question);
            return true;
        }), allQuestions);
    if (wrongQuestions.length === 0) {
        alert('找不到錯題的原始資料,無法匯出。');
        return 0;
    }

    const ts = new Date();
    const pad = n => String(n).padStart(2, '0');
    const fname = `錯題_${ts.getFullYear()}${pad(ts.getMonth() + 1)}${pad(ts.getDate())}_${pad(ts.getHours())}${pad(ts.getMinutes())}${pad(ts.getSeconds())}.xlsx`;
    writeQuestionsXlsx(wrongQuestions, '錯題', fname);
    return { count: wrongQuestions.length, fname };
}

// 題庫寫成 xlsx(表頭與範例檔、匯出錯題共用);無題號時以 1..n 編號
function writeQuestionsXlsx(questions, sheetName, fname) {
    const ws = XLSX.utils.aoa_to_sheet(QuizCore.toSheetRows(questions));
    ws['!cols'] = [
        { wch: 6 }, { wch: 60 },
        ...ALL_KEYS.map(() => ({ wch: 28 })),
        { wch: 10 }, { wch: 8 }, { wch: 60 }
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, fname);
}

// ===== 下載填寫範例 =====
document.getElementById('sample-xlsx-btn').addEventListener('click', () => {
    writeQuestionsXlsx(QuizCore.SAMPLE_QUESTIONS, '題庫', '題庫填寫範例.xlsx');
});

// 答題頁按鈕:隨時匯出目前已作答的錯題
document.getElementById('study-export-wrong-btn').addEventListener('click', () => {
    const answered = results.length;
    if (answered === 0) {
        alert('還沒有作答紀錄,先答一題吧!');
        return;
    }
    const outcome = exportWrongQuestions();
    if (!outcome) return;   // 0 或 undefined(無錯題時函式內已提示)

    // 匯出成功後,詢問是否直接回匯入頁(典型流程:做 100 題→匯出→重匯入錯題)
    if (confirm(`已匯出 ${outcome.count} 題錯題至「${outcome.fname}」。\n\n要現在返回匯入頁面,把錯題匯入重練嗎?\n(取消=留在原地繼續作答)`)) {
        fileInput.value = '';
        showScreen('import');
    }
});

document.getElementById('retry-all-btn').addEventListener('click', () => {
    startStudy(allQuestions);
});

document.getElementById('new-import-btn').addEventListener('click', () => {
    fileInput.value = '';
    showScreen('import');
});

// ===== 標題列按鈕 =====
document.getElementById('restart-btn').addEventListener('click', () => {
    if (confirm('確定要重新開始嗎？目前進度將不會記錄。')) {
        startStudy(studyQuestions);
    }
});

document.getElementById('back-btn').addEventListener('click', () => {
    if (confirm('確定要返回匯入頁面嗎？目前進度將不會記錄。')) {
        fileInput.value = '';
        showScreen('import');
    }
});
