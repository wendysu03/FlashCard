let allQuestions = [];
let currentQuizPool = [];
let currentIndex = 0;
let isAnswered = false; 

// 狀態紀錄：未作答題目ID、錯題紀錄 { '題目ID': 連續答對次數 }
let unseenIds = [];
let wrongData = {}; 

const langSelect = document.getElementById('langSelect');
const fillInCheck = document.getElementById('includeFillIn');
const excelFile = document.getElementById('excelFile');
const statusText = document.getElementById('statusText');
const startBtn = document.getElementById('startBtn');
const nextBtn = document.getElementById('nextBtn');
const revealBtn = document.getElementById('revealBtn');

// ==========================================
// 1. 資料與設定儲存讀取 
// ==========================================
function saveData() {
    localStorage.setItem('flashcard_data', JSON.stringify({
        allQuestions, unseenIds, wrongData
    }));
}

window.addEventListener('DOMContentLoaded', () => {
    const savedData = localStorage.getItem('flashcard_data');
    if (savedData) {
        try {
            const parsed = JSON.parse(savedData);
            if (Array.isArray(parsed)) {
                allQuestions = parsed.map((q, i) => ({ ...q, id: `q_${Date.now()}_${i}` }));
                unseenIds = allQuestions.map(q => q.id);
                wrongData = {};
                saveData();
            } else {
                allQuestions = parsed.allQuestions || [];
                unseenIds = parsed.unseenIds || [];
                if (Array.isArray(parsed.wrongIds)) {
                    wrongData = {};
                    parsed.wrongIds.forEach(id => wrongData[id] = 0);
                } else {
                    wrongData = parsed.wrongData || {};
                }
            }

            if (allQuestions.length > 0) {
                statusText.innerText = `✅ 已載入題庫 (共 ${allQuestions.length} 題，剩餘未複習 ${unseenIds.length} 題)。`;
                statusText.className = "text-success mt-3 text-center fw-bold";
                startBtn.disabled = false;
                startBtn.innerText = "開始複習";
            }
        } catch (error) {
            localStorage.removeItem('flashcard_data');
        }
    }

    const savedSettings = localStorage.getItem('flashcard_settings');
    if (savedSettings) {
        try {
            const parsedSet = JSON.parse(savedSettings);
            if (parsedSet.lang) langSelect.value = parsedSet.lang;
            if (parsedSet.includeFB !== undefined) fillInCheck.checked = parsedSet.includeFB;
            if (parsedSet.qCount) document.getElementById('questionCount').value = parsedSet.qCount;
            langSelect.dispatchEvent(new Event('change')); 
        } catch(e) {}
    }
});

// ==========================================
// 2. 檔案解析 (精準判斷是非題)
// ==========================================
langSelect.addEventListener('change', (e) => {
    if (e.target.value === 'ZH') {
        fillInCheck.checked = false;
        fillInCheck.disabled = true;
    } else {
        fillInCheck.disabled = false;
    }
});

excelFile.addEventListener('change', (e) => {
    const file = e.target.files[0];
    if (!file) return;

    if (!['xlsx', 'xls'].includes(file.name.split('.').pop().toLowerCase())) {
        statusText.innerText = "❌ 請上傳 .xlsx 或 .xls 檔案！";
        statusText.className = "text-danger mt-3 text-center fw-bold";
        return;
    }

    statusText.innerText = "讀取中，請稍候...";
    statusText.className = "text-info mt-3 text-center fw-bold";

    const reader = new FileReader();
    reader.onload = (evt) => {
        try {
            const data = new Uint8Array(evt.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            let tempQuestions = []; 
            let globalId = 0;

            const addQ = (row, type, typeName, lang, question, options, answer, trans, exp) => {
                tempQuestions.push({
                    id: `q_${Date.now()}_${globalId++}`,
                    type, typeName, lang, question, options, answer, translation: trans, explanation: exp
                });
            };

            if (workbook.SheetNames.includes('中文')) {
                XLSX.utils.sheet_to_json(workbook.Sheets['中文']).forEach(row => {
                    if (row['題目']) addQ(row, 'MC_ZH', '單選題 (中)', 'ZH', row['題目'], row['選項'] ? String(row['選項']).split('\n').filter(o => o.trim() !== '') : [], String(row['正確答案']).trim().toUpperCase() || '', '', row['解說'] || '');
                });
            }

            if (workbook.SheetNames.includes('英文')) {
                XLSX.utils.sheet_to_json(workbook.Sheets['英文']).forEach(row => {
                    if (row['題目']) {
                        let trans = row['中文題目'] || '';
                        if (row['中文選項']) trans += (trans ? '\n\n' : '') + '[選項翻譯]\n' + row['中文選項'];
                        
                        let rawOpts = row['選項'] ? String(row['選項']).split('\n').map(o => o.trim()).filter(o => o !== '') : [];
                        
                        let isTF = false;
                        if (rawOpts.length === 2) {
                            isTF = true; 
                        } else if (rawOpts.length > 0) {
                            let tfKeywords = ['TRUE', 'FALSE', 'T', 'F', '對', '錯'];
                            let matchCount = rawOpts.filter(opt => {
                                let text = opt.replace(/^[a-zA-Z][\.\:\)]\s*/, '').trim().toUpperCase();
                                return tfKeywords.includes(text);
                            }).length;
                            if (matchCount >= 2) isTF = true; 
                        }

                        let qType = isTF ? 'TF_EN' : 'MC_EN';
                        let qTypeName = isTF ? '是非題 (英)' : '單選題 (英)';

                        addQ(row, qType, qTypeName, 'EN', row['題目'], rawOpts, String(row['正確答案']).trim().toUpperCase() || '', trans, row['解說'] || '');
                    }
                });
            }

            if (workbook.SheetNames.includes('填空')) {
                XLSX.utils.sheet_to_json(workbook.Sheets['填空'], { header: 1 }).forEach(row => {
                    if (row[1]) addQ(row, 'FB_EN', '填空題 (英)', 'EN', row[1], [], String(row[2]).trim() || '', '', '');
                });
            }

            if(tempQuestions.length === 0) throw new Error("無效題目");

            allQuestions = tempQuestions;
            unseenIds = allQuestions.map(q => q.id);
            wrongData = {}; 
            saveData();

            statusText.innerText = `✅ 讀取成功！共載入 ${allQuestions.length} 題。`;
            statusText.className = "text-success mt-3 text-center fw-bold";
            startBtn.disabled = false;
            startBtn.innerText = "開始複習";
        } catch (error) {
            statusText.innerText = "❌ 檔案解析失敗，請確認工作表名稱。";
            statusText.className = "text-danger mt-3 text-center fw-bold";
        }
    };
    reader.readAsArrayBuffer(file);
});

// ==========================================
// 3. 抽題邏輯 (絕對保底機制 + 最大餘數法)
// ==========================================
function shuffleArray(arr) {
    let array = [...arr];
    for (let i = array.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [array[i], array[j]] = [array[j], array[i]];
    }
    return array;
}

function allocateQuestionsByRatio(validUnseen, requestedCount, lang, includeFB) {
    let weights = {};
    if (lang === 'MIX') {
        weights = { MC_ZH: 41.4, MC_EN: 4.6, TF_EN: 3 };
        if (includeFB) weights.FB_EN = 1;
    } else if (lang === 'ZH') {
        weights = { MC_ZH: 41.4 }; 
    } else if (lang === 'EN') {
        weights = { MC_EN: 4.6, TF_EN: 3 };
        if (includeFB) weights.FB_EN = 1;
    }

    let availableTypes = Object.keys(weights).filter(type => validUnseen.some(q => q.type === type));
    let totalWeight = availableTypes.reduce((sum, type) => sum + weights[type], 0);
    
    if (totalWeight === 0) return [];

    let allocation = {};
    availableTypes.forEach(type => allocation[type] = 0);
    let allocatedCount = 0;

    // 【新增】第 1 階段：絕對保底 (Minimum Guarantee)
    // 只要複習總題數大於題型種類數，強制每種至少 1 題
    if (requestedCount >= availableTypes.length) {
        availableTypes.forEach(type => {
            if (validUnseen.filter(q => q.type === type).length > allocation[type]) {
                allocation[type] = 1;
                allocatedCount++;
            }
        });
    }

    // 計算剩餘還需要抽幾題
    let remainingCount = requestedCount - allocatedCount;

    // 【新增】第 2 階段：剩下的配額依照比例進行「最大餘數法」
    if (remainingCount > 0) {
        let remainders = [];
        let propAllocated = 0;

        availableTypes.forEach(type => {
            let exact = (weights[type] / totalWeight) * remainingCount;
            let count = Math.floor(exact);
            
            // 確保不會抽超過該題型實際剩餘庫存
            let maxAvailable = validUnseen.filter(q => q.type === type).length - allocation[type];
            if (count > maxAvailable) count = maxAvailable; 
            
            allocation[type] += count;
            propAllocated += count;
            
            if (count < maxAvailable) {
                remainders.push({ type: type, rem: exact - count });
            }
        });

        remainders.sort((a, b) => b.rem - a.rem);

        // 將小數點零頭補給餘數最大的題型
        let rIndex = 0;
        let loopProtect = 0; 
        while (propAllocated < remainingCount && remainders.length > 0 && loopProtect < 100) {
            loopProtect++;
            let type = remainders[rIndex].type;
            let availableCount = validUnseen.filter(q => q.type === type).length;
            
            if (allocation[type] < availableCount) {
                allocation[type]++;
                propAllocated++;
            }
            
            remainders = remainders.filter(r => allocation[r.type] < validUnseen.filter(q => q.type === r.type).length);
            if (remainders.length > 0) rIndex = (rIndex + 1) % remainders.length;
        }
    }

    // 第 3 階段：從題庫中各自隨機抽出已計算好的數量
    let finalPool = [];
    availableTypes.forEach(type => {
        if (allocation[type] > 0) {
            let pool = validUnseen.filter(q => q.type === type);
            finalPool.push(...shuffleArray(pool).slice(0, allocation[type]));
        }
    });

    return finalPool;
}

startBtn.addEventListener('click', () => {
    localStorage.setItem('flashcard_settings', JSON.stringify({
        lang: langSelect.value,
        includeFB: fillInCheck.checked,
        qCount: document.getElementById('questionCount').value
    }));

    const lang = langSelect.value;
    const includeFB = fillInCheck.checked;
    const qCount = parseInt(document.getElementById('questionCount').value);

    let validQuestions = allQuestions.filter(q => {
        return ((lang === 'MIX') || (q.lang === lang)) && !(q.type === 'FB_EN' && !includeFB);
    });

    if (validQuestions.length === 0) {
        alert("在目前的設定下找不到任何題目！");
        return;
    }

    let currentWrongIds = Object.keys(wrongData);
    let validWrong = validQuestions.filter(q => currentWrongIds.includes(q.id));
    let numWrongToMix = 0;
    if (validWrong.length > 0 && Math.random() < 0.5) {
        numWrongToMix = Math.min(validWrong.length, Math.floor(Math.random() * 2) + 1);
    }

    let requestedBaseCount = qCount - numWrongToMix;
    let validUnseen = validQuestions.filter(q => unseenIds.includes(q.id));

    if (validUnseen.length < requestedBaseCount) {
        let validIds = validQuestions.map(q => q.id);
        unseenIds = [...new Set([...unseenIds, ...validIds])]; 
        validUnseen = validQuestions; 
        console.log("題目已跑完一輪，重新啟動循環！");
    }

    requestedBaseCount = Math.min(requestedBaseCount, validUnseen.length);

    let basePool = allocateQuestionsByRatio(validUnseen, requestedBaseCount, lang, includeFB);

    validWrong = validWrong.filter(wq => !basePool.some(bq => bq.id === wq.id));
    let mixedWrong = shuffleArray(validWrong).slice(0, numWrongToMix);

    currentQuizPool = shuffleArray([...basePool, ...mixedWrong]);
    
    let drawnIds = currentQuizPool.map(q => q.id);
    unseenIds = unseenIds.filter(id => !drawnIds.includes(id));
    saveData();

    document.getElementById('setupSection').style.display = 'none';
    document.getElementById('quizSection').style.display = 'block';
    currentIndex = 0;
    renderQuestion();
});

// ==========================================
// 4. 測驗與對錯判定
// ==========================================
function renderQuestion() {
    isAnswered = false;
    const q = currentQuizPool[currentIndex];
    
    document.getElementById('qAnswer').style.display = 'none';
    document.getElementById('qAnswer').innerHTML = '';
    document.getElementById('qTranslation').style.display = 'none';
    document.getElementById('qTranslation').innerText = '';
    document.getElementById('qExplanation').style.display = 'none';
    document.getElementById('qExplanation').innerHTML = '';
    revealBtn.style.display = 'none';
    nextBtn.style.display = 'none';

    document.getElementById('progressText').innerText = `進度: ${currentIndex + 1} / ${currentQuizPool.length}`;
    const badge = document.getElementById('qTypeBadge');
    badge.innerText = q.typeName;
    badge.className = `badge position-absolute top-0 start-0 m-3 fs-6 ${q.lang === 'ZH' ? 'bg-primary' : (q.type === 'FB_EN' ? 'bg-danger' : 'bg-warning text-dark')}`;
    document.getElementById('qText').innerText = q.question;

    const optionsList = document.getElementById('qOptions');
    optionsList.innerHTML = '';
    
    if (q.options && q.options.length > 0) {
        q.options.forEach(opt => {
            const li = document.createElement('li');
            li.className = 'option-item';
            li.innerText = opt;
            li.addEventListener('click', () => handleOptionClick(li, opt, q));
            optionsList.appendChild(li);
        });
    } else {
        revealBtn.style.display = 'block';
    }
}

function handleOptionClick(clickedLi, optionText, qInfo) {
    if (isAnswered) return;
    isAnswered = true;

    const allOptions = document.querySelectorAll('.option-item');
    allOptions.forEach(li => li.classList.add('locked'));

    const isCorrect = optionText.trim().toUpperCase().startsWith(qInfo.answer);

    if (isCorrect) {
        clickedLi.classList.add('option-correct');
        document.getElementById('qAnswer').innerHTML = `<span class="text-success">✅ 答對了！正確答案是 ${qInfo.answer}</span>`;
        if (wrongData[qInfo.id] !== undefined) {
            wrongData[qInfo.id] += 1;
            if (wrongData[qInfo.id] >= 2) delete wrongData[qInfo.id];
        }
    } else {
        clickedLi.classList.add('option-incorrect');
        document.getElementById('qAnswer').innerHTML = `<span class="text-danger">❌ 答錯了！正確答案是 ${qInfo.answer}</span>`;
        wrongData[qInfo.id] = 0;
        
        allOptions.forEach(li => {
            if (li.innerText.trim().toUpperCase().startsWith(qInfo.answer)) {
                li.classList.add('option-correct');
            }
        });
    }
    saveData();
    showExtrasAndNext(qInfo);
}

revealBtn.addEventListener('click', () => {
    if (isAnswered) return;
    isAnswered = true;
    revealBtn.style.display = 'none';
    
    const qInfo = currentQuizPool[currentIndex];
    
    document.getElementById('qAnswer').innerHTML = `
        <div class="mb-2 text-success">✅ 正確解答：${qInfo.answer}</div>
        <div id="selfGradeBox" class="mt-3 p-3 bg-light rounded border border-secondary border-opacity-25">
            <p class="fs-6 text-dark mb-2">請問您答案對嗎？</p>
            <button class="btn btn-outline-success btn-sm me-2" id="btnRight">✅ 我答對了</button>
            <button class="btn btn-outline-danger btn-sm" id="btnWrong">❌ 我答錯了</button>
        </div>
    `;
    document.getElementById('qAnswer').style.display = 'block';

    document.getElementById('btnRight').addEventListener('click', () => {
        if (wrongData[qInfo.id] !== undefined) {
            wrongData[qInfo.id] += 1;
            if (wrongData[qInfo.id] >= 2) delete wrongData[qInfo.id];
        }
        saveData();
        document.getElementById('selfGradeBox').style.display = 'none';
        showExtrasAndNext(qInfo);
    });

    document.getElementById('btnWrong').addEventListener('click', () => {
        wrongData[qInfo.id] = 0;
        saveData();
        document.getElementById('selfGradeBox').style.display = 'none';
        showExtrasAndNext(qInfo);
    });
});

function showExtrasAndNext(qInfo) {
    document.getElementById('qAnswer').style.display = 'block';
    if (qInfo.translation) {
        const transBox = document.getElementById('qTranslation');
        transBox.innerText = qInfo.translation;
        transBox.style.display = 'block';
    }
    if (qInfo.explanation) {
        const expBox = document.getElementById('qExplanation');
        expBox.innerHTML = `<strong>💡 解析：</strong><br>${qInfo.explanation}`;
        expBox.style.display = 'block';
    }
    nextBtn.style.display = 'inline-block';
    if (currentIndex === currentQuizPool.length - 1) {
        nextBtn.innerText = "完成複習 🎉";
        nextBtn.classList.replace('btn-primary', 'btn-success');
    }
}

nextBtn.addEventListener('click', () => {
    if (currentIndex < currentQuizPool.length - 1) {
        currentIndex++;
        renderQuestion();
    } else {
        alert("恭喜您完成本次複習！進度已自動儲存。");
        location.reload();
    }
});