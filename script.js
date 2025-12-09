// Basic Lotto Data Structure
let lottoHistory = [];
let generatedHistory = []; // Stores last 5 generated sets

document.addEventListener('DOMContentLoaded', () => {
    loadData();
    renderHistory();
    setupEventListeners();
});

function loadData() {
    let savedData = [];
    const saved = localStorage.getItem('lottoHistory');
    if (saved) {
        savedData = JSON.parse(saved);
    }

    // Initialize with External Data if available
    if (typeof LOADED_DATA !== 'undefined') {
        console.log("Merging Internal Excel Data... Items: " + LOADED_DATA.length);

        // Create a Map for deduplication (Key: Round)
        // Strat: LOADED_DATA is truth. LocalStorage adds ONLY if round > max(LOADED_DATA) or not present.
        const dataMap = new Map();

        // 1. Add All External Data
        LOADED_DATA.forEach(item => dataMap.set(item.round, item));

        // 2. Merge Local Data (Only if not conflict, or trust External??)
        // Let's trust External for history. Only add Local if it's a NEW round not in External.
        savedData.forEach(item => {
            if (!dataMap.has(item.round)) {
                dataMap.set(item.round, item);
            }
        });

        lottoHistory = Array.from(dataMap.values());
    } else {
        // No external data, just use saved or empty
        lottoHistory = savedData;
    }

    // Ensure sorted descending
    lottoHistory.sort((a, b) => b.round - a.round);

    // Save the merged result back to properly sync
    saveData();
}

function saveData() {
    localStorage.setItem('lottoHistory', JSON.stringify(lottoHistory));
    renderHistory();
}

function renderHistory() {
    const list = document.getElementById('history-list');
    list.innerHTML = '';

    // Performance optimization: Render only top 50 items for DOM speed
    const displayList = lottoHistory.slice(0, 50);

    displayList.forEach(item => {
        const li = document.createElement('li');
        li.className = 'history-item';

        let ballsHtml = '';
        item.numbers.forEach(num => {
            ballsHtml += `<div class="small-ball ${getBallColorClass(num)}">${num}</div>`;
        });
        ballsHtml += `<div class="small-ball bonus ${getBallColorClass(item.bonus)}">${item.bonus}</div>`;

        li.innerHTML = `
            <div class="round-info">${item.round}회<br><span style="font-size:0.7em">${item.date || ''}</span></div>
            <div class="winning-numbers">${ballsHtml}</div>
        `;
        list.appendChild(li);
    });
}

function getBallColorClass(num) {
    if (num <= 10) return 'ball-Range1';
    if (num <= 20) return 'ball-Range2';
    if (num <= 30) return 'ball-Range3';
    if (num <= 40) return 'ball-Range4';
    return 'ball-Range5';
}

function setupEventListeners() {
    document.getElementById('generate-btn').addEventListener('click', generateNumbers);

    // Modal controls
    const modal = document.getElementById('add-modal');
    document.getElementById('add-modal-btn').addEventListener('click', () => {
        modal.classList.remove('hidden');
        // Auto fill next round
        const maxRound = lottoHistory.length > 0 ? lottoHistory[0].round : 0;
        document.getElementById('input-round').value = maxRound + 1;
    });

    document.getElementById('cancel-add').addEventListener('click', () => {
        modal.classList.add('hidden');
    });

    document.getElementById('confirm-add').addEventListener('click', addNewRound);
}

function addNewRound() {
    const roundInput = document.getElementById('input-round');
    const ballInputs = document.querySelectorAll('.ball-input:not(.bonus-input)');
    const bonusInput = document.getElementById('input-bonus');

    const round = parseInt(roundInput.value);
    const numbers = Array.from(ballInputs).map(input => parseInt(input.value));
    const bonus = parseInt(bonusInput.value);

    // Basic Validation
    if (!round || numbers.some(isNaN) || isNaN(bonus)) {
        alert('모든 숫자를 올바르게 입력해주세요.');
        return;
    }

    // Add to history
    const newEntry = {
        round: round,
        numbers: numbers.sort((a, b) => a - b),
        bonus: bonus,
        date: new Date().toISOString().split('T')[0]
    };

    lottoHistory.unshift(newEntry); // Add to top
    saveData();

    // Close modal and clear
    document.getElementById('add-modal').classList.add('hidden');

    // Reset inputs
    roundInput.value = '';
    ballInputs.forEach(input => input.value = '');
    bonusInput.value = '';
}

function generateNumbers() {
    const mode = document.querySelector('input[name="algorithm"]:checked').value;
    const resultContainer = document.getElementById('prediction-result');

    let prediction = [];

    if (mode === 'trend') {
        prediction = generateTrendBased();
    } else if (mode === 'uniform') {
        prediction = generateUniformBased();
    } else {
        prediction = generatePatternBased();
    }

    // Sort result
    prediction.sort((a, b) => a - b);

    // Display Result
    resultContainer.innerHTML = '';
    prediction.forEach(num => {
        const ball = document.createElement('div');
        ball.className = `lotto-ball ${getBallColorClass(num)}`;
        ball.textContent = num;
        resultContainer.appendChild(ball);
    });

    // Add to Generation History
    addToGenHistory(prediction, mode);
}

function addToGenHistory(numbers, mode) {
    // Add to start
    generatedHistory.unshift({ numbers, mode });
    // Keep max 5
    if (generatedHistory.length > 5) {
        generatedHistory.pop();
    }
    renderGenHistory();
}

function renderGenHistory() {
    const section = document.getElementById('gen-history-section');
    const list = document.getElementById('gen-history-list');

    if (generatedHistory.length > 0) {
        section.style.display = 'block';
    }

    list.innerHTML = '';

    const modeNames = { 'trend': '추세', 'uniform': '균등', 'pattern': '패턴' };

    generatedHistory.forEach((item, index) => {
        const li = document.createElement('li');
        li.className = 'history-item';

        let ballsHtml = '';
        item.numbers.forEach(num => {
            ballsHtml += `<div class="small-ball ${getBallColorClass(num)}" style="width:28px;height:28px;font-size:0.8rem">${num}</div>`;
        });

        // Highlight the most recent (index 0)
        if (index === 0) {
            li.style.background = 'rgba(255,255,255,0.1)';
            li.style.borderRadius = '8px';
            li.style.padding = '10px';
        }

        li.innerHTML = `
            <div class="round-info" style="width:auto; margin-right:10px;">
                <span style="font-size:0.8rem; color:#aaa;">${modeNames[item.mode]}</span>
            </div>
            <div class="winning-numbers">${ballsHtml}</div>
        `;
        list.appendChild(li);
    });
}

// --- Algorithms Implementation ---

/**
 * Trend Analysis: Favors numbers that have appeared frequently in recent draws.
 */
function generateTrendBased() {
    const recentDraws = lottoHistory.slice(0, 100);
    const frequency = new Array(46).fill(0); // 1-45

    recentDraws.forEach(draw => {
        draw.numbers.forEach(num => frequency[num]++);
        frequency[draw.bonus]++;
    });

    const pool = [];
    for (let i = 1; i <= 45; i++) {
        const weight = frequency[i] + 1; // Base weight
        for (let w = 0; w < weight; w++) {
            pool.push(i);
        }
    }
    return drawFromPool(pool, 6);
}

/**
 * Uniform Distribution: Favors numbers that have appeared LESS frequently.
 */
function generateUniformBased() {
    const frequency = new Array(46).fill(0);
    lottoHistory.forEach(draw => {
        draw.numbers.forEach(num => frequency[num]++);
        frequency[draw.bonus]++;
    });

    const maxFreq = Math.max(...frequency.slice(1));
    const pool = [];
    for (let i = 1; i <= 45; i++) {
        const weight = (maxFreq - frequency[i]) + 1;
        for (let w = 0; w < weight; w++) {
            pool.push(i);
        }
    }
    return drawFromPool(pool, 6);
}

/**
 * Pattern Analysis: Generates random sets but filters them for realistic probabilities.
 */
function generatePatternBased() {
    let attempts = 0;
    while (attempts < 1000) {
        const set = generateRandomSet();
        if (isValidPattern(set)) {
            return set;
        }
        attempts++;
    }
    return generateRandomSet();
}

function drawFromPool(pool, count) {
    const selected = new Set();
    let safety = 0;
    while (selected.size < count && safety < 1000) {
        const randomIndex = Math.floor(Math.random() * pool.length);
        selected.add(pool[randomIndex]);
        safety++;
    }
    while (selected.size < count) {
        selected.add(Math.floor(Math.random() * 45) + 1);
    }
    return Array.from(selected);
}

function generateRandomSet() {
    const set = new Set();
    while (set.size < 6) {
        set.add(Math.floor(Math.random() * 45) + 1);
    }
    return Array.from(set).sort((a, b) => a - b);
}

function isValidPattern(numbers) {
    // 1. Sum Check
    const sum = numbers.reduce((a, b) => a + b, 0);
    if (sum < 100 || sum > 175) return false;

    // 2. Odd/Even Ratio
    const oddCount = numbers.filter(n => n % 2 !== 0).length;
    if (oddCount < 2 || oddCount > 4) return false;

    // 3. Consecutive Numbers
    let consecutiveCount = 0;
    for (let i = 0; i < numbers.length - 1; i++) {
        if (numbers[i + 1] === numbers[i] + 1) {
            consecutiveCount++;
            if (consecutiveCount >= 2) return false;
        } else {
            consecutiveCount = 0;
        }
    }
    return true;
}
