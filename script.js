let metrikaRawRows = [];
let dspAppMap = new Map();
let currentAggregated = {}; 

// Глобальные переменные для хранения динамических индексов колонок Метрики
let metrikaIndices = { source: 0, term: -1, campaign: -1, content: -1, medium: -1, visits: -1, users: -1, bounce: -1, depth: -1, time: -1, robots: -1 };

document.getElementById('metrikaFile').addEventListener('change', (e) => loadExcelOrCsv(e, 'metrika'));
document.getElementById('dspFile').addEventListener('change', (e) => loadExcelOrCsv(e, 'dsp'));
document.getElementById('processBtn').addEventListener('click', processData);
document.getElementById('clearBtn').addEventListener('click', clearAll);

document.querySelectorAll('.file-status').forEach(statusDiv => {
    statusDiv.addEventListener('click', () => {
        document.getElementById(statusDiv.id.replace('Status', 'File')).click();
    });
});

function copyText(areaId) {
    const textarea = document.getElementById(areaId);
    if (!textarea || !textarea.value) {
        alert("Нет данных для копирования!");
        return;
    }
    textarea.select();
    navigator.clipboard.writeText(textarea.value);
    
    const btn = event.target;
    const oldText = btn.textContent;
    btn.textContent = "✓ Скопировано";
    btn.style.background = "#dcfce7";
    setTimeout(() => {
        btn.textContent = oldText;
        btn.style.background = "#f1f5f9";
    }, 1200);
}

function filterMetrikaRows(matrix) {
    const userSource = String(document.getElementById('sourceValue').value || 'byyd').toLowerCase().trim();
    
    return matrix.filter(row => {
        if (!row || row.length === 0) return false;
        const firstCell = String(row[metrikaIndices.source] || '').toLowerCase();
        
        return firstCell.includes(userSource) && 
              !firstCell.includes('итого') && 
              !firstCell.includes('source');
    });
}

function loadExcelOrCsv(event, type) {
    const file = event.target.files[0];
    if (!file) return;

    const statusEl = document.getElementById(`${type}Status`);
    statusEl.textContent = "Чтение файла...";
    statusEl.className = "file-status";

    const reader = new FileReader();
    const isExcel = file.name.endsWith('.xlsx') || file.name.endsWith('.xls');

    if (isExcel) {
        reader.readAsArrayBuffer(file);
    } else {
        reader.readAsText(file, 'UTF-8');
    }

    reader.onload = function(e) {
        try {
            let rows = [];
            if (isExcel) {
                const data = new Uint8Array(e.target.result);
                const workbook = XLSX.read(data, { type: 'array' });
                const sheet = workbook.Sheets[workbook.SheetNames[0]];
                const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1 });
                
                if (type === 'metrika') {
                    let headerIdx = matrix.findIndex(row => {
                        const hasUTM = row.some(c => String(c).toLowerCase().includes('utm'));
                        const hasMetric = row.some(c => {
                            const s = String(c).toLowerCase().trim();
                            return s === 'визиты' || s === 'visits' || s === 'посетители' || s === 'users';
                        });
                        return hasUTM && hasMetric;
                    });

                    if (headerIdx === -1) {
                        headerIdx = matrix.findIndex(row => row.some(cell => String(cell).includes('UTM Source') || String(cell).includes('Визиты')));
                        if (headerIdx === -1) headerIdx = 0;
                    }
                    
                    const headerRow = matrix[headerIdx].map(h => String(h || '').trim().toLowerCase());
                    
                    metrikaIndices.source = headerRow.findIndex(h => h.includes('source')) !== -1 ? headerRow.findIndex(h => h.includes('source')) : 0;
                    metrikaIndices.term = headerRow.findIndex(h => h.includes('term'));
                    metrikaIndices.campaign = headerRow.findIndex(h => h.includes('campaign'));
                    metrikaIndices.content = headerRow.findIndex(h => h.includes('content'));
                    metrikaIndices.medium = headerRow.findIndex(h => h.includes('medium'));
                    metrikaIndices.visits = headerRow.findIndex(h => h.includes('визит'));
                    metrikaIndices.users = headerRow.findIndex(h => h.includes('посетит'));
                    metrikaIndices.bounce = headerRow.findIndex(h => h.includes('отказ'));
                    metrikaIndices.depth = headerRow.findIndex(h => h.includes('глубин'));
                    metrikaIndices.time = headerRow.findIndex(h => h.includes('время'));
                    metrikaIndices.robots = headerRow.findIndex(h => h.includes('робот'));

                    // Протяжка объединенных ячеек (Forward Fill)
                    let lastVals = {};
                    for (let i = headerIdx + 1; i < matrix.length; i++) {
                        let row = matrix[i];
                        if (!row || row.length === 0) continue;
                        
                        let firstCellStr = String(row[metrikaIndices.source] || '').toLowerCase();
                        if (firstCellStr.includes('итого')) continue;

                        let colsToFill = [
                            metrikaIndices.source, 
                            metrikaIndices.campaign, 
                            metrikaIndices.content, 
                            metrikaIndices.term, 
                            metrikaIndices.medium
                        ];

                        colsToFill.forEach(idx => {
                            if (idx !== -1) {
                                let val = String(row[idx] || '').trim();
                                if (val !== '') {
                                    lastVals[idx] = val;
                                } else if (lastVals[idx]) {
                                    row[idx] = lastVals[idx];
                                }
                            }
                        });
                    }

                    window.allMetrikaMatrix = matrix; 
                    const tempFiltered = filterMetrikaRows(matrix);
                    statusEl.textContent = `✓ Метрика загружена (${tempFiltered.length} строк)`;
                } else {
                    const headers = matrix[0].map(h => String(h || '').trim());
                    const dataRows = matrix.slice(1);
                    rows = dataRows.map(r => {
                        let obj = {};
                        headers.forEach((h, idx) => { if(h) obj[h] = r[idx]; });
                        return obj;
                    });
                }
            } else {
                rows = parseCSV(e.target.result);
            }

            if (type === 'dsp') {
                dspAppMap.clear();
                rows.forEach(r => {
                    const appIdKey = Object.keys(r).find(k => {
                        const cleanKey = k.toUpperCase().replace(/[^A-Z0-9]/g, '');
                        return cleanKey.includes('APPID') || cleanKey.includes('BUNDLEID') || cleanKey === 'ID';
                    });
                    
                    const appId = appIdKey ? r[appIdKey] : null;
                    
                    if (appId) {
                        const nameKey = Object.keys(r).find(k => k.includes('Name') || k.includes('Название')) || 'Name';
                        const bundleKey = Object.keys(r).find(k => k.includes('Bundle') || k.includes('Пакет')) || 'Bundle';
                        const clicksKey = Object.keys(r).find(k => {
                            const ck = k.toLowerCase().trim();
                            return ck === 'clicks' || ck === 'клики' || ck.includes('click');
                        });
                        
                        const cleanId = String(appId).trim();
                        const lowerId = cleanId.toLowerCase();
                        const rowClicks = clicksKey ? (parseInt(String(r[clicksKey]).replace(/\s+/g, ''), 10) || 0) : 0;

                        if (dspAppMap.has(lowerId)) {
                            // Если приложение встречается в нескольких строках DSP, суммируем клики
                            const existing = dspAppMap.get(lowerId);
                            existing.clicks += rowClicks;
                        } else {
                            dspAppMap.set(lowerId, {
                                originalId: cleanId,
                                name: r[nameKey] || 'Без названия',
                                bundle: r[bundleKey] || '',
                                clicks: rowClicks
                            });
                        }
                    }
                });
                statusEl.textContent = `✓ DSP: ${dspAppMap.size} приложений`;
            }

            statusEl.classList.add('loaded');
            
            if ((window.allMetrikaMatrix && window.allMetrikaMatrix.length > 0) && dspAppMap.size > 0) {
                const btn = document.getElementById('processBtn');
                btn.disabled = false;
                btn.textContent = "Рассчитать и оптимизировать";
            }

        } catch (err) {
            console.error(err);
            statusEl.textContent = "Ошибка структуры файла";
            statusEl.className = "file-status text-danger";
        }
    };
}

function parseCSV(text) {
    const lines = text.split('\n').map(l => l.trim()).filter(l => l);
    if (lines.length === 0) return [];
    const delimiter = lines[0].includes(';') ? ';' : ',';
    const headers = lines[0].split(delimiter).map(h => h.replace(/^"|"$/g, '').trim());
    return lines.slice(1).map(line => {
        const values = line.split(delimiter).map(v => v.replace(/^"|"$/g, '').trim());
        let obj = {};
        headers.forEach((h, i) => { obj[h] = values[i] || ''; });
        return obj;
    });
}

function parseTimeToSeconds(val) {
    if (!val) return 0;
    const parts = String(val).split(':').map(Number);
    if (parts.length === 3) {
        return (parts[0] * 3600) + (parts[1] * 60) + parts[2];
    } else if (parts.length === 2) {
        return (parts[0] * 60) + parts[1];
    }
    return parseFloat(val) || 0;
}

function findAppIdInMetrikaRow(row, locationSetting) {
    let indicesToSearch = [];
    
    if (locationSetting === 'auto') {
        if (metrikaIndices.term !== -1) indicesToSearch.push(metrikaIndices.term);
        if (metrikaIndices.campaign !== -1) indicesToSearch.push(metrikaIndices.campaign);
        if (metrikaIndices.content !== -1) indicesToSearch.push(metrikaIndices.content);
        if (metrikaIndices.medium !== -1) indicesToSearch.push(metrikaIndices.medium);
    } else {
        if (locationSetting === 'UTM Term' && metrikaIndices.term !== -1) indicesToSearch.push(metrikaIndices.term);
        else if (locationSetting === 'UTM Campaign' && metrikaIndices.campaign !== -1) indicesToSearch.push(metrikaIndices.campaign);
        else if (locationSetting === 'UTM Content' && metrikaIndices.content !== -1) indicesToSearch.push(metrikaIndices.content);
        else if (locationSetting === 'UTM Medium' && metrikaIndices.medium !== -1) indicesToSearch.push(metrikaIndices.medium);
    }

    const paramMap = {
        [metrikaIndices.term]: 'utm_term',
        [metrikaIndices.campaign]: 'utm_campaign',
        [metrikaIndices.content]: 'utm_content',
        [metrikaIndices.medium]: 'utm_medium'
    };

    for (let idx of indicesToSearch) {
        let val = String(row[idx] || '').trim();
        if (!val) continue;

        const targetParam = paramMap[idx];
        if (targetParam && (val.includes('?') || val.includes('&') || val.includes('http'))) {
            try {
                const urlString = val.startsWith('http') ? val : 'http://fake.com' + (val.startsWith('/') ? '' : '/') + val;
                const urlObj = new URL(urlString);
                const paramValue = urlObj.searchParams.get(targetParam);
                if (paramValue) {
                    val = paramValue.trim();
                }
            } catch (e) {
                const regex = new RegExp(`[?&]${targetParam}=([^&]+)`);
                const match = val.match(regex);
                if (match) {
                    val = decodeURIComponent(match[1]).trim();
                }
            }
        }

        let lowerVal = val.toLowerCase();
        
        if (dspAppMap.has(lowerVal)) {
            return dspAppMap.get(lowerVal).originalId;
        }

        if (lowerVal.includes('_')) {
            const pieces = lowerVal.split('_');
            for (let i = pieces.length - 1; i >= 0; i--) {
                const cleanPiece = pieces[i].trim();
                if (dspAppMap.has(cleanPiece)) {
                    return dspAppMap.get(cleanPiece).originalId;
                }
            }
        }

        for (let [dspKey, dspData] of dspAppMap.entries()) {
            if (dspKey.length > 4 && lowerVal.includes(dspKey)) {
                return dspData.originalId;
            }
        }
    }
    return null;
}

function processData() {
    if (!window.allMetrikaMatrix || window.allMetrikaMatrix.length === 0) return;

    const locationSetting = document.getElementById('appIdLocation').value;
    const filteredRows = filterMetrikaRows(window.allMetrikaMatrix);
    
    document.getElementById('metrikaStatus').textContent = `✓ Метрика: ${filteredRows.length} строк`;

    if (filteredRows.length === 0) {
        alert("Строк с таким источником (Source) в Метрике не найдено!");
        return;
    }

    currentAggregated = {};

    filteredRows.forEach(row => {
        const appId = findAppIdInMetrikaRow(row, locationSetting);
        if (!appId) return;

        const visits = metrikaIndices.visits !== -1 ? (parseInt(row[metrikaIndices.visits]) || 0) : 0;
        const users = metrikaIndices.users !== -1 ? (parseInt(row[metrikaIndices.users]) || 0) : 0;
        
        const bounceVal = metrikaIndices.bounce !== -1 ? row[metrikaIndices.bounce] : 0;
        const bouncePct = (parseFloat(bounceVal) || 0) * (String(bounceVal).includes('%') ? 1 : 100);
        
        const depth = metrikaIndices.depth !== -1 ? (parseFloat(row[metrikaIndices.depth]) || 0) : 0;
        const timeSec = metrikaIndices.time !== -1 ? parseTimeToSeconds(row[metrikaIndices.time]) : 0;
        
        const robotsVal = metrikaIndices.robots !== -1 ? row[metrikaIndices.robots] : 0;
        const robotsPct = (parseFloat(robotsVal) || 0) * (String(robotsVal).includes('%') ? 1 : 100);

        if (!currentAggregated[appId]) {
            currentAggregated[appId] = { visits: 0, users: 0, totalBounce: 0, totalDepth: 0, totalTimeSec: 0, totalRobots: 0 };
        }

        currentAggregated[appId].visits += visits;
        currentAggregated[appId].users += users;
        currentAggregated[appId].totalBounce += (bouncePct * visits);
        currentAggregated[appId].totalDepth += (depth * visits);
        currentAggregated[appId].totalTimeSec += (timeSec * visits);
        currentAggregated[appId].totalRobots += (robotsPct * visits);
    });

    document.getElementById('clearBtn').style.display = 'block';
    renderTable();
}

function renderTable() {
    const tbody = document.querySelector('#resultTable tbody');
    tbody.innerHTML = '';

    const planClickToVisitInput = document.getElementById('minClickToVisit').value;
    const planBounceInput = document.getElementById('maxBounce').value;
    const planDepthInput = document.getElementById('minDepth').value;
    const planTimeInput = document.getElementById('minTime').value;
    const planMaxTimeInput = document.getElementById('maxTime').value;
    const planRobotsInput = document.getElementById('maxRobots').value;

    const minClickToVisit = parseFloat(planClickToVisitInput) || 0;
    const maxBounce = parseFloat(planBounceInput);
    const minDepth = parseFloat(planDepthInput);
    const minTimeSec = parseTimeToSeconds(planTimeInput);
    const maxTimeSec = parseTimeToSeconds(planMaxTimeInput);
    const maxRobots = parseFloat(planRobotsInput);

    let whiteList = [];
    let whiteBundles = [];
    let blackList = [];
    let blackBundles = [];
    let totalCount = 0;

    for (let appId in currentAggregated) {
        const data = currentAggregated[appId];
        if (data.visits === 0) continue;

        totalCount++;

        const appMeta = dspAppMap.get(appId.toLowerCase()) || { name: 'Неизвестно', bundle: '', clicks: 0 };
        const clicks = appMeta.clicks || 0;

        // Расчет дохождения из кликов в визиты (%)
        const hasClicks = clicks > 0;
        const clickToVisitPct = hasClicks ? Math.round((data.visits / clicks) * 1000) / 10 : null;
        const isClickToVisitOk = hasClicks ? (clickToVisitPct >= minClickToVisit) : true;

        const finalBounce = Math.round(data.totalBounce / data.visits);
        const finalDepth = Math.round((data.totalDepth / data.visits) * 100) / 100;
        const finalRobots = Math.round((data.totalRobots / data.visits) * 10) / 10;
        const finalTimeSec = Math.round(data.totalTimeSec / data.visits);

        const m = String(Math.floor(finalTimeSec / 60)).padStart(2, '0');
        const s = String(finalTimeSec % 60).padStart(2, '0');
        const finalTimeStr = `${m}:${s}`;

        const isBounceOk = finalBounce <= maxBounce;
        const isDepthOk = finalDepth >= minDepth;
        const isTimeOk = finalTimeSec >= minTimeSec && finalTimeSec <= maxTimeSec;
        const isRobotsOk = finalRobots <= maxRobots;

        const isPassed = isClickToVisitOk && isBounceOk && isDepthOk && isTimeOk && isRobotsOk;

        if (isPassed) {
            whiteList.push(appId);
            if (appMeta.bundle) whiteBundles.push(appMeta.bundle);
        } else {
            blackList.push(appId);
            if (appMeta.bundle) blackBundles.push(appMeta.bundle);
        }

        const tr = document.createElement('tr');
        tr.innerHTML = `
            <td>
                <strong>${appMeta.name}</strong>
                <span class="app-meta">ID: ${appId} | ${appMeta.bundle || '—'}</span>
            </td>
            <td class="text-center">${hasClicks ? clicks : '—'}</td>
            <td class="text-center">${data.visits}</td>
            <td class="${hasClicks ? (isClickToVisitOk ? 'text-success' : 'text-danger') : ''} text-center">
                <strong>${hasClicks ? clickToVisitPct + '%' : '—'}</strong>
            </td>
            <td class="plan-td text-center">≥ ${planClickToVisitInput}%</td>
            <td class="text-center">${metrikaIndices.users !== -1 ? data.users : '—'}</td>
            <td class="${isBounceOk ? 'text-success' : 'text-danger'} text-center"><strong>${finalBounce}%</strong></td>
            <td class="plan-td text-center">${planBounceInput}%</td>
            <td class="${isDepthOk ? 'text-success' : 'text-danger'} text-center"><strong>${finalDepth}</strong></td>
            <td class="plan-td text-center">${planDepthInput}</td>
            <td class="${isTimeOk ? 'text-success' : 'text-danger'} text-center"><strong>${finalTimeStr}</strong></td>
            <td class="plan-td text-center">${planTimeInput} - ${planMaxTimeInput}</td>
            <td class="${isRobotsOk ? 'text-success' : 'text-danger'} text-center"><strong>${finalRobots}%</strong></td>
            <td class="plan-td text-center">${planRobotsInput}%</td>
            <td style="text-align: center;">
                <div style="display: flex; align-items: center; justify-content: center;">
                    <span class="badge ${isPassed ? 'badge-success' : 'badge-danger'}">${isPassed ? 'White' : 'Black'}</span>
                    <button class="remove-btn" onclick="removeApp('${appId}')" title="Удалить приложение">✖</button>
                </div>
            </td>
        `;
        tbody.appendChild(tr);
    }

    if (totalCount === 0) {
        tbody.innerHTML = `<tr><td colspan="15" style="text-align: center; padding: 30px; color: var(--danger);">Нет данных для отображения. Проверьте настройки или файлы.</td></tr>`;
    }

    document.getElementById('statTotal').textContent = totalCount;
    document.getElementById('statWhite').textContent = whiteList.length;
    document.getElementById('statBlack').textContent = blackList.length;

    document.getElementById('whiteListArea').value = whiteList.join('\n');
    document.getElementById('whiteBundleArea').value = whiteBundles.join('\n');
    document.getElementById('blackListArea').value = blackList.join('\n');
    document.getElementById('blackBundleArea').value = blackBundles.join('\n');
}

window.removeApp = function(appId) {
    if (currentAggregated[appId]) {
        delete currentAggregated[appId];
        renderTable();
    }
};

function clearAll() {
    document.getElementById('metrikaFile').value = '';
    document.getElementById('dspFile').value = '';
    window.allMetrikaMatrix = [];
    dspAppMap.clear();
    currentAggregated = {};
    
    document.getElementById('metrikaStatus').textContent = 'Выбрать файл Метрики';
    document.getElementById('metrikaStatus').className = 'file-status';
    document.getElementById('dspStatus').textContent = 'Выбрать файл DSP';
    document.getElementById('dspStatus').className = 'file-status';
    
    document.getElementById('processBtn').disabled = true;
    document.getElementById('clearBtn').style.display = 'none';
    
    document.querySelector('#resultTable tbody').innerHTML = `<tr><td colspan="15" class="empty-state">Загрузите файлы Метрики и DSP платформы для отображения детального аналитического отчета.</td></tr>`;
    document.getElementById('whiteListArea').value = '';
    document.getElementById('whiteBundleArea').value = '';
    document.getElementById('blackListArea').value = '';
    document.getElementById('blackBundleArea').value = '';
    
    document.getElementById('statTotal').textContent = '0';
    document.getElementById('statWhite').textContent = '0';
    document.getElementById('statBlack').textContent = '0';
}
