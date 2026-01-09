const { app, BrowserWindow, ipcMain, dialog } = require('electron');
const path = require('path');
const XLSX = require('xlsx');
const fs = require('fs');

let mainWindow;

function createWindow() {
    mainWindow = new BrowserWindow({
        width: 1200,
        height: 800,
        webPreferences: {
            nodeIntegration: false,
            contextIsolation: true,
            preload: path.join(__dirname, 'preload.js')
        }
    });
    // 隱藏選單列 (可選)
    mainWindow.setMenuBarVisibility(false);
    mainWindow.loadFile('index.html');
}

app.whenReady().then(createWindow);

// ==========================================
// 資料結構
// ==========================================
let appState = {
    teachers: {}, 
    schedules: [] 
};

// ==========================================
// 工具函式
// ==========================================
function chineseToInt(s) {
    if (!s) return 0;
    s = s.toString().trim();
    const map = { '零': 0, '一': 1, '二': 2, '三': 3, '四': 4, '五': 5, '六': 6, '七': 7, '八': 8, '九': 9, '十': 10, '壹': 1, '貳': 2, '參': 3 };
    if (!isNaN(parseInt(s))) return parseInt(s);
    if (s.length === 1) return map[s] || 0;
    if (s.includes('十')) {
        let parts = s.split('十');
        let left = parts[0] ? map[parts[0]] : 1;
        let right = parts[1] ? map[parts[1]] : 0;
        return left * 10 + right;
    }
    let val = 0;
    for (let char of s) {
        if (map[char] !== undefined) val = val * 10 + map[char];
    }
    return val;
}

function normalizeSubject(raw, period) {
    let subj = raw;
    const map = { "國輔": "國文", "社輔": "社會", "英輔": "英語", "自輔": "自然", "數輔": "數學", "班輔": "班級輔導" };
    for (let k in map) { if (subj.includes(k)) subj = map[k]; }
    
    if (period === 8 || subj.includes("輔")) {
        if (subj.includes("國")) subj = "國文";
        else if (subj.includes("社")) subj = "社會";
        else if (subj.includes("英")) subj = "英語";
        else if (subj.includes("自")) subj = "自然";
        else if (subj.includes("數")) subj = "數學";
        else if (subj.includes("班")) subj = "班級輔導";
    }
    subj = subj.replace(/^(兼|特)\s*/, "").replace(/[^\u4e00-\u9fa5\s]+/g, "").trim();
    return subj || raw;
}

function getCellValue(worksheet, r, c) {
    const cellAddress = XLSX.utils.encode_cell({ r: r, c: c });
    const cell = worksheet[cellAddress];
    return cell ? cell.v.toString().trim() : "";
}

function normalizeGrade(g) {
    if(/[1一壹7七]/.test(g)) return g.match(/[7七]/) ? "七年" : "一年";
    if(/[2二貳8八]/.test(g)) return g.match(/[8八]/) ? "八年" : "二年";
    if(/[3三參9九]/.test(g)) return g.match(/[9九]/) ? "九年" : "三年";
    return "Unknown";
}

// ==========================================
// IPC 通訊
// ==========================================

ipcMain.handle('dialog:openFile', async () => {
    const { canceled, filePaths } = await dialog.showOpenDialog({
        properties: ['openFile', 'multiSelections'],
        filters: [{ name: 'Excel', extensions: ['xlsx', 'xls'] }]
    });
    return canceled ? [] : filePaths;
});

ipcMain.handle('import:guiren', async (event, filePaths) => {
    appState = { teachers: {}, schedules: [] };
    for (const filePath of filePaths) {
        const workbook = XLSX.readFile(filePath);
        workbook.SheetNames.forEach(sheetName => {
            const ws = workbook.Sheets[sheetName];
            const a1 = getCellValue(ws, 0, 0);
            if (!a1) return;
            
            let name = "", title = "";
            if (a1.includes(":") || a1.includes("：")) {
                const parts = a1.split(/[:：]/);
                title = parts[0].trim();
                name = parts[1] ? parts[1].trim() : "";
            } else {
                const match = a1.match(/([\u4e00-\u9fa5]{2,4})/);
                if (match) name = match[1];
            }
            if (name.length < 2) return;

            const base = chineseToInt(getCellValue(ws, 12, 2)) + chineseToInt(getCellValue(ws, 13, 2));
            const isAdmin = ["組長", "主任"].some(k => title.includes(k)) && !["導師", "專任"].some(k => title.includes(k));

            if (!appState.teachers[name]) appState.teachers[name] = { name, title, baseLoad: 0, isAdmin };
            appState.teachers[name].baseLoad += base;

            const colToDay = { 0: 5, 1: 4, 2: 3, 3: 2, 4: 1 };
            for (let r = 3; r <= 10; r++) {
                const period = r - 2;
                for (let c = 0; c <= 4; c++) {
                    const rawText = getCellValue(ws, r, c);
                    if (!rawText) continue;

                    const lines = rawText.split('\n').map(s => s.trim()).filter(s => s);
                    let subj = "", grade = "Unknown", cls = "";
                    const reFullClass = /([一二三七八九123789])年?([一二三四五六七八九十\d]+)班/;
                    const lastLine = lines[lines.length - 1];
                    const match = lastLine.match(reFullClass);
                    
                    if (match) {
                        grade = normalizeGrade(match[1]);
                        cls = chineseToInt(match[2]) + "班";
                        subj = lines.slice(0, -1).join(" ");
                    } else {
                        const reSimple = /([一二三四五六七八九十零壹貳參\d]+)班/;
                        let found = false;
                        for(let i = lines.length - 1; i >= 0; i--) {
                            const m = lines[i].match(reSimple);
                            if (m) {
                                cls = chineseToInt(m[1]) + "班";
                                const mGrade = lines[i].match(/([一二三七八九123789])年/);
                                if(mGrade) grade = normalizeGrade(mGrade[1]);
                                subj = lines.slice(0, i).join(" ");
                                found = true; break;
                            }
                        }
                        if (!found) subj = rawText.replace(/([一二三七八九])年?.+班/g, "");
                    }
                    subj = normalizeSubject(subj || lines[0], period);
                    appState.schedules.push({ teacher: name, day: colToDay[c], period, subject: subj, grade, className: cls, raw: rawText });
                }
            }
        });
    }
    return { count: Object.keys(appState.teachers).length, teachers: Object.keys(appState.teachers).sort() };
});

ipcMain.handle('import:xinhua', async (event, filePaths) => {
    appState = { teachers: {}, schedules: [] }; 
    for (const filePath of filePaths) {
        const workbook = XLSX.readFile(filePath);
        const sheetNames = workbook.SheetNames;
        for (let i = 0; i < sheetNames.length; i += 2) {
            const infoSheet = workbook.Sheets[sheetNames[i]];
            const schedSheet = (i + 1 < sheetNames.length) ? workbook.Sheets[sheetNames[i+1]] : null;
            let sheetTeachers = [];

            const checks = [{nr:0, nc:0, br:0, bc:2}, {nr:0, nc:4, br:0, bc:5}];
            checks.forEach(chk => {
                let rawName = getCellValue(infoSheet, chk.nr, chk.nc);
                if (rawName) {
                    const match = rawName.match(/([\u4e00-\u9fa5]{2,4})/);
                    const name = match ? match[1] : rawName;
                    const base = parseInt(getCellValue(infoSheet, chk.br, chk.bc)) || 0;
                    const title = (rawName.includes("組長") || rawName.includes("主任")) ? "行政" : "";
                    sheetTeachers.push({name, title, base});
                }
            });

            if (sheetTeachers.length === 0) {
                const reName = /([\u4e00-\u9fa5]{2,4})/;
                for(let r=0; r<4; r++) {
                    for(let c=0; c<20; c++) {
                        let val = getCellValue(infoSheet, r, c);
                        if(val && reName.test(val) && !val.includes("班級")) {
                             const name = val.match(reName)[1];
                             if(!sheetTeachers.some(t => t.name === name)) {
                                 let title = (val.includes("組長") || val.includes("主任")) ? "行政" : "";
                                 let base = 0;
                                 for(let cc = Math.max(0, c-3); cc <= c+3; cc++) {
                                     let b = parseInt(getCellValue(infoSheet, r, cc));
                                     if(!isNaN(b)) { base = b; break; }
                                 }
                                 sheetTeachers.push({name, title, base});
                             }
                        }
                    }
                    if(sheetTeachers.length > 0) break;
                }
            }

            if (schedSheet) {
                const blocks = [{r:1, c:1}, {r:1, c:9}];
                blocks.forEach((blk, idx) => {
                    if (idx >= sheetTeachers.length) return;
                    const t = sheetTeachers[idx];
                    if (!appState.teachers[t.name]) appState.teachers[t.name] = { name: t.name, title: t.title, baseLoad: 0, isAdmin: t.title.includes("行政") };
                    appState.teachers[t.name].baseLoad += t.base;

                    for(let rOff=0; rOff<8; rOff++) {
                        const period = rOff + 1;
                        for(let cOff=0; cOff<5; cOff++) {
                            const day = cOff + 1;
                            const raw = getCellValue(schedSheet, blk.r + rOff, blk.c + cOff);
                            if (!raw) continue;
                            let subj = raw.split(/\s+/)[0];
                            let grade = "Unknown", cls = "";
                            const m = raw.match(/([七八九789])年?(\d+班|\d+|\S+班)?/);
                            if (m) {
                                if(m[1].match(/[7七]/)) grade = "七年";
                                if(m[1].match(/[8八]/)) grade = "八年";
                                if(m[1].match(/[9九]/)) grade = "九年";
                                if(m[2]) {
                                    let num = parseInt(m[2].replace(/\D/g, ''));
                                    if(num > 100) num %= 100;
                                    cls = num + "班";
                                }
                            } else {
                                const mSimple = raw.match(/(\d+班)/);
                                if(mSimple) cls = mSimple[1];
                            }
                            subj = normalizeSubject(subj, period);
                            appState.schedules.push({ teacher: t.name, day, period, subject: subj, grade, className: cls, raw });
                        }
                    }
                });
            }
        }
    }
    return { count: Object.keys(appState.teachers).length, teachers: Object.keys(appState.teachers).sort() };
});

ipcMain.handle('algo:findSwaps', (event, { name, day, period }) => {
    const target = appState.schedules.find(s => s.teacher === name && s.day === day && s.period === period);
    if (!target) throw new Error("無排課");
    if (!isSwappable(target)) throw new Error("不可調");

    const mates = appState.schedules.filter(s => s.grade === target.grade && s.className === target.className);
    const busySet = new Set(appState.schedules.map(s => `${s.teacher}-${s.day}-${s.period}`));
    const myFree = [];
    const searchRange = (period === 8) ? [8] : [1,2,3,4,5,6,7];
    for(let d=1; d<=5; d++) for(let p of searchRange) if(!busySet.has(`${name}-${d}-${p}`)) myFree.push({d, p});

    const candidates = [];
    [...new Set(mates.map(s => s.teacher))].forEach(candName => {
        if(candName === name) return;
        const candSlots = mates.filter(s => s.teacher === candName);
        const swaps = [];
        candSlots.forEach(slot => {
            if(!searchRange.includes(slot.period)) return;
            if(!isSwappable(slot)) return;
            if(!myFree.some(f => f.d === slot.day && f.p === slot.period)) return;
            if(busySet.has(`${candName}-${day}-${period}`)) return;
            swaps.push(`週${slot.day}第${slot.period}(${slot.subject})`);
        });
        if(swaps.length > 0) {
            let score = 100 + Math.min(swaps.length, 5) * 5;
            let details = [];
            const tInfo = appState.teachers[candName];
            if(tInfo && tInfo.isAdmin) { score -= 30; details.push("行政(-30)"); }
            if(swaps.some(s => s.includes(target.subject))) { score += 50; details.push("同科(+50)"); }
            candidates.push({ name: candName, title: tInfo ? tInfo.title : "", score, swaps: swaps.join(", "), details: details.join(", ") });
        }
    });
    return candidates.sort((a, b) => b.score - a.score);
});

function isSwappable(s) {
    if(s.subject.includes("導師") && s.day === 1 && s.period === 1) return false;
    if(s.subject.includes("社團") || s.subject.includes("體育")) return false;
    return true;
}

ipcMain.handle('algo:getFree', (event, { day, period }) => {
    const busy = new Set(appState.schedules.filter(s => s.day === day && s.period === period).map(s => s.teacher));
    return Object.values(appState.teachers).filter(t => !busy.has(t.name)).sort((a,b) => a.name.localeCompare(b.name));
});

ipcMain.handle('algo:getSchedule', (event, { name, day }) => {
    return appState.schedules.filter(s => s.teacher === name && s.day === day).sort((a,b) => a.period - b.period);
});

ipcMain.handle('algo:getClasses', (event, { day, period }) => {
    const slots = appState.schedules.filter(s => s.grade !== "Unknown");
    const grades = [...new Set(slots.map(s => s.grade))].sort((a,b) => {
        const order = {"一年":1, "二年":2, "三年":3, "七年":7, "八年":8, "九年":9};
        return (order[a]||99) - (order[b]||99);
    });
    const result = [];
    grades.forEach(g => {
        const classNums = slots.filter(s => s.grade === g).map(s => parseInt(s.className.replace(/\D/g,'')) || 0);
        const maxC = Math.max(...classNums, 0);
        for(let c=1; c<=maxC; c++) {
            const entry = appState.schedules.find(s => s.day === day && s.period === period && s.grade === g && s.className === `${c}班`);
            result.push({
                grade: g, classNo: c,
                subject: entry ? entry.subject : "-",
                teacher: entry ? entry.teacher : "-"
            });
        }
    });
    return result;
});

// 🔥 新增功能：節數排名
ipcMain.handle('algo:getRank', (event, { day }) => {
    const counts = {};
    appState.schedules.filter(s => s.day === day).forEach(s => {
        counts[s.teacher] = (counts[s.teacher] || 0) + 1;
    });
    return Object.keys(counts).map(name => ({
        name, count: counts[name]
    })).sort((a, b) => b.count - a.count);
});

ipcMain.handle('json:export', async () => {
    const { filePath } = await dialog.showSaveDialog({ filters: [{ name: 'JSON', extensions: ['json'] }] });
    if(filePath) {
        fs.writeFileSync(filePath, JSON.stringify(appState));
        return "匯出成功";
    }
    return "取消";
});

ipcMain.handle('json:import', async () => {
    const { filePaths } = await dialog.showOpenDialog({ filters: [{ name: 'JSON', extensions: ['json'] }] });
    if(filePaths && filePaths[0]) {
        const data = JSON.parse(fs.readFileSync(filePaths[0]));
        appState = data;
        return { count: Object.keys(appState.teachers).length, teachers: Object.keys(appState.teachers).sort() };
    }
    return null;
});