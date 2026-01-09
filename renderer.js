// 初始化下拉選單
const days = [1, 2, 3, 4, 5];
const periods = [1, 2, 3, 4, 5, 6, 7, 8];

function initSelects() {
    // 🔥 加入 'rank'
    ['swap', 'free', 'sch', 'cls', 'rank'].forEach(prefix => {
        const dSel = document.getElementById(`${prefix}-day`);
        if(dSel) days.forEach(d => dSel.innerHTML += `<option value="${d}">週 ${d}</option>`);
        
        const pSel = document.getElementById(`${prefix}-period`);
        if(pSel) periods.forEach(p => pSel.innerHTML += `<option value="${p}">第 ${p} 節</option>`);
    });
}
initSelects();

// Tab 切換
document.querySelectorAll('.tab').forEach(t => {
    t.addEventListener('click', () => {
        document.querySelectorAll('.tab').forEach(x => x.classList.remove('active'));
        document.querySelectorAll('.view').forEach(x => x.classList.remove('active'));
        t.classList.add('active');
        document.getElementById(`view-${t.dataset.target}`).classList.add('active');
    });
});

// 更新老師選單
function updateTeachers(list) {
    const selects = ['swap-teacher', 'sch-teacher'];
    selects.forEach(id => {
        const el = document.getElementById(id);
        el.innerHTML = "";
        list.forEach(name => el.innerHTML += `<option value="${name}">${name}</option>`);
    });
}

function makeTable(data, cols) {
    if(!data || data.length === 0) return '<p>無資料</p>';
    let html = '<table><thead><tr>';
    cols.forEach(c => html += `<th>${c.name}</th>`);
    html += '</tr></thead><tbody>';
    data.forEach(row => {
        html += '<tr>';
        cols.forEach(c => html += `<td>${row[c.key] || ''}</td>`);
        html += '</tr>';
    });
    return html + '</tbody></table>';
}

// 事件綁定
document.getElementById('btn-guiren').onclick = async () => {
    const paths = await window.api.openFile();
    if(paths.length) {
        const res = await window.api.loadGuiren(paths);
        document.getElementById('status').innerText = `歸仁匯入完成: ${res.count} 位老師`;
        updateTeachers(res.teachers);
    }
};

document.getElementById('btn-xinhua').onclick = async () => {
    const paths = await window.api.openFile();
    if(paths.length) {
        const res = await window.api.loadXinhua(paths);
        document.getElementById('status').innerText = `新化匯入完成: ${res.count} 位老師`;
        updateTeachers(res.teachers);
    }
};

document.getElementById('btn-import-json').onclick = async () => {
    const res = await window.api.importJson();
    if(res) {
        document.getElementById('status').innerText = `JSON 匯入完成: ${res.count} 位老師`;
        updateTeachers(res.teachers);
    }
};

document.getElementById('btn-export-json').onclick = async () => {
    const msg = await window.api.exportJson();
    alert(msg);
};

// 功能執行
document.getElementById('btn-do-swap').onclick = async () => {
    const name = document.getElementById('swap-teacher').value;
    const day = parseInt(document.getElementById('swap-day').value);
    const period = parseInt(document.getElementById('swap-period').value);
    try {
        const res = await window.api.findSwaps({name, day, period});
        document.getElementById('res-swap').innerHTML = makeTable(res, [
            {name:'教師', key:'name'}, {name:'職稱', key:'title'}, {name:'分數', key:'score'}, {name:'方案', key:'swaps'}, {name:'說明', key:'details'}
        ]);
    } catch(e) { alert(e.message); }
};

document.getElementById('btn-do-free').onclick = async () => {
    const day = parseInt(document.getElementById('free-day').value);
    const period = parseInt(document.getElementById('free-period').value);
    const res = await window.api.getFree({day, period});
    document.getElementById('res-free').innerHTML = makeTable(res, [
        {name:'教師', key:'name'}, {name:'職稱', key:'title'}, {name:'基本節數', key:'baseLoad'}
    ]);
};

document.getElementById('btn-do-sch').onclick = async () => {
    const name = document.getElementById('sch-teacher').value;
    const day = parseInt(document.getElementById('sch-day').value);
    const res = await window.api.getSchedule({name, day});
    document.getElementById('res-sch').innerHTML = makeTable(res, [
        {name:'節次', key:'period'}, {name:'科目', key:'subject'}, {name:'年級', key:'grade'}, {name:'班級', key:'className'}
    ]);
};

document.getElementById('btn-do-cls').onclick = async () => {
    const day = parseInt(document.getElementById('cls-day').value);
    const period = parseInt(document.getElementById('cls-period').value);
    const res = await window.api.getClasses({day, period});
    document.getElementById('res-cls').innerHTML = makeTable(res, [
        {name:'年級', key:'grade'}, {name:'班級', key:'classNo'}, {name:'科目', key:'subject'}, {name:'教師', key:'teacher'}
    ]);
};

// 🔥 新增排名按鈕事件
document.getElementById('btn-do-rank').onclick = async () => {
    const day = parseInt(document.getElementById('rank-day').value);
    const res = await window.api.getRank({day});
    document.getElementById('res-rank').innerHTML = makeTable(res, [
        {name:'教師', key:'name'}, {name:'當日節數', key:'count'}
    ]);
};