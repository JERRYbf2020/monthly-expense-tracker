// 載入支出資料從 localStorage
function loadExpenses() {
    const expenses = JSON.parse(localStorage.getItem('expenses')) || [];
    return expenses;
}

// 儲存支出資料到 localStorage
function saveExpenses(expenses) {
    localStorage.setItem('expenses', JSON.stringify(expenses));
}

// 顯示支出清單
function displayExpenses() {
    const expenses = loadExpenses();
    const expenseList = document.getElementById('expenseList');
    expenseList.innerHTML = '';
    let total = 0;
    
    expenses.forEach((expense, index) => {
        const row = document.createElement('tr');
        const notesDisplay = expense.notes ? expense.notes : '--';
        row.innerHTML = `
            <td>${expense.name}</td>
            <td>${expense.amount} 元</td>
            <td class="notes-cell">${notesDisplay}</td>
            <td><button class="edit-btn" onclick="startEdit(${index})">修改</button> <button class="delete-btn" onclick="deleteExpense(${index})">刪除</button></td>
        `;
        row.draggable = true;
        expenseList.appendChild(row);
        total += parseFloat(expense.amount);
    });
    
    document.getElementById('totalAmount').textContent = total.toFixed(2);
    bindDragEvents();
}

// 添加支出
function addExpense(event) {
    event.preventDefault();
    
    const name = document.getElementById('itemName').value.trim();
    const amountInput = document.getElementById('itemAmount');
    const amount = parseFloat(amountInput.value);
    
    if (!name || isNaN(amount) || amount <= 0) {
        alert('請輸入有效的項目名稱和金額');
        return;
    }

    const notesInput = document.getElementById('itemNotes');
    const notes = notesInput.value.trim();

    const expense = { name, amount, notes };

    const expenses = loadExpenses();
    expenses.push(expense);
    saveExpenses(expenses);

    displayExpenses();

    // 清空表單
    document.getElementById('itemName').value = '';
    amountInput.value = '';
    notesInput.value = '';
}

// 刪除支出
function deleteExpense(index) {
    if (confirm('確定要刪除這筆支出嗎？')) {
        const expenses = loadExpenses();
        expenses.splice(index, 1);
        saveExpenses(expenses);
        displayExpenses();
    }
}

// 開始編輯支出
function startEdit(index) {
    const expenses = loadExpenses();
    const expense = expenses[index];
    currentEditIndex = index;

    // 填充Modal字段
    document.getElementById('modalName').value = expense.name;
    document.getElementById('modalAmount').value = expense.amount;
    document.getElementById('modalNotes').value = expense.notes || '';

    // 顯示Modal
    document.getElementById('editModal').style.display = 'block';
}

// 儲存編輯
function saveEdit(index) {
    const expenseList = document.getElementById('expenseList');
    const row = expenseList.rows[index];

    const name = row.cells[0].querySelector('input').value.trim();
    const amount = parseFloat(row.cells[1].querySelector('input').value);
    const date = row.cells[2].querySelector('input').value;

    if (!name || isNaN(amount) || amount <= 0) {
        alert('請輸入有效的項目名稱和金額');
        return;
    }

    const expenses = loadExpenses();
    expenses[index] = { name, amount, date };
    saveExpenses(expenses);
    displayExpenses();
}

// 取消編輯
function cancelEdit() {
    displayExpenses();
}

// 編輯相關變數
let currentEditIndex = null;

// 拖曳事件處理變數
let draggedIndex = null;

// 綁定拖曳事件
function bindDragEvents() {
    const tbody = document.getElementById('expenseList');
    tbody.addEventListener('dragstart', handleDragStart);
    tbody.addEventListener('dragend', handleDragEnd);
    tbody.addEventListener('dragover', handleDragOver);
    tbody.addEventListener('dragleave', handleDragLeave);
    tbody.addEventListener('drop', handleDrop);
    tbody.addEventListener('click', handleRowClick);
}

// 拖曳開始
function handleDragStart(event) {
    if (!event.target.closest('tr').draggable) return;
    const tr = event.target.closest('tr');
    draggedIndex = Array.from(tr.closest('tbody').children).indexOf(tr);
    event.dataTransfer.effectAllowed = 'move';
    event.dataTransfer.setData('application/json', JSON.stringify({ index: draggedIndex }));
    tr.classList.add('dragging');
}

// 拖曳結束
function handleDragEnd(event) {
    const tr = event.target.closest('tr');
    tr.classList.remove('dragging');
}

// 拖曳經過
function handleDragOver(event) {
    event.preventDefault();
    const tr = event.target.closest('tr');
    if (tr && tr.closest('tbody') === document.getElementById('expenseList')) {
        event.dataTransfer.dropEffect = 'move';
        tr.classList.remove('drag-over'); // reset previous
        tr.classList.add('drag-over');
    }
}

// 拖曳離開
function handleDragLeave(event) {
    const tr = event.target.closest('tr');
    if (tr) {
        tr.classList.remove('drag-over');
    }
}

// 放下項目
function handleDrop(event) {
    event.preventDefault();
    const data = JSON.parse(event.dataTransfer.getData('application/json'));
    const startIndex = data.index;
    const targetTr = event.target.closest('tr');
    if (!targetTr) return;

    // Clear all drag-over classes
    document.querySelectorAll('#expenseList tr').forEach(row => row.classList.remove('drag-over'));

    const tableRows = Array.from(targetTr.closest('tbody').children);
    const targetIndex = tableRows.indexOf(targetTr);

    if (startIndex === targetIndex) return;

    const expenses = loadExpenses();
    const draggedItem = expenses.splice(startIndex, 1)[0];
    expenses.splice(targetIndex, 0, draggedItem);
    saveExpenses(expenses);
    displayExpenses();
}

// 行點擊選擇
function handleRowClick(event) {
    const button = event.target.closest('button');
    if (button) {
        // 如果點擊到按鈕，不處理選擇
        return;
    }
    const tr = event.target.closest('tr');
    if (tr && tr.closest('tbody') === document.getElementById('expenseList')) {
        // 清除所有其他選擇
        document.querySelectorAll('#expenseList tr.selected').forEach(row => row.classList.remove('selected'));
        // 選擇當前項目
        tr.classList.add('selected');
    }
}

// 匯出 Excel
function exportToExcel() {
    const expenses = loadExpenses();
    if (expenses.length === 0) {
        alert('沒有支出資料可匯出');
        return;
    }

    const data = [
        ['項目名稱', '金額', '備註']
    ];

    expenses.forEach(expense => {
        data.push([expense.name, expense.amount, expense.notes || '']);
    });

    // 添加總計行
    data.push(['總計', '', document.getElementById('totalAmount').textContent + ' 元']);

    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '開支統計');

    // 生成時間戳記 (年月日時分)
    const now = new Date();
    const timestamp = now.getFullYear() +
        String(now.getMonth() + 1).padStart(2, '0') +
        String(now.getDate()).padStart(2, '0') +
        String(now.getHours()).padStart(2, '0') +
        String(now.getMinutes()).padStart(2, '0');
    XLSX.writeFile(wb, `每月開支統計_${timestamp}.xlsx`);
}

// 匯入 Excel
function importFromExcel(file) {
    const reader = new FileReader();
    reader.onload = function(e) {
        try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, {type: 'array'});
            const sheetName = workbook.SheetNames[0];
            const worksheet = workbook.Sheets[sheetName];
            const jsonData = XLSX.utils.sheet_to_json(worksheet, {header: 1});

            // 跳過表頭 (第一行)
            const expenses = [];
            jsonData.slice(1).forEach(row => {
                if (row.length >= 2) {
                    const name = row[0];
                    const amountStr = row[1] ? row[1].toString().replace(' 元', '') : '';
                    const notes = row[2] || '';

                    if (name && amountStr && name !== '總計') {
                        const amount = parseFloat(amountStr);
                        if (!isNaN(amount)) {
                            expenses.push({ name, amount, notes });
                        }
                    }
                }
            });

            if (expenses.length > 0) {
                if (confirm(`匯入 ${expenses.length} 筆開支資料嗎？這會覆蓋目前資料。`)) {
                    saveExpenses(expenses);
                    displayExpenses();
                    alert('匯入完成！');
                }
            } else {
                alert('Excel 文件中沒有有效的開支資料。');
            }
        } catch (error) {
            alert('匯入文件時發生錯誤，請確認文件格式正確。');
            console.error(error);
        }
    };
    reader.readAsArrayBuffer(file);
}

// 事件監聽器
document.getElementById('expenseForm').addEventListener('submit', addExpense);
document.getElementById('exportBtn').addEventListener('click', exportToExcel);

document.getElementById('importBtn').addEventListener('click', function() {
    document.getElementById('importFile').click();
});

document.getElementById('importFile').addEventListener('change', function(e) {
    const file = e.target.files[0];
    if (file && file.name.endsWith('.xlsx')) {
        importFromExcel(file);
    } else {
        alert('請選擇有效的 .xlsx 文件');
    }
    // 清空選擇
    this.value = '';
});

// 載入頁面時顯示資料與初始化Modal
document.addEventListener('DOMContentLoaded', function() {
    displayExpenses();

    // 初始化Modal按鈕
    document.getElementById('modalSave').onclick = function() {
        if (currentEditIndex === null) return;
        const expenses = loadExpenses();
        const name = document.getElementById('modalName').value.trim();
        const amount = parseFloat(document.getElementById('modalAmount').value);
        const notes = document.getElementById('modalNotes').value.trim();

        if (!name || isNaN(amount) || amount <= 0) {
            alert('請輸入有效的項目名稱和金額');
            return;
        }

        expenses[currentEditIndex] = { name, amount, notes };
        saveExpenses(expenses);
        document.getElementById('editModal').style.display = 'none';
        currentEditIndex = null;
        displayExpenses();
    };

    document.getElementById('modalCancel').onclick = function() {
        document.getElementById('editModal').style.display = 'none';
        currentEditIndex = null;
    };
});
