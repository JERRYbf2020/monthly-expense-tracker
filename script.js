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
        row.innerHTML = `
            <td>${expense.name}</td>
            <td>${expense.amount} 元</td>
            <td>${expense.date}</td>
            <td><button class="delete-btn" onclick="deleteExpense(${index})">刪除</button></td>
        `;
        expenseList.appendChild(row);
        total += parseFloat(expense.amount);
    });
    
    document.getElementById('totalAmount').textContent = total.toFixed(2);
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
    
    const date = new Date().toLocaleDateString('zh-TW');
    const expense = { name, amount, date };
    
    const expenses = loadExpenses();
    expenses.push(expense);
    saveExpenses(expenses);
    
    displayExpenses();
    
    // 清空表單
    document.getElementById('itemName').value = '';
    amountInput.value = '';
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

// 匯出 Excel
function exportToExcel() {
    const expenses = loadExpenses();
    if (expenses.length === 0) {
        alert('沒有支出資料可匯出');
        return;
    }

    const data = [
        ['項目名稱', '金額', '日期']
    ];

    expenses.forEach(expense => {
        data.push([expense.name, expense.amount, expense.date]);
    });

    // 添加總計行
    data.push(['總計', '', document.getElementById('totalAmount').textContent + ' 元']);

    const ws = XLSX.utils.aoa_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, '開支統計');
    XLSX.writeFile(wb, '每月開支統計.xlsx');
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
                if (row.length >= 3) {
                    const name = row[0];
                    const amountStr = row[1] ? row[1].toString().replace(' 元', '') : '';
                    const date = row[2];

                    if (name && amountStr && date && name !== '總計') {
                        const amount = parseFloat(amountStr);
                        if (!isNaN(amount)) {
                            expenses.push({ name, amount, date });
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

// 載入頁面時顯示資料
document.addEventListener('DOMContentLoaded', displayExpenses);
