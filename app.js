document.addEventListener('DOMContentLoaded', () => {

  // =======================
  // CEK LOGIN
  // =======================
  const isLoggedIn = localStorage.getItem('isLoggedIn');
  const username = localStorage.getItem('username') || 'User';
  const role = localStorage.getItem('role');

  if (isLoggedIn !== 'true') {
    window.location.replace('login.html');
  }

  // =======================
  // ROLE TEXT
  // =======================
  const roleText = document.getElementById('roleText');
  if (roleText && role) {
    roleText.innerText = `${username} (${role.toUpperCase()})`;
  }

  // =======================
  // ELEMENT
  // =======================
  const form = document.getElementById('transactionForm');
  const container = document.getElementById('transactionContainer');

  const saldoEl = document.getElementById('saldo');
  const pemasukanEl = document.getElementById('totalPemasukan');
  const pengeluaranEl = document.getElementById('totalPengeluaran');

  if (!form) {
    console.error('Form transactionForm tidak ditemukan!');
    return;
  }

  // =======================
  // DATA - SHARED UNTUK SEMUA USER
  // =======================
  const TRANSACTIONS_KEY = 'shared_transactions';
  const MESSAGES_KEY = 'shared_messages';
  
  let transactions = JSON.parse(localStorage.getItem(TRANSACTIONS_KEY)) || [];
  let chatMessages = JSON.parse(localStorage.getItem(MESSAGES_KEY)) || [];

  // =======================
  // FORMAT RUPIAH
  // =======================
  function formatRupiah(angka) {
    return 'Rp ' + angka.toLocaleString('id-ID');
  }

  // =======================
  // RENDER TRANSACTIONS
  // =======================
  function renderTransactions() {
    if (!container) return;
    
    container.innerHTML = '';

    let totalMasuk = 0;
    let totalKeluar = 0;

    transactions.forEach((trx, index) => {
      const div = document.createElement('div');
      div.className = 'transaction';

      const canDelete = role === 'admin' || trx.user === username;

      div.innerHTML = `
        <div>
          <strong>${trx.kategori}</strong><br>
          <small>${trx.tanggal} • ${trx.user || 'Unknown'}</small>
        </div>
        <div>
          <span class="${trx.tipe === 'keluar' ? 'minus' : 'plus'}">
            ${trx.tipe === 'masuk' ? '+' : '-'} ${formatRupiah(trx.jumlah)}
          </span><br>
          ${canDelete ? `<button onclick="hapusTransaksi(${index})">🗑️</button>` : ''}
        </div>
      `;

      container.appendChild(div);

      trx.tipe === 'masuk'
        ? totalMasuk += trx.jumlah
        : totalKeluar += trx.jumlah;
    });

    if (pemasukanEl) pemasukanEl.textContent = formatRupiah(totalMasuk);
    if (pengeluaranEl) pengeluaranEl.textContent = formatRupiah(totalKeluar);
    if (saldoEl) saldoEl.textContent = formatRupiah(totalMasuk - totalKeluar);

    updateChart();
  }

  // =======================
  // TAMBAH TRANSAKSI
  // =======================
  form.addEventListener('submit', e => {
    e.preventDefault();

    const tanggal = document.getElementById('tanggal').value;
    const tipe = document.getElementById('tipe').value;
    const kategori = document.getElementById('kategori').value.trim();
    const jumlah = Number(document.getElementById('jumlah').value);

    if (!tanggal || !kategori || jumlah <= 0) {
      alert('Lengkapi data transaksi dengan benar');
      return;
    }

    const newTransaction = {
      tanggal,
      tipe,
      kategori,
      jumlah,
      user: username,
      timestamp: Date.now()
    };

    transactions.push(newTransaction);
    localStorage.setItem(TRANSACTIONS_KEY, JSON.stringify(transactions));

    // Add notification to chat
    addSystemMessage(`${username} menambahkan transaksi: ${kategori} ${formatRupiah(jumlah)}`);

    form.reset();
    renderTransactions();
  });

  // =======================
  // HAPUS TRANSAKSI
  // =======================
  window.hapusTransaksi = function (index) {
    const trx = transactions[index];
    
    // Check permission
    if (role !== 'admin' && trx.user !== username) {
      alert('Anda hanya bisa menghapus transaksi sendiri!');
      return;
    }

    if (confirm('Hapus transaksi ini?')) {
      transactions.splice(index, 1);
      localStorage.setItem(TRANSACTIONS_KEY, JSON.stringify(transactions));
      
      addSystemMessage(`${username} menghapus transaksi: ${trx.kategori}`);
      renderTransactions();
    }
  };

  // =======================
  // LOGOUT
  // =======================
  window.logout = function() {
    localStorage.removeItem('isLoggedIn');
    localStorage.removeItem('username');
    localStorage.removeItem('role');
    window.location.replace('login.html');
  };

  // =======================
  // EXPORT EXCEL
  // =======================
  window.exportExcel = function() {
    if (transactions.length === 0) {
      alert('Tidak ada data untuk di-export');
      return;
    }

    let htmlContent = `
      <html xmlns:o="urn:schemas-microsoft-com:office:office" 
            xmlns:x="urn:schemas-microsoft-com:office:excel" 
            xmlns="http://www.w3.org/TR/REC-html40">
      <head>
        <meta charset="utf-8">
        <!--[if gte mso 9]>
        <xml>
          <x:ExcelWorkbook>
            <x:ExcelWorksheets>
              <x:ExcelWorksheet>
                <x:Name>Transaksi</x:Name>
                <x:WorksheetOptions>
                  <x:DisplayGridlines/>
                </x:WorksheetOptions>
              </x:ExcelWorksheet>
            </x:ExcelWorksheets>
          </x:ExcelWorkbook>
        </xml>
        <![endif]-->
        <style>
          table {
            border-collapse: collapse;
            width: 100%;
          }
          th, td {
            border: 1px solid black;
            padding: 8px;
            text-align: left;
          }
          th {
            background-color: #4CAF50;
            color: white;
            font-weight: bold;
          }
          tr:nth-child(even) {
            background-color: #f2f2f2;
          }
        </style>
      </head>
      <body>
        <table>
          <thead>
            <tr>
              <th>Tanggal</th>
              <th>Tipe</th>
              <th>Kategori</th>
              <th>Jumlah</th>
              <th>User</th>
            </tr>
          </thead>
          <tbody>
    `;

    transactions.forEach(trx => {
      htmlContent += `
            <tr>
              <td>${trx.tanggal}</td>
              <td>${trx.tipe === 'masuk' ? 'Pemasukan' : 'Pengeluaran'}</td>
              <td>${trx.kategori}</td>
              <td>Rp ${trx.jumlah.toLocaleString('id-ID')}</td>
              <td>${trx.user || 'Unknown'}</td>
            </tr>
      `;
    });

    htmlContent += `
          </tbody>
        </table>
      </body>
      </html>
    `;

    const blob = new Blob([htmlContent], { type: 'application/vnd.ms-excel' });
    const url = window.URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.setAttribute("href", url);
    link.setAttribute("download", "transaksi_keuangan.xls");
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    window.URL.revokeObjectURL(url);
  };

  // =======================
  // CHART
  // =======================
  let saldoChart = null;

  function updateChart() {
    const canvas = document.getElementById('saldoChart');
    if (!canvas) return;

    const monthlyData = {};
    transactions.forEach(trx => {
      const month = trx.tanggal.substring(0, 7);
      if (!monthlyData[month]) {
        monthlyData[month] = { masuk: 0, keluar: 0 };
      }
      if (trx.tipe === 'masuk') {
        monthlyData[month].masuk += trx.jumlah;
      } else {
        monthlyData[month].keluar += trx.jumlah;
      }
    });

    const sortedMonths = Object.keys(monthlyData).sort();
    const saldoData = [];
    let runningSaldo = 0;

    sortedMonths.forEach(month => {
      runningSaldo += monthlyData[month].masuk - monthlyData[month].keluar;
      saldoData.push(runningSaldo);
    });

    if (saldoChart) {
      saldoChart.destroy();
    }

    const ctx = canvas.getContext('2d');
    saldoChart = new Chart(ctx, {
      type: 'line',
      data: {
        labels: sortedMonths,
        datasets: [{
          label: 'Saldo',
          data: saldoData,
          borderColor: '#8b5cf6',
          backgroundColor: 'rgba(139, 92, 246, 0.1)',
          tension: 0.4,
          fill: true
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: {
          legend: {
            display: false
          }
        },
        scales: {
          y: {
            beginAtZero: true,
            ticks: {
              callback: function(value) {
                return 'Rp ' + value.toLocaleString('id-ID');
              }
            }
          }
        }
      }
    });
  }

  // =======================
  // CHAT FUNCTIONS
  // =======================
  function renderChatMessages() {
    const chatContainer = document.getElementById('chatMessages');
    if (!chatContainer) return;

    chatContainer.innerHTML = '';

    chatMessages.forEach(msg => {
      const div = document.createElement('div');
      div.className = 'chat-message';
      
      const time = new Date(msg.timestamp).toLocaleTimeString('id-ID', {
        hour: '2-digit',
        minute: '2-digit'
      });

      if (msg.type === 'system') {
        div.innerHTML = `
          <div style="text-align: center; color: #6b7280; font-size: 12px; padding: 5px;">
            ℹ️ ${msg.text}
          </div>
        `;
      } else {
        const isOwn = msg.sender === username;
        div.innerHTML = `
          <div style="margin-bottom: 10px; ${isOwn ? 'text-align: right;' : ''}">
            <div style="display: inline-block; max-width: 70%; ${isOwn ? 'background: #6d5dfc; color: white;' : 'background: #f3f4f6; color: #1f2937;'} padding: 10px 15px; border-radius: 12px;">
              <div style="font-size: 11px; opacity: 0.8; margin-bottom: 4px;">
                ${msg.sender} • ${time}
              </div>
              <div>${msg.text}</div>
            </div>
          </div>
        `;
      }
      
      chatContainer.appendChild(div);
    });

    chatContainer.scrollTop = chatContainer.scrollHeight;
  }

  function addSystemMessage(text) {
    chatMessages.push({
      sender: 'System',
      text: text,
      timestamp: Date.now(),
      type: 'system'
    });
    localStorage.setItem(MESSAGES_KEY, JSON.stringify(chatMessages));
    renderChatMessages();
  }

  window.sendChatMessage = function() {
    const input = document.getElementById('chatInput');
    if (!input) return;

    const text = input.value.trim();
    
    if (text) {
      chatMessages.push({
        sender: username,
        role: role,
        text: text,
        timestamp: Date.now(),
        type: 'chat'
      });
      
      localStorage.setItem(MESSAGES_KEY, JSON.stringify(chatMessages));
      renderChatMessages();
      input.value = '';
    }
  };

  // =======================
  // AUTO REFRESH
  // =======================
  setInterval(() => {
    transactions = JSON.parse(localStorage.getItem(TRANSACTIONS_KEY)) || [];
    chatMessages = JSON.parse(localStorage.getItem(MESSAGES_KEY)) || [];
    renderTransactions();
    renderChatMessages();
  }, 2000);

  // =======================
  // INITIAL RENDER
  // =======================
  renderTransactions();
  renderChatMessages();

  // Welcome message jika baru pertama kali
  if (chatMessages.length === 0) {
    addSystemMessage('Selamat datang di dashboard keuangan kolaboratif! 👋');
  }
});