Chart.register(ChartDataLabels);
let bookings = JSON.parse(localStorage.getItem('homestayData')) || [];
let revChart = null, occChart = null;
let currentMode = 'month';

// 1. AUTH & RESET
function handleAuth() {
    const p = document.getElementById('auth-phone').value, ps = document.getElementById('auth-pass').value;
    let accs = JSON.parse(localStorage.getItem('homestayAccs')) || {"0123":"123"};
    if(accs[p] === ps) { sessionStorage.setItem('isLoggedIn','true'); showApp(); } else alert("Sai!");
}
function resetSystem() { if(confirm("Xóa toàn bộ dữ liệu?")) { localStorage.removeItem('homestayData'); location.reload(); } }

// 2. MA TRẬN PHÒNG TRỐNG (HIỂN THỊ TÊN KHÁCH)
function renderGrid() {
    const header = document.getElementById('gridHeader'), body = document.getElementById('gridBody');
    header.innerHTML = '<th class="grid-room-col">Phòng</th>';
    body.innerHTML = '';
    const dates = [];
    for(let i=0; i<7; i++) {
        let d = new Date(); d.setDate(d.getDate() + i);
        let ds = d.toISOString().split('T')[0];
        dates.push(ds);
        header.innerHTML += `<th>${d.getDate()}/${d.getMonth()+1}</th>`;
    }
    for(let r=1; r<=10; r++) {
        let room = 'R' + r;
        let row = `<tr><td class="grid-room-col">${room}</td>`;
        dates.forEach(date => {
            let booking = bookings.find(b => b.room === room && date >= b.in && date < b.out);
            if(booking) row += `<td class="cell-busy">${booking.name}</td>`;
            else row += `<td class="cell-free">Trống</td>`;
        });
        body.innerHTML += row + '</tr>';
    }
}

// 3. LOGIC LƯU BOOKING (CHỐNG TRÙNG)
document.getElementById('bookingForm').onsubmit = function(e) {
    e.preventDefault();
    const room = document.getElementById('roomNumber').value, cin = document.getElementById('checkIn').value, cout = document.getElementById('checkOut').value;
    const idx = parseInt(document.getElementById('editIndex').value);

    const isOverlapping = bookings.some((b, i) => i !== idx && b.room === room && cin < b.out && cout > b.in);
    if(isOverlapping) return alert("⚠️ Trùng lịch!");

    const manual = parseFloat(document.getElementById('manualPrice').value), srv = parseFloat(document.getElementById('servicePrice').value) || 0;
    let tRoom = 0, nights = 0, d = new Date(cin), end = new Date(cout);
    while(d < end) {
        tRoom += manual > 0 ? manual : (d.getDay() === 6 ? 1500000 : 1200000);
        d.setDate(d.getDate() + 1); nights++;
    }

    const data = {
        name: document.getElementById('guestName').value, source: document.getElementById('guestSource').value,
        room, in: cin, out: cout, total: tRoom + srv, nights, srv
    };
    if(idx === -1) bookings.push(data); else bookings[idx] = data;
    localStorage.setItem('homestayData', JSON.stringify(bookings));
    this.reset(); document.getElementById('editIndex').value = "-1";
    renderGrid(); updateUI(currentMode); alert("✅ Đã lưu!");
};

// 4. BÁO CÁO & BỘ LỌC ĐA NĂNG
function updateUI(mode) {
    currentMode = mode;
    const tbody = document.querySelector('#bookingTable tbody'); tbody.innerHTML = '';
    const now = new Date();
    const fDate = document.getElementById('filterDate').value;
    const fMonth = document.getElementById('filterMonth').value;

    let revM = 0, nightsM = 0;
    let srcD = { Page:0, Tiktok:0, Booking:0, Airbnb:0, "Giới thiệu":0 };
    
    // Tính tổng công suất
    let daysCount = (mode === 'month') ? new Date(fMonth.split('-')[0], fMonth.split('-')[1], 0).getDate() : (mode === 'week' ? 7 : 1);
    const totalCap = 10 * daysCount;

    bookings.forEach((b, i) => {
        let match = false;
        if(mode === 'month') match = b.in.startsWith(fMonth);
        else if(mode === 'date') match = (fDate >= b.in && fDate < b.out);
        else if(mode === 'week') {
            let lastWeek = new Date(); lastWeek.setDate(now.getDate() - 7);
            match = new Date(b.in) >= lastWeek;
        }

        if(match) {
            revM += b.total; nightsM += b.nights; srcD[b.source] += b.total;
            tbody.innerHTML += `<tr><td><b>${b.room}</b></td><td>${b.name}</td><td>${b.in.slice(5)} ➜ ${b.out.slice(5)}</td><td>${b.total.toLocaleString()}đ</td><td><button onclick="delB(${i})" class="btn-del">✕</button></td></tr>`;
        }
    });

    document.getElementById('totalR').innerText = revM.toLocaleString() + 'đ';
    let rate = Math.round((nightsM / totalCap) * 100) || 0;
    document.getElementById('totalO').innerText = rate + "%";
    drawCharts(srcD, rate);
}

function filterToday() { 
    document.getElementById('filterDate').value = new Date().toISOString().split('T')[0];
    updateUI('date'); 
}

function exportToExcel() {
    const ws = XLSX.utils.json_to_sheet(bookings);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Bookings");
    XLSX.writeFile(wb, "Homestay_Report.xlsx");
}

function drawCharts(src, rate) {
    const opt = { plugins: { datalabels: { color: '#fff', formatter: (v, ctx) => {
        let s = ctx.dataset.data.reduce((a, b) => a + b, 0);
        return s > 0 ? (v * 100 / s).toFixed(0) + "%" : "";
    } } }, maintainAspectRatio: false };
    if(revChart) revChart.destroy();
    revChart = new Chart(document.getElementById('revenuePie'), {
        type: 'pie',
        data: { labels: Object.keys(src), datasets: [{ data: Object.values(src), backgroundColor: ['#4285F4','#EA4335','#FBBC05','#34A853','#8E44AD'] }] },
        options: opt
    });
    if(occChart) occChart.destroy();
    occChart = new Chart(document.getElementById('occupancyPie'), {
        type: 'doughnut',
        data: { labels: ['Lấp', 'Trống'], datasets: [{ data: [rate, 100-rate], backgroundColor: ['#34A853','#eee'] }] },
        options: opt
    });
}

// 5. HELPER
function openTab(id) {
    document.querySelectorAll('.tab-content, .tab-btn').forEach(el => el.classList.remove('active'));
    document.getElementById(id).classList.add('active');
    event.currentTarget.classList.add('active');
    if(id === 'input-tab') renderGrid(); else updateUI(currentMode);
}
function showApp() { 
    document.getElementById('auth-overlay').style.display='none'; 
    document.getElementById('main-content').style.display='block';
    const now = new Date();
    document.getElementById('filterMonth').value = now.toISOString().slice(0, 7);
    renderGrid(); updateUI('month');
}
function logout() { sessionStorage.clear(); location.reload(); }
function delB(i) { if(confirm("Xóa?")) { bookings.splice(i,1); localStorage.setItem('homestayData', JSON.stringify(bookings)); updateUI(currentMode); } }
window.onload = () => { if(sessionStorage.getItem('isLoggedIn')) showApp(); };