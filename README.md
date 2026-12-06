<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <title>Kalkulator Anuitas</title>
  <script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.3/dist/chart.umd.min.js"></script>
  <script src="https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js"></script>
  <style>
    :root {
      --primary: #0d9488;
      --primary-dark: #0f766e;
      --primary-light: #ccfbf1;
      --bg: #f0fdfa;
      --surface: #ffffff;
      --text: #134e4a;
      --text-muted: #4b5563;
      --border: #99f6e4;
      --shadow: 0 4px 20px rgba(13, 148, 136, 0.08);
    }

    * {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
      background-color: var(--bg);
      color: var(--text);
      line-height: 1.5;
    }

    header {
      background: linear-gradient(135deg, #0f766e 0%, #0d9488 100%);
      color: #ffffff;
      padding: 1.75rem 1.5rem;
      text-align: center;
      box-shadow: 0 2px 12px rgba(15, 118, 110, 0.2);
    }

    header h1 {
      margin: 0 0 0.35rem;
      font-size: 1.75rem;
      letter-spacing: -0.02em;
    }

    header p {
      margin: 0;
      font-size: 0.95rem;
      opacity: 0.92;
    }

    .container {
      max-width: 1220px;
      margin: 1.75rem auto;
      padding: 0 1.25rem 3rem;
      display: grid;
      grid-template-columns: 360px 1fr;
      gap: 1.5rem;
      align-items: start;
    }

    @media (max-width: 920px) {
      .container {
        grid-template-columns: 1fr;
      }
    }

    .card {
      background: var(--surface);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 1.4rem;
      box-shadow: var(--shadow);
    }

    .card h2 {
      margin: 0 0 1.1rem;
      font-size: 1.15rem;
      color: var(--primary-dark);
      border-bottom: 2px solid var(--primary-light);
      padding-bottom: 0.5rem;
    }

    .form-group {
      margin-bottom: 1rem;
    }

    label {
      display: block;
      font-size: 0.88rem;
      font-weight: 600;
      margin-bottom: 0.35rem;
      color: var(--text);
    }

    input[type="text"],
    input[type="number"],
    select {
      width: 100%;
      padding: 0.65rem 0.8rem;
      border: 1.5px solid #cbd5e1;
      border-radius: 8px;
      font-size: 0.95rem;
      color: #0f172a;
      background: #fff;
      transition: border-color 0.2s;
    }

    input:focus,
    select:focus {
      outline: none;
      border-color: var(--primary);
      box-shadow: 0 0 0 3px rgba(13, 148, 136, 0.15);
    }

    .presets {
      display: flex;
      gap: 0.4rem;
      flex-wrap: wrap;
      margin-top: 0.45rem;
    }

    .preset-btn {
      background: var(--primary-light);
      color: var(--primary-dark);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 0.25rem 0.55rem;
      font-size: 0.78rem;
      font-weight: 600;
      cursor: pointer;
      transition: background 0.15s;
    }

    .preset-btn:hover {
      background: #99f6e4;
    }

    .actions {
      display: grid;
      grid-template-columns: 1fr auto;
      gap: 0.6rem;
      margin-top: 1.25rem;
    }

    .btn-primary {
      background: var(--primary);
      color: #fff;
      border: none;
      border-radius: 8px;
      padding: 0.75rem 1rem;
      font-size: 0.95rem;
      font-weight: 600;
      cursor: pointer;
      transition: background 0.2s;
    }

    .btn-primary:hover {
      background: var(--primary-dark);
    }

    .btn-reset {
      background: #f1f5f9;
      color: #475569;
      border: 1px solid #cbd5e1;
      border-radius: 8px;
      padding: 0.75rem 1rem;
      font-size: 0.9rem;
      font-weight: 600;
      cursor: pointer;
    }

    .btn-reset:hover {
      background: #e2e8f0;
    }

    .right-col {
      display: flex;
      flex-direction: column;
      gap: 1.5rem;
    }

    .summary-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(175px, 1fr));
      gap: 0.85rem;
    }

    .stat-box {
      background: var(--bg);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 0.85rem 1rem;
    }

    .stat-box span {
      display: block;
      font-size: 0.78rem;
      color: var(--text-muted);
      margin-bottom: 0.2rem;
    }

    .stat-box strong {
      font-size: 1.05rem;
      color: var(--primary-dark);
      word-break: break-word;
    }

    .chart-container {
      position: relative;
      height: 270px;
      width: 100%;
    }

    .table-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 0.75rem;
      margin-bottom: 1rem;
      border-bottom: 2px solid var(--primary-light);
      padding-bottom: 0.5rem;
    }

    .table-header h2 {
      margin: 0;
      border: none;
      padding: 0;
    }

    .btn-export {
      background: #059669;
      color: #fff;
      border: none;
      border-radius: 8px;
      padding: 0.55rem 0.95rem;
      font-size: 0.85rem;
      font-weight: 600;
      cursor: pointer;
    }

    .btn-export:hover:not(:disabled) {
      background: #047857;
    }

    .btn-export:disabled {
      opacity: 0.5;
      cursor: not-allowed;
    }

    .table-wrap {
      overflow-x: auto;
      max-height: 430px;
      border: 1px solid #e2e8f0;
      border-radius: 8px;
    }

    table {
      width: 100%;
      border-collapse: collapse;
      font-size: 0.88rem;
    }

    thead th {
      position: sticky;
      top: 0;
      background: var(--primary-dark);
      color: #fff;
      padding: 0.65rem 0.75rem;
      text-align: right;
      font-weight: 600;
      z-index: 1;
    }

    thead th:first-child,
    tbody td:first-child {
      text-align: center;
    }

    tbody td {
      padding: 0.6rem 0.75rem;
      border-bottom: 1px solid #e2e8f0;
      text-align: right;
      color: #1e293b;
    }

    tbody tr:nth-child(even) {
      background: #f8fafc;
    }

    tbody tr:hover {
      background: var(--bg);
    }

    .empty-msg {
      text-align: center !important;
      color: var(--text-muted);
      padding: 1.5rem !important;
    }
  </style>
</head>
<body>
  <header>
    <h1>Kalkulator Anuitas</h1>
    <p>Simulasi angsuran pinjaman, komposisi bunga, dan ekspor jadwal pembayaran</p>
  </header>

  <main class="container">
    <!-- Panel Input Kiri -->
    <section class="card">
      <h2>Data Pinjaman</h2>
      <form id="annuity-form">
        <div class="form-group">
          <label for="principal">Jumlah Pinjaman (Rp)</label>
          <input type="text" id="principal" inputmode="numeric" placeholder="Contoh: 25.000.000" required />
          <div class="presets">
            <button type="button" class="preset-btn" data-val="10000000">10 Jt</button>
            <button type="button" class="preset-btn" data-val="25000000">25 Jt</button>
            <button type="button" class="preset-btn" data-val="50000000">50 Jt</button>
            <button type="button" class="preset-btn" data-val="100000000">100 Jt</button>
          </div>
        </div>

        <div class="form-group">
          <label for="rate">Persentase Bunga per Periode (%)</label>
          <input type="number" id="rate" step="any" min="0" placeholder="Contoh: 1.5" required />
        </div>

        <div class="form-group">
          <label for="periods">Lama Periode Pembayaran</label>
          <input type="number" id="periods" step="1" min="1" max="600" placeholder="Contoh: 12" required />
        </div>

        <div class="form-group">
          <label for="annuity-type">Waktu Pembayaran Anuitas</label>
          <select id="annuity-type">
            <option value="ordinary">Akhir Periode (Ordinary Annuity)</option>
            <option value="due">Awal Periode (Annuity Due)</option>
          </select>
        </div>

        <div class="actions">
          <button type="submit" class="btn-primary">Hitung Anuitas</button>
          <button type="button" id="reset-btn" class="btn-reset">Reset</button>
        </div>
      </form>
    </section>

    <!-- Panel Hasil Kanan -->
    <div class="right-col">
      <section class="card">
        <h2>Ringkasan Keuangan</h2>
        <div class="summary-grid">
          <div class="stat-box">
            <span>Pinjaman Awal</span>
            <strong id="sum-principal">-</strong>
          </div>
          <div class="stat-box">
            <span>Nilai Anuitas / Periode</span>
            <strong id="sum-annuity">-</strong>
          </div>
          <div class="stat-box">
            <span>Total Bunga</span>
            <strong id="sum-interest">-</strong>
          </div>
          <div class="stat-box">
            <span>Total Pembayaran</span>
            <strong id="sum-total">-</strong>
          </div>
          <div class="stat-box">
            <span>Bunga per Periode</span>
            <strong id="sum-rate">-</strong>
          </div>
        </div>
      </section>

      <section class="card">
        <h2>Grafik Angsuran Pokok vs Bunga</h2>
        <div class="chart-container">
          <canvas id="annuityChart"></canvas>
        </div>
      </section>

      <section class="card">
        <div class="table-header">
          <h2>Rincian Pembayaran</h2>
          <button type="button" id="export-btn" class="btn-export" disabled>Ekspor ke Excel (.xlsx)</button>
        </div>
        <div class="table-wrap">
          <table id="schedule-table">
            <thead>
              <tr>
                <th>Periode</th>
                <th>Pinjaman Awal</th>
                <th>Angsuran Pokok</th>
                <th>Bunga</th>
                <th>Anuitas</th>
                <th>Sisa Utang</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td colspan="6" class="empty-msg">Masukkan data pinjaman lalu klik "Hitung Anuitas".</td>
              </tr>
            </tbody>
          </table>
        </div>
      </section>
    </div>
  </main>

  <script>
    let latestRows = [];
    let latestSummary = null;
    let chartInstance = null;

    const principalInput = document.getElementById("principal");

    const formatRupiah = (num) =>
      "Rp " +
      new Intl.NumberFormat("id-ID", {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2
      }).format(num);

    const formatIntegerID = (num) =>
      new Intl.NumberFormat("id-ID", {
        maximumFractionDigits: 0
      }).format(num);

    const parseRawNumber = (str) => {
      const cleaned = String(str).replace(/[^\d]/g, "");
      return cleaned ? parseFloat(cleaned) : 0;
    };

    principalInput.addEventListener("input", (e) => {
      const raw = parseRawNumber(e.target.value);
      e.target.value = raw > 0 ? formatIntegerID(raw) : "";
    });

    document.querySelectorAll(".preset-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        const val = parseFloat(btn.dataset.val);
        principalInput.value = formatIntegerID(val);
      });
    });

    function calculateAnnuity(principal, ratePercent, periods, type) {
      const i = ratePercent / 100;
      let annuity;

      if (i === 0) {
        annuity = principal / periods;
      } else {
        const factor = Math.pow(1 + i, periods);
        const ordinaryAnnuity = principal * ((i * factor) / (factor - 1));
        annuity = type === "due" ? ordinaryAnnuity / (1 + i) : ordinaryAnnuity;
      }

      let currentPrincipal = principal;
      let totalInterest = 0;
      let totalPayment = 0;
      const rows = [];

      for (let t = 1; t <= periods; t++) {
        let interest = 0;
        let principalPaid = 0;
        let remaining = 0;

        if (type === "due") {
          if (t === 1) {
            interest = 0;
            principalPaid = annuity;
            remaining = currentPrincipal - principalPaid;
          } else {
            interest = currentPrincipal * i;
            principalPaid = annuity - interest;
            remaining = currentPrincipal - principalPaid;
          }
        } else {
          interest = currentPrincipal * i;
          principalPaid = annuity - interest;
          remaining = currentPrincipal - principalPaid;
        }

        if (t === periods) {
          principalPaid = currentPrincipal;
          remaining = 0;
        }

        const periodAnnuity = principalPaid + interest;
        totalInterest += interest;
        totalPayment += periodAnnuity;

        rows.push({
          Periode: t,
          "Pinjaman Awal": Number(currentPrincipal.toFixed(2)),
          "Angsuran Pokok": Number(principalPaid.toFixed(2)),
          Bunga: Number(interest.toFixed(2)),
          Anuitas: Number(periodAnnuity.toFixed(2)),
          "Sisa Utang": Number(Math.max(0, remaining).toFixed(2))
        });

        currentPrincipal = Math.max(0, remaining);
      }

      return {
        principal,
        ratePercent,
        periods,
        type,
        annuity,
        totalInterest,
        totalPayment,
        rows
      };
    }

    function renderChart(rows) {
      const ctx = document.getElementById("annuityChart").getContext("2d");
      if (chartInstance) {
        chartInstance.destroy();
      }

      chartInstance = new Chart(ctx, {
        type: "bar",
        data: {
          labels: rows.map((r) => `P-${r.Periode}`),
          datasets: [
            {
              label: "Angsuran Pokok",
              data: rows.map((r) => r["Angsuran Pokok"]),
              backgroundColor: "#0d9488",
              borderRadius: 3
            },
            {
              label: "Bunga",
              data: rows.map((r) => r.Bunga),
              backgroundColor: "#f59e0b",
              borderRadius: 3
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          scales: {
            x: { stacked: true },
            y: {
              stacked: true,
              ticks: {
                callback: (val) => "Rp " + new Intl.NumberFormat("id-ID").format(val)
              }
            }
          },
          plugins: {
            tooltip: {
              callbacks: {
                label: (ctx) => `${ctx.dataset.label}: ${formatRupiah(ctx.parsed.y)}`
              }
            }
          }
        }
      });
    }

    document.getElementById("annuity-form").addEventListener("submit", (e) => {
      e.preventDefault();
      const principal = parseRawNumber(principalInput.value);
      const rate = parseFloat(document.getElementById("rate").value);
      const periods = parseInt(document.getElementById("periods").value, 10);
      const type = document.getElementById("annuity-type").value;

      if (principal <= 0 || isNaN(rate) || rate < 0 || isNaN(periods) || periods < 1) {
        return;
      }

      const result = calculateAnnuity(principal, rate, periods, type);
      latestRows = result.rows;
      latestSummary = result;

      document.getElementById("sum-principal").textContent = formatRupiah(principal);
      document.getElementById("sum-annuity").textContent = formatRupiah(result.annuity);
      document.getElementById("sum-interest").textContent = formatRupiah(result.totalInterest);
      document.getElementById("sum-total").textContent = formatRupiah(result.totalPayment);
      document.getElementById("sum-rate").textContent = `${rate}%`;

      const tbody = document.querySelector("#schedule-table tbody");
      tbody.innerHTML = result.rows
        .map(
          (r) => `
          <tr>
            <td>${r.Periode}</td>
            <td>${formatRupiah(r["Pinjaman Awal"])}</td>
            <td>${formatRupiah(r["Angsuran Pokok"])}</td>
            <td>${formatRupiah(r.Bunga)}</td>
            <td>${formatRupiah(r.Anuitas)}</td>
            <td>${formatRupiah(r["Sisa Utang"])}</td>
          </tr>
        `
        )
        .join("");

      renderChart(result.rows);
      document.getElementById("export-btn").disabled = false;
    });

    document.getElementById("reset-btn").addEventListener("click", () => {
      document.getElementById("annuity-form").reset();
      latestRows = [];
      latestSummary = null;

      document.getElementById("sum-principal").textContent = "-";
      document.getElementById("sum-annuity").textContent = "-";
      document.getElementById("sum-interest").textContent = "-";
      document.getElementById("sum-total").textContent = "-";
      document.getElementById("sum-rate").textContent = "-";

      document.querySelector("#schedule-table tbody").innerHTML =
        '<tr><td colspan="6" class="empty-msg">Masukkan data pinjaman lalu klik "Hitung Anuitas".</td></tr>';

      if (chartInstance) {
        chartInstance.destroy();
        chartInstance = null;
      }
      document.getElementById("export-btn").disabled = true;
    });

    document.getElementById("export-btn").addEventListener("click", () => {
      if (!latestRows.length || !latestSummary) return;

      const wb = XLSX.utils.book_new();
      const wsSchedule = XLSX.utils.json_to_sheet(latestRows);
      XLSX.utils.book_append_sheet(wb, wsSchedule, "Rincian Pembayaran");

      const summarySheetData = [
        { Keterangan: "Pinjaman Awal", Nilai: latestSummary.principal },
        { Keterangan: "Persentase Bunga per Periode (%)", Nilai: latestSummary.ratePercent },
        { Keterangan: "Lama Periode", Nilai: latestSummary.periods },
        {
          Keterangan: "Tipe Anuitas",
          Nilai: latestSummary.type === "due" ? "Awal Periode (Annuity Due)" : "Akhir Periode (Ordinary Annuity)"
        },
        { Keterangan: "Nilai Anuitas per Periode", Nilai: Number(latestSummary.annuity.toFixed(2)) },
        { Keterangan: "Total Bunga", Nilai: Number(latestSummary.totalInterest.toFixed(2)) },
        { Keterangan: "Total Pembayaran", Nilai: Number(latestSummary.totalPayment.toFixed(2)) }
      ];
      const wsSummary = XLSX.utils.json_to_sheet(summarySheetData);
      XLSX.utils.book_append_sheet(wb, wsSummary, "Ringkasan Keuangan");

      XLSX.writeFile(wb, "kalkulator-anuitas.xlsx");
    });
  </script>
</body>
</html>
