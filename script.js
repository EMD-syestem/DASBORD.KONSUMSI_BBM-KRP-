function toggleSlide() {
  const panel = document.getElementById("slidePanel");
  const toggle = document.getElementById("slideToggle");
  const arrow = document.getElementById("arrowIcon");

  panel.classList.toggle("active");
  toggle.classList.toggle("active");

  const isOpen = panel.classList.contains("active");

  arrow.textContent = isOpen ? "❯" : "❮";

  // ⚡ Chart.js perlu resize setelah panel terbuka (sebelumnya kanvas 0px)
  if (isOpen) {
    setTimeout(() => {
      window.dispatchEvent(new Event("resize"));
    }, 450);
  }
}

/* ============================================================
   DASHBOARD KONSUMSI BBM KRP JAMBI
   SUPABASE VERSION
   - Kartu SPBI membuka frame laporan tersendiri
   - Kartu Departemen membuka frame laporan tersendiri
   - Slide panel tidak digunakan untuk tabel
   - Data transaksi dan foto driver dari Supabase
   - Download laporan dalam format Excel (.xlsx)
   - Chart monitoring di slide panel (line chart per tanggal)
============================================================ */

(() => {
  "use strict";

  // ==========================================================
  // 1. KONFIGURASI SUPABASE
  // ==========================================================

  const SUPABASE_URL = "https://nwtwluzbgsjdobjywest.supabase.co";
  const SUPABASE_ANON_KEY = "sb_publishable_Xtwe8a9UKmcNNTfZin1-rw_eSU39rEY";

  const TABLE_TRANSAKSI = "transaksi_bbm";
  const TABLE_DRIVER = "driver";

  if (!window.supabase?.createClient) {
    console.error("Library Supabase belum dimuat.");
    return;
  }

  if (
    SUPABASE_URL.includes("MASUKKAN_") ||
    SUPABASE_ANON_KEY.includes("MASUKKAN_")
  ) {
    console.error("Isi SUPABASE_URL dan SUPABASE_ANON_KEY terlebih dahulu.");
    return;
  }

  const db = window.supabase.createClient(
    SUPABASE_URL,
    SUPABASE_ANON_KEY
  );

  // ==========================================================
  // 2. DATA DAN STATUS
  // ==========================================================

  let transaksiBBM = [];
  let dataDriver = [];
  let petaDriver = new Map();

  let jenisLaporanAktif = "";
  let nilaiLaporanAktif = "";

  let filterBulanAktif = "";
  let filterCariAktif = "";

  let sedangMemuat = false;

  // Chart instance (agar bisa di-destroy sebelum diganti)
  let chartInstance = null;

  // ==========================================================
  // 3. DAFTAR KARTU SPBI
  // ==========================================================

  const daftarSPBI = {
    "SPBI-KAS": "totalSPBIKAS",
    "SPBI-KTT": "totalSPBIKTT",
    "SPBI-TEMPINO": "totalSPBITEMPINO",
    "SPBI-BAJUBANG": "totalSPBIBAJUBANG",
    "SPBI-SGC": "totalSPBISGC",
    "SPBU UMUM": "totalSPBUUMUM"
  };

  // ==========================================================
  // 4. DAFTAR KARTU DEPARTEMEN
  // ==========================================================

  const daftarDepartemen = {
    "SCM-POOL": "totalSCMPOOL",
    "RAM": "totalRAM",
    "WOWS": "totalWOWS",
    "PRODUKSI": "totalPRODUKSI",
    "HHSE / SECURITY": "totalHHSE",
    "MANAGEMENT ZONA1": "totalMANAGEMENT",
    "AMBULANCE": "totalAMBULANCE"
  };

  // ==========================================================
  // 5. HELPER UMUM
  // ==========================================================

  function normalisasi(value) {
    return String(value ?? "")
      .trim()
      .toUpperCase()
      .replace(/\s+/g, " ");
  }

  function kunci(value) {
    return normalisasi(value).replace(/[^A-Z0-9]/g, "");
  }

  function escapeHTML(value) {
    return String(value ?? "").replace(/[&<>"']/g, char => ({
      "&": "&amp;",
      "<": "&lt;",
      ">": "&gt;",
      '"': "&quot;",
      "'": "&#039;"
    })[char]);
  }

  function angka(value) {
    if (typeof value === "number") return value;

    const parsed = Number(
      String(value ?? "0").replace(",", ".")
    );

    return Number.isFinite(parsed) ? parsed : 0;
  }

  function formatAngka(value) {
    return angka(value).toLocaleString("id-ID", {
      maximumFractionDigits: 2
    });
  }

  function ambilField(obj, kandidat) {
    if (!obj) return "";

    for (const nama of kandidat) {
      if (
        obj[nama] !== undefined &&
        obj[nama] !== null &&
        obj[nama] !== ""
      ) {
        return obj[nama];
      }
    }

    // Pencarian tanpa membedakan huruf besar/kecil
    const keys = Object.keys(obj);

    for (const nama of kandidat) {
      const ditemukan = keys.find(
        key => key.toLowerCase() === nama.toLowerCase()
      );

      if (
        ditemukan &&
        obj[ditemukan] !== undefined &&
        obj[ditemukan] !== null &&
        obj[ditemukan] !== ""
      ) {
        return obj[ditemukan];
      }
    }

    return "";
  }

  function tanggalTransaksi(row) {
    return ambilField(row, [
      "tanggal",
      "date",
      "Date",
      "tgl"
    ]);
  }

  function tanggalISO(row) {
    const value = tanggalTransaksi(row);
    if (!value) return "";

    // Menghindari perubahan tanggal akibat konversi timezone
    return String(value).slice(0, 10);
  }

  function bulanTransaksi(row) {
    return tanggalISO(row).slice(0, 7);
  }

  function namaDriverTransaksi(row) {
    return ambilField(row, [
      "driver",
      "nama_driver",
      "namaDriver",
      "Driver"
    ]);
  }

  function nopolTransaksi(row) {
    return ambilField(row, [
      "krp_nopol",
      "KRP-Nopol",
      "krp-nopol",
      "nopol",
      "KRP_Nopol"
    ]);
  }

  function lokasiTransaksi(row) {
    return ambilField(row, [
      "tempat_pengisian",
      "Tempat Pengisian",
      "tempatPengisian",
      "lokasi_pengisian"
    ]);
  }

  function qtyTransaksi(row) {
    return angka(ambilField(row, [
      "qty",
      "QTY (L)",
      "qty_l",
      "total_pengisian",
      "jumlah_liter"
    ]));
  }

  function formatTanggal(value) {
    if (!value) return "-";

    const parts = String(value).slice(0, 10).split("-");

    if (parts.length !== 3) return escapeHTML(value);

    return `${parts[2]}/${parts[1]}/${parts[0]}`;
  }

  // ==========================================================
  // 6. AMBIL DATA SUPABASE
  // ==========================================================

  async function ambilSemuaData(namaTabel) {
    const hasil = [];
    const ukuranHalaman = 1000;

    for (let mulai = 0; ; mulai += ukuranHalaman) {
      const { data, error } = await db
        .from(namaTabel)
        .select("*")
        .range(mulai, mulai + ukuranHalaman - 1);

      if (error) {
        throw new Error(
          `Tabel ${namaTabel}: ${error.message}`
        );
      }

      if (data?.length) hasil.push(...data);

      if (!data || data.length < ukuranHalaman) break;
    }

    return hasil;
  }

  // ==========================================================
  // 7. MEMBANGUN PETA DRIVER DAN DEPARTEMEN
  // ==========================================================

  function bangunPetaDriver() {
    petaDriver = new Map();

    dataDriver.forEach(driver => {
      const nama = ambilField(driver, [
        "nama_driver",
        "namaDriver",
        "driver",
        "nama"
      ]);

      if (!nama) return;

      const photo = ambilField(driver, [
        "photo_driver",
        "photoDriver",
        "foto_driver",
        "foto",
        "photo",
        "url_foto"
      ]);

      const department = ambilField(driver, [
        "departement",
        "department",
        "departemen",
        "Department"
      ]);

      petaDriver.set(kunci(nama), {
        nama,
        photo,
        department,
        data: driver
      });
    });
  }

  function cariDataDriver(nama) {
    return petaDriver.get(kunci(nama)) || null;
  }

  function departemenTransaksi(row) {
    // Prioritaskan kolom departemen langsung di transaksi,
    // jika tidak tersedia gunakan data Biodata driver.
    const langsung = ambilField(row, [
      "departement",
      "department",
      "departemen",
      "fungsi_departemen"
    ]);

    if (langsung) return langsung;

    const driver = cariDataDriver(namaDriverTransaksi(row));

    return driver?.department || "";
  }

  // ==========================================================
  // 8. PENCOCOKAN DEPARTEMEN
  // ==========================================================

  function cocokDepartemen(row, departemenTarget) {
    const aktual = kunci(departemenTransaksi(row));
    const target = kunci(departemenTarget);

    if (!aktual || !target) return false;

    // MANAGEMENT = SCM-ZONA 1 JAMBI
    const targetManagement = [
      "MANAGEMENTZONA1",
      "SCMZONA1JAMBI",
      "SCMZONA1"
    ];

    if (targetManagement.includes(target)) {
      return [
        "SCMZONA1JAMBI",
        "SCMZONA1",
        "MANAGEMENTZONA1",
        "MANAGEMENT"
      ].includes(aktual);
    }

    // SCM-POOL
    if (target === "SCMPOOL") {
      return aktual === "SCMPOOL";
    }

    // HHSE / SECURITY
    if (target === "HHSESECURITY") {
      return (
        aktual.includes("HHSE") ||
        aktual.includes("HSE") ||
        aktual.includes("SECURITY")
      );
    }

    // AMBULANCE
    if (target === "AMBULANCE") {
      return aktual.includes("AMBULANCE");
    }

    return aktual === target;
  }

  // ==========================================================
  // 9. FILTER BULAN
  // ==========================================================

  function bulanTerpilih() {
    return (
      document.getElementById("filterMonth")?.value ||
      document.getElementById("slideFilterMonth")?.value ||
      filterBulanAktif ||
      ""
    );
  }

  function filterBulan(records) {
    const bulan = bulanTerpilih();

    if (!bulan) return records;

    return records.filter(row =>
      bulanTransaksi(row) === bulan
    );
  }

  // ==========================================================
  // 10. RINGKASAN SPBI
  // ==========================================================

  function renderTotalSPBI(records) {
    Object.entries(daftarSPBI).forEach(([lokasi, id]) => {
      const total = records
        .filter(row =>
          kunci(lokasiTransaksi(row)) === kunci(lokasi)
        )
        .reduce((sum, row) => sum + qtyTransaksi(row), 0);

      const element = document.getElementById(id);

      if (element) {
        element.textContent = formatAngka(total);
      }
    });
  }

  // ==========================================================
  // 11. RINGKASAN DEPARTEMEN
  // ==========================================================

  function renderTotalDepartemen(records) {
    Object.entries(daftarDepartemen).forEach(([department, id]) => {
      const total = records
        .filter(row => cocokDepartemen(row, department))
        .reduce((sum, row) => sum + qtyTransaksi(row), 0);

      const element = document.getElementById(id);

      if (element) {
        element.textContent = formatAngka(total);
      }
    });
  }

  function renderRingkasan() {
    const records = filterBulan(transaksiBBM);

    renderTotalSPBI(records);
    renderTotalDepartemen(records);
  }

  // ==========================================================
  // 12. FRAME LAPORAN TERPISAH
  // ==========================================================

  function buatFrameLaporan() {
    let frame = document.getElementById("bbmReportFrame");

    if (frame) return frame;

    frame = document.createElement("section");
    frame.id = "bbmReportFrame";
    frame.className = "bbm-report-frame";

    const dashboard = document.querySelector(".dashboard");

    if (dashboard) {
      dashboard.appendChild(frame);
    } else {
      document.body.appendChild(frame);
    }

    return frame;
  }

  function bukaFrameLaporan() {
    const frame = buatFrameLaporan();

    frame.classList.add("active");
    frame.setAttribute("aria-live", "polite");

    setTimeout(() => {
      frame.scrollIntoView({
        behavior: "smooth",
        block: "start"
      });
    }, 50);
  }

  window.closeReportFrame = function () {
    const frame = document.getElementById("bbmReportFrame");

    if (frame) {
      frame.classList.remove("active");
      frame.innerHTML = "";
    }

    jenisLaporanAktif = "";
    nilaiLaporanAktif = "";
    filterCariAktif = "";
  };

  // ==========================================================
  // 13. KLIK KARTU
  // ==========================================================

  function bukaLaporan(jenis, nilai) {
    jenisLaporanAktif = jenis;
    nilaiLaporanAktif = nilai;

    filterCariAktif = "";

    bukaFrameLaporan();
    renderTabelDetail();
  }

  function pasangKlikKartu() {
    Object.entries(daftarSPBI).forEach(([nama, id]) => {
      const element = document.getElementById(id);
      const card = element?.closest(".glass-card");

      if (!card || card.dataset.bbmClickReady) return;

      card.dataset.bbmClickReady = "true";
      card.style.cursor = "pointer";
      card.setAttribute("role", "button");
      card.setAttribute("tabindex", "0");

      card.addEventListener("click", () => {
        bukaLaporan("location", nama);
      });

      card.addEventListener("keydown", event => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          bukaLaporan("location", nama);
        }
      });
    });

    Object.entries(daftarDepartemen).forEach(([nama, id]) => {
      const element = document.getElementById(id);
      const card = element?.closest(".glass-card");

      if (!card || card.dataset.bbmClickReady) return;

      card.dataset.bbmClickReady = "true";
      card.style.cursor = "pointer";
      card.setAttribute("role", "button");
      card.setAttribute("tabindex", "0");

      card.addEventListener("click", () => {
        bukaLaporan("department", nama);
      });

      card.addEventListener("keydown", event => {
        if (event.key === "Enter" || event.key === " ") {
          event.preventDefault();
          bukaLaporan("department", nama);
        }
      });
    });
  }

  // ==========================================================
  // 14. FILTER DATA LAPORAN
  // ==========================================================

  function dataUntukLaporan() {
    let records = filterBulan(transaksiBBM);

    if (jenisLaporanAktif === "location") {
      records = records.filter(row =>
        kunci(lokasiTransaksi(row)) ===
        kunci(nilaiLaporanAktif)
      );
    }

    if (jenisLaporanAktif === "department") {
      records = records.filter(row =>
        cocokDepartemen(row, nilaiLaporanAktif)
      );
    }

    if (filterCariAktif) {
      const query = kunci(filterCariAktif);

      records = records.filter(row => {
        const gabungan = [
          tanggalISO(row),
          nopolTransaksi(row),
          namaDriverTransaksi(row),
          lokasiTransaksi(row),
          departemenTransaksi(row)
        ].map(kunci).join(" ");

        return gabungan.includes(query);
      });
    }

    return records.sort((a, b) =>
      tanggalISO(b).localeCompare(tanggalISO(a))
    );
  }

  // ==========================================================
  // 15. HTML BARIS TABEL
  // ==========================================================

  function barisTabel(records) {
    const laporanSPBI = jenisLaporanAktif === "location";

    return records.map(row => {
      const tanggal = escapeHTML(formatTanggal(tanggalISO(row)));
      const nopol = escapeHTML(nopolTransaksi(row) || "-");
      const driverName = namaDriverTransaksi(row) || "-";
      const driverSafe = escapeHTML(driverName);
      const qty = formatAngka(qtyTransaksi(row));

      if (laporanSPBI) {
        return `
          <tr>
            <td>${tanggal}</td>
            <td>${nopol}</td>
            <td>${driverSafe}</td>
            <td>${escapeHTML(lokasiTransaksi(row) || "-")}</td>
            <td class="number-cell">${qty}</td>
          </tr>
        `;
      }

      const driver = cariDataDriver(driverName);
      const photo = driver?.photo || "";

      return `
        <tr>
          <td>${tanggal}</td>
          <td>${nopol}</td>
          <td>${driverSafe}</td>
          <td class="driver-photo-cell">
            ${
              photo
                ? `<img src="${escapeHTML(photo)}"
                     alt="Foto ${driverSafe}"
                     loading="lazy"
                     onerror="this.style.display='none'">`
                : `<span class="no-driver-photo">Foto tidak tersedia</span>`
            }
          </td>
          <td class="number-cell">${qty}</td>
        </tr>
      `;
    }).join("");
  }

  // ==========================================================
  // 16. RENDER TABEL DETAIL PADA FRAME SENDIRI
  // ==========================================================

  function renderTabelDetail() {
    const frame = document.getElementById("bbmReportFrame");

    if (!frame) return;

    const records = dataUntukLaporan();
    const laporanSPBI = jenisLaporanAktif === "location";

    const totalLiter = records.reduce(
      (sum, row) => sum + qtyTransaksi(row), 0
    );

    const judul = laporanSPBI
      ? `LAPORAN PENGISIAN ${nilaiLaporanAktif}`
      : `LAPORAN DEPARTEMEN ${nilaiLaporanAktif}`;

    const header = laporanSPBI
      ? `
        <th>Tanggal</th>
        <th>KRP Nopol</th>
        <th>Driver</th>
        <th>Tempat Pengisian</th>
        <th>Total Pengisian (L)</th>
      `
      : `
        <th>Tanggal</th>
        <th>KRP Nopol</th>
        <th>Driver</th>
        <th>Foto Driver</th>
        <th>Total Pengisian (L)</th>
      `;

    frame.innerHTML = `
      <div class="detail-report">

        <div class="detail-report-header">
          <div>
            <span class="report-eyebrow">
              FUEL EFFICIENCY MONITORING SYSTEM
            </span>
            <h2>${escapeHTML(judul)}</h2>
            <p>PERTAMINA FIELD JAMBI & KRP ZONA 1 JAMBI</p>
          </div>

          <button type="button" class="report-back-button"
            onclick="closeReportFrame()">
            ← KEMBALI KE DASHBOARD
          </button>
        </div>

        <div class="detail-report-tools">
          <div class="report-filter">
            <label for="reportMonthFilter">PILIH BULAN</label>
            <input type="month" id="reportMonthFilter"
              value="${escapeHTML(bulanTerpilih())}">
          </div>

          <div class="report-search">
            <label for="reportSearchInput">PENCARIAN</label>
            <input type="search" id="reportSearchInput"
              placeholder="Cari tanggal, nopol, driver..."
              value="${escapeHTML(filterCariAktif)}">
          </div>

          <button type="button" id="reportRefreshButton">
            ↻ Refresh
          </button>

          <button type="button" id="reportExportButton">
            <span>📊</span> Download Excel
          </button>
        </div>

        <div class="detail-kpi">
          <div class="detail-kpi-card">
            <span>TOTAL TRANSAKSI</span>
            <strong>${formatAngka(records.length)}</strong>
          </div>

          <div class="detail-kpi-card">
            <span>TOTAL KONSUMSI BBM</span>
            <strong>${formatAngka(totalLiter)} L</strong>
          </div>
        </div>

        <div class="detail-table-wrapper">
          ${
            records.length
              ? `
                <table class="detail-bbm-table">
                  <thead><tr>${header}</tr></thead>
                  <tbody>${barisTabel(records)}</tbody>
                  <tfoot>
                    <tr>
                      <td colspan="4">TOTAL PENGISIAN</td>
                      <td class="number-cell">
                        ${formatAngka(totalLiter)} L
                      </td>
                    </tr>
                  </tfoot>
                </table>
              `
              : `
                <div class="dashboard-empty">
                  <h3>DATA TIDAK DITEMUKAN</h3>
                  <p>Belum ada transaksi sesuai laporan dan filter ini.</p>
                </div>
              `
          }
        </div>

        <div class="report-footer">
          Menampilkan ${formatAngka(records.length)} transaksi
        </div>

      </div>
    `;

    // Event filter bulan pada frame laporan
    document
      .getElementById("reportMonthFilter")
      ?.addEventListener("change", event => {
        filterBulanAktif = event.target.value;

        const mainMonth = document.getElementById("filterMonth");
        const slideMonth = document.getElementById("slideFilterMonth");

        if (mainMonth) mainMonth.value = filterBulanAktif;
        if (slideMonth) slideMonth.value = filterBulanAktif;

        renderRingkasan();
        renderChart();
        renderTabelDetail();
      });

    // Event pencarian
    document
      .getElementById("reportSearchInput")
      ?.addEventListener("input", event => {
        filterCariAktif = event.target.value;
        renderTabelDetail();
      });

    // Refresh
    document
      .getElementById("reportRefreshButton")
      ?.addEventListener("click", () => {
        muatDashboard(true);
      });

    // Download Excel
    document
      .getElementById("reportExportButton")
      ?.addEventListener("click", downloadExcel);
  }

  // ==========================================================
  // 17. DOWNLOAD EXCEL (.xlsx)
  // HEADER LENGKAP + FOTO DRIVER DARI SUPABASE
  // SUMBER FOTO: public.driver.photo_driver
  // JPG / JPEG / PNG / WEBP → JPEG
  // ==========================================================

  async function downloadExcel() {

    if (typeof ExcelJS === "undefined") {
      console.error("Library ExcelJS belum dimuat.");
      alert("Library Excel belum dimuat. Silakan refresh halaman.");
      return;
    }

    const records = dataUntukLaporan();
    const laporanSPBI = jenisLaporanAktif === "location";

    if (!records.length) {
      alert("Tidak ada data untuk di-download.");
      return;
    }

    const judul = laporanSPBI
      ? `LAPORAN PENGISIAN ${nilaiLaporanAktif}`
      : `LAPORAN DEPARTEMEN ${nilaiLaporanAktif}`;

    const totalLiter = records.reduce(
      (sum, row) => sum + qtyTransaksi(row), 0
    );

    const periode = bulanTerpilih() || "Semua Bulan";

    // ========================================================
    // HELPER NORMALISASI URL FOTO GITHUB
    // RAW GITHUB DAN GITHUB BLOB
    // ========================================================

    function normalisasiFotoUrl(url) {

      let fotoUrl = String(url || "").trim();

      if (!fotoUrl) {
        return "";
      }

      try {

        const parsedUrl = new URL(fotoUrl);

        // RAW GITHUB:
        // https://raw.githubusercontent.com/user/repo/main/foto.png?raw=true

        if (
          parsedUrl.hostname === "raw.githubusercontent.com"
        ) {

          // Hapus parameter ?raw=true
          parsedUrl.search = "";
          parsedUrl.hash = "";

          return parsedUrl.toString();
        }

        // GITHUB BLOB:
        // https://github.com/user/repo/blob/main/foto.png?raw=true

        if (
          parsedUrl.hostname === "github.com" &&
          parsedUrl.pathname.includes("/blob/")
        ) {

          const pathRaw = parsedUrl.pathname
            .replace(/^\/+/, "")
            .replace("/blob/", "/");

          return "https://raw.githubusercontent.com/" + pathRaw;
        }

        return fotoUrl;

      } catch (err) {

        console.warn(
          "URL foto tidak dapat dinormalisasi:",
          fotoUrl,
          err?.message || String(err)
        );

        return fotoUrl;
      }
    }

    // ========================================================
    // HELPER KONVERSI FOTO KE JPEG
    // ========================================================

    async function convertFotoKeJpeg(photoUrl) {

      if (!photoUrl) {
        throw new Error("URL foto kosong.");
      }

      const directUrl = normalisasiFotoUrl(photoUrl);

      console.log("URL FOTO ASLI:", photoUrl);
      console.log("URL FOTO NORMAL:", directUrl);

      let response;

      try {

        response = await fetch(directUrl, {
          method: "GET",
          mode: "cors",
          cache: "no-cache"
        });

      } catch (err) {

        throw new Error(
          "Fetch/CORS gagal: " +
          (err?.message || String(err))
        );

      }

      if (!response.ok) {
        throw new Error(
          `HTTP ${response.status}: ${response.statusText}`
        );
      }

      const blob = await response.blob();

      console.log("INFORMASI FOTO:", {
        url: directUrl,
        contentType: blob.type,
        ukuranByte: blob.size
      });

      if (!blob.size) {
        throw new Error("File foto kosong.");
      }

      if (!blob.type.startsWith("image/")) {
        throw new Error(
          "URL bukan gambar. Content-Type: " + blob.type
        );
      }

      const bitmap = await createImageBitmap(blob);

      const MAX_SIZE = 600;

      const scale = Math.min(
        1,
        MAX_SIZE / Math.max(bitmap.width, bitmap.height)
      );

      const width = Math.max(
        1,
        Math.round(bitmap.width * scale)
      );

      const height = Math.max(
        1,
        Math.round(bitmap.height * scale)
      );

      const canvas = document.createElement("canvas");

      canvas.width = width;
      canvas.height = height;

      const ctx = canvas.getContext("2d");

      if (!ctx) {
        bitmap.close();
        throw new Error("Canvas tidak tersedia.");
      }

      ctx.fillStyle = "#FFFFFF";
      ctx.fillRect(0, 0, width, height);

      ctx.drawImage(bitmap, 0, 0, width, height);

      bitmap.close();

      const jpegBlob = await new Promise((resolve, reject) => {

        canvas.toBlob(
          result => {
            if (result) {
              resolve(result);
            } else {
              reject(new Error("Konversi JPEG gagal."));
            }
          },
          "image/jpeg",
          0.85
        );

      });

      const buffer = await jpegBlob.arrayBuffer();

      if (!buffer.byteLength) {
        throw new Error("Hasil JPEG kosong.");
      }

      return new Uint8Array(buffer);
    }

    // ========================================================
    // HELPER MENGAMBIL FOTO DARI DATA DRIVER SUPABASE
    // SUMBER UTAMA: photo_driver
    // ========================================================

    function ambilFotoDriver(namaDriver) {

      const dataDriver = cariDataDriver(namaDriver);

      if (!dataDriver) {
        console.warn(
          "Data driver tidak ditemukan:",
          namaDriver
        );
        return "";
      }

      // Kolom asli tabel public.driver
      const photoUrl =
        dataDriver.photo_driver ||
        dataDriver.photoDriver ||
        dataDriver.photo ||
        dataDriver.foto ||
        dataDriver.foto_driver ||
        dataDriver.url_foto ||
        "";

      if (!photoUrl) {
        console.warn(
          "Kolom photo_driver kosong:",
          dataDriver.nama_driver
        );
        return "";
      }

      return normalisasiFotoUrl(photoUrl);
    }

    // ========================================================
    // BUAT WORKBOOK & WORKSHEET
    // ========================================================

    const wb = new ExcelJS.Workbook();

    wb.creator = "Fuel Efficiency Monitoring System";
    wb.created = new Date();

    const safeSheetName = (nilaiLaporanAktif || "Dashboard")
      .replace(/[\\\/\?\*\[\]:]/g, " ")
      .slice(0, 31) || "Dashboard";

    const ws = wb.addWorksheet(safeSheetName);

    // ========================================================
    // LEBAR KOLOM
    // ========================================================

    ws.columns = laporanSPBI
      ? [
          { width: 14 },
          { width: 18 },
          { width: 28 },
          { width: 24 },
          { width: 22 }
        ]
      : [
          { width: 14 },
          { width: 18 },
          { width: 28 },
          { width: 14 },
          { width: 22 }
        ];

    // ========================================================
    // HEADER BARIS 1–3
    // ========================================================

    ws.mergeCells("A1:E1");

    const cellJudul = ws.getCell("A1");

    cellJudul.value = judul;
    cellJudul.font = {
      bold: true,
      size: 16,
      color: { argb: "FF0B3D6B" }
    };
    cellJudul.alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    ws.getRow(1).height = 28;

    ws.mergeCells("A2:E2");

    const cellSub = ws.getCell("A2");

    cellSub.value =
      "PERTAMINA FIELD JAMBI & KRP ZONA 1 JAMBI";

    cellSub.font = {
      bold: true,
      size: 11,
      color: { argb: "FF1E5F8C" }
    };
    cellSub.alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    ws.getRow(2).height = 20;

    ws.mergeCells("A3:E3");

    const cellInfo = ws.getCell("A3");

    cellInfo.value =
      `Periode: ${periode}   |   Total Transaksi: ${records.length}   |   ` +
      `Total Konsumsi BBM: ${formatAngka(totalLiter)} L`;

    cellInfo.font = {
      italic: true,
      size: 10,
      color: { argb: "FF2E6B99" }
    };
    cellInfo.alignment = {
      horizontal: "center",
      vertical: "middle"
    };

    ws.getRow(3).height = 18;
    ws.getRow(4).height = 6;

    // ========================================================
    // HEADER KOLOM BARIS 5
    // ========================================================

    const headers = laporanSPBI
      ? [
          "Tanggal",
          "KRP Nopol",
          "Driver",
          "Tempat Pengisian",
          "Total Pengisian (L)"
        ]
      : [
          "Tanggal",
          "KRP Nopol",
          "Driver",
          "Foto Driver",
          "Total Pengisian (L)"
        ];

    const headerRow = ws.getRow(5);

    headerRow.values = headers;
    headerRow.height = 26;

    headers.forEach((_, idx) => {

      const cell = headerRow.getCell(idx + 1);

      cell.font = {
        bold: true,
        color: { argb: "FFFFFFFF" },
        size: 11
      };

      cell.alignment = {
        horizontal: "center",
        vertical: "middle"
      };

      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF102E50" }
      };

      cell.border = {
        top: { style: "thin", color: { argb: "FF4DA0D8" } },
        bottom: { style: "thin", color: { argb: "FF4DA0D8" } },
        left: { style: "thin", color: { argb: "FF4DA0D8" } },
        right: { style: "thin", color: { argb: "FF4DA0D8" } }
      };

    });

    // ========================================================
    // DATA ROWS
    // ========================================================

    const dataStartRow = 6;
    const imageTasks = [];

    records.forEach((row, i) => {

      const rowIdx = dataStartRow + i;
      const excelRow = ws.getRow(rowIdx);

      // KOLOM A — TANGGAL

      const isoDate = tanggalISO(row);
      const tanggalCell = excelRow.getCell(1);

      if (isoDate) {

        const d = new Date(isoDate + "T00:00:00");

        if (!isNaN(d.getTime())) {
          tanggalCell.value = d;
          tanggalCell.numFmt = "DD/MM/YYYY";
        } else {
          tanggalCell.value = isoDate;
        }

      } else {
        tanggalCell.value = "-";
      }

      tanggalCell.alignment = {
        horizontal: "center",
        vertical: "middle"
      };

      // KOLOM B — NOPOL

      const nopolCell = excelRow.getCell(2);

      nopolCell.value = nopolTransaksi(row) || "-";
      nopolCell.alignment = {
        horizontal: "center",
        vertical: "middle"
      };

      // KOLOM C — DRIVER

      const namaDriver = namaDriverTransaksi(row);

      const driverCell = excelRow.getCell(3);

      driverCell.value = namaDriver || "-";
      driverCell.alignment = {
        horizontal: "left",
        vertical: "middle"
      };

      // KOLOM D — LOKASI ATAU FOTO DRIVER

      const col4 = excelRow.getCell(4);

      if (laporanSPBI) {

        col4.value = lokasiTransaksi(row) || "-";

        col4.alignment = {
          horizontal: "center",
          vertical: "middle"
        };

        excelRow.height = 22;

      } else {

        col4.value = "";

        col4.alignment = {
          horizontal: "center",
          vertical: "middle"
        };

        excelRow.height = 52;

        // PENGAMBILAN FOTO DARI SUPABASE
        // TABEL: public.driver
        // KOLOM: photo_driver

        const photoUrl = ambilFotoDriver(namaDriver);

        if (photoUrl) {

          imageTasks.push({
            rowIdx,
            namaDriver,
            photoUrl
          });

        } else {

          col4.value = "Foto tidak tersedia";

          col4.font = {
            italic: true,
            size: 9,
            color: { argb: "FF888888" }
          };

        }

      }

      // KOLOM E — TOTAL PENGISIAN

      const qtyCell = excelRow.getCell(5);

      qtyCell.value = qtyTransaksi(row);
      qtyCell.numFmt = "#,##0.00";

      qtyCell.alignment = {
        horizontal: "right",
        vertical: "middle"
      };

      // BORDER

      for (let c = 1; c <= 5; c++) {

        excelRow.getCell(c).border = {
          top: { style: "thin", color: { argb: "FFD0DCE5" } },
          bottom: { style: "thin", color: { argb: "FFD0DCE5" } },
          left: { style: "thin", color: { argb: "FFD0DCE5" } },
          right: { style: "thin", color: { argb: "FFD0DCE5" } }
        };

      }

    });

    // ========================================================
    // TOTAL ROW
    // ========================================================

    const totalRowIdx = dataStartRow + records.length;
    const totalRow = ws.getRow(totalRowIdx);

    totalRow.height = 24;

    totalRow.getCell(4).value = "TOTAL PENGISIAN";

    totalRow.getCell(4).font = {
      bold: true,
      color: { argb: "FFFFFFFF" },
      size: 11
    };

    totalRow.getCell(4).alignment = {
      horizontal: "right",
      vertical: "middle"
    };

    totalRow.getCell(5).value = totalLiter;
    totalRow.getCell(5).numFmt = "#,##0.00";

    totalRow.getCell(5).font = {
      bold: true,
      color: { argb: "FFFFFFFF" },
      size: 11
    };

    totalRow.getCell(5).alignment = {
      horizontal: "right",
      vertical: "middle"
    };

    for (let c = 1; c <= 5; c++) {

      const cell = totalRow.getCell(c);

      cell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FF102E50" }
      };

      cell.border = {
        top: { style: "thin", color: { argb: "FF4DA0D8" } },
        bottom: { style: "thin", color: { argb: "FF4DA0D8" } },
        left: { style: "thin", color: { argb: "FF4DA0D8" } },
        right: { style: "thin", color: { argb: "FF4DA0D8" } }
      };

    }

    // ========================================================
    // EMBED FOTO DRIVER KE EXCEL
    // FOTO DIAMBIL DARI photo_driver SUPABASE
    // ========================================================

    if (!laporanSPBI && imageTasks.length > 0) {

      const imageCache = new Map();

      let fotoBerhasil = 0;
      let fotoGagal = 0;

      for (const { rowIdx, namaDriver, photoUrl } of imageTasks) {

        try {

          let imgId = imageCache.get(photoUrl);

          if (imgId === undefined) {

            console.log(
              "Mengambil foto driver:",
              namaDriver,
              photoUrl
            );

            const imageBuffer =
              await convertFotoKeJpeg(photoUrl);

            imgId = wb.addImage({
              buffer: imageBuffer,
              extension: "jpeg"
            });

            imageCache.set(photoUrl, imgId);

          }

          // SISIPKAN FOTO KE KOLOM D

          ws.addImage(imgId, {

            tl: {
              col: 3.10,
              row: rowIdx - 1 + 0.08
            },

            ext: {
              width: 60,
              height: 60
            },

            editAs: "oneCell"

          });

          fotoBerhasil++;

        } catch (err) {

          fotoGagal++;

          const pesanError =
            err?.message || String(err);

          console.error(
            "FOTO GAGAL BARIS:",
            rowIdx,
            "DRIVER:",
            namaDriver,
            "URL:",
            photoUrl,
            "ERROR:",
            pesanError,
            err
          );

          const cell = ws.getRow(rowIdx).getCell(4);

          cell.value = "Foto gagal dimuat";

          cell.font = {
            italic: true,
            size: 9,
            color: { argb: "FFAA5555" }
          };

          cell.alignment = {
            horizontal: "center",
            vertical: "middle"
          };

        }

      }

      console.log("==================================");
      console.log("HASIL EXPORT FOTO DRIVER");
      console.log("Total foto:", imageTasks.length);
      console.log("Foto berhasil:", fotoBerhasil);
      console.log("Foto gagal:", fotoGagal);
      console.log("==================================");

    }

    // ========================================================
    // FREEZE HEADER BARIS 1–5
    // ========================================================

    ws.views = [
      {
        state: "frozen",
        xSplit: 0,
        ySplit: 5
      }
    ];

    // ========================================================
    // SIMPAN DAN DOWNLOAD FILE EXCEL
    // ========================================================

    const safeFile = (nilaiLaporanAktif || "Dashboard")
      .replace(/[\\\/\?\*\[\]:]/g, "_");

    const buffer = await wb.xlsx.writeBuffer();

    const blob = new Blob(
      [buffer],
      {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      }
    );

    const url = URL.createObjectURL(blob);

    const link = document.createElement("a");

    link.href = url;

    link.download = `Laporan_BBM_${safeFile}.xlsx`;

    document.body.appendChild(link);

    link.click();

    link.remove();

    setTimeout(() => {
      URL.revokeObjectURL(url);
    }, 1000);

  }

  // ==========================================================
  // 18. FILTER BULAN DASHBOARD UTAMA
  // ==========================================================

  function pasangFilterBulan() {
    const mainMonth = document.getElementById("filterMonth");
    const slideMonth = document.getElementById("slideFilterMonth");

    mainMonth?.addEventListener("change", () => {
      filterBulanAktif = mainMonth.value;

      if (slideMonth) slideMonth.value = mainMonth.value;

      renderRingkasan();
      renderChart();

      if (jenisLaporanAktif) renderTabelDetail();
    });

    slideMonth?.addEventListener("change", () => {
      filterBulanAktif = slideMonth.value;

      if (mainMonth) mainMonth.value = slideMonth.value;

      renderRingkasan();
      renderChart();

      if (jenisLaporanAktif) renderTabelDetail();
    });
  }

  // ==========================================================
  // 19. MUAT ULANG DATA
  // ==========================================================

  async function muatDashboard(force = false) {
    if (sedangMemuat) return;

    sedangMemuat = true;

    try {
      const [transaksi, driver] = await Promise.all([
        ambilSemuaData(TABLE_TRANSAKSI),
        ambilSemuaData(TABLE_DRIVER)
      ]);

      transaksiBBM = transaksi;
      dataDriver = driver;

      bangunPetaDriver();

      console.log("Jumlah transaksi BBM:", transaksiBBM.length);
      console.log("Jumlah data driver:", dataDriver.length);

      // Diagnostik khusus SCM-POOL
      const scmRows = transaksiBBM.filter(row =>
        cocokDepartemen(row, "SCM-POOL")
      );

      console.log("Transaksi SCM-POOL ditemukan:", scmRows.length);

      if (scmRows.length === 0) {
        console.warn(
          "SCM-POOL belum ditemukan. Periksa nilai departement " +
          "di tabel driver dan kecocokan nama driver."
        );

        console.table(
          dataDriver.map(row => ({
            nama_driver: ambilField(row, [
              "nama_driver", "namaDriver", "driver", "nama"
            ]),
            departement: ambilField(row, [
              "departement", "department", "departemen"
            ])
          }))
        );
      }

      renderRingkasan();
      renderChart();

      if (jenisLaporanAktif) {
        renderTabelDetail();
      }

    } catch (error) {
      console.error("Gagal memuat dashboard:", error);

      const frame = document.getElementById("bbmReportFrame");

      if (frame && frame.classList.contains("active")) {
        frame.innerHTML = `
          <div class="dashboard-empty">
            <h3>GAGAL MEMUAT DATA</h3>
            <p>${escapeHTML(error.message)}</p>
            <button onclick="refreshDashboard()">
              Coba Lagi
            </button>
          </div>
        `;
      }

    } finally {
      sedangMemuat = false;
    }
  }

  // ==========================================================
  // 20. FUNGSI GLOBAL
  // ==========================================================

  window.refreshDashboard = () => muatDashboard(true);

  window.loadDashboardData = () => muatDashboard(true);

  // Slide panel hanya untuk fungsi buka/tutup.
  // Tidak ada tabel laporan yang dimasukkan ke filterPanelContent.

  // ==========================================================
  // 21. CHART MONITORING (SLIDE PANEL) — LINE CHART
  //    Mode filter MUTUALLY EXCLUSIVE:
  //    - Pilih DEPARTEMEN  → chart departemen saja (lokasi di-clear)
  //    - Pilih LOKASI      → chart lokasi saja (departemen di-clear)
  //    - Keduanya kosong   → chart semua data bulan tersebut
  // ==========================================================

  // Kumpulkan data untuk chart berdasarkan filter aktif
  function dataUntukChart() {
    const bulan =
      document.getElementById("slideFilterMonth")?.value ||
      document.getElementById("filterMonth")?.value ||
      filterBulanAktif ||
      "";

    const dept = document.getElementById("filterDepartment")?.value || "";
    const loc  = document.getElementById("filterLocation")?.value || "";

    let records = transaksiBBM;

    if (bulan) {
      records = records.filter(row => bulanTransaksi(row) === bulan);
    }

    // ⚡ Mutually exclusive: kalau dept diisi, hanya filter dept
    //    Kalau loc diisi, hanya filter loc
    //    (keduanya tidak akan terisi bersamaan karena UI clear)
    if (dept) {
      records = records.filter(row => cocokDepartemen(row, dept));
    } else if (loc) {
      records = records.filter(row =>
        kunci(lokasiTransaksi(row)) === kunci(loc)
      );
    }

    // Group by tanggal → total qty
    const map = new Map();
    records.forEach(row => {
      const tgl = tanggalISO(row);
      if (!tgl) return;
      const qty = qtyTransaksi(row);
      map.set(tgl, (map.get(tgl) || 0) + qty);
    });

    const dates = [...map.keys()].sort();

    return {
      labels: dates.map(d => formatTanggal(d)),
      values: dates.map(d => map.get(d)),
      total: dates.reduce((s, d) => s + map.get(d), 0),
      count: records.length,
      bulan, dept, loc
    };
  }

  function buildChartTitle(data) {
    if (data.dept) {
      return `Grafik Konsumsi BBM — Departemen ${data.dept}` +
             (data.bulan ? `  |  Bulan: ${data.bulan}` : "");
    }
    if (data.loc) {
      return `Grafik Konsumsi BBM — ${data.loc}` +
             (data.bulan ? `  |  Bulan: ${data.bulan}` : "");
    }
    if (data.bulan) {
      return `Grafik Konsumsi BBM — Bulan ${data.bulan}`;
    }
    return "Grafik Konsumsi BBM Per Tanggal";
  }

  function renderChart() {
    const container = document.getElementById("filterPanelContent");
    if (!container) return;

    // Siapkan struktur DOM sekali saja
    let wrapper = container.querySelector(".chart-wrapper");
    if (!wrapper) {
      container.innerHTML = `
        <div class="chart-wrapper">
          <div class="chart-summary">
            <div class="chart-summary-item">
              <span>TOTAL TRANSAKSI</span>
              <strong id="chartTotalTrx">—</strong>
            </div>
            <div class="chart-summary-item">
              <span>TOTAL KONSUMSI BBM</span>
              <strong id="chartTotalLiter">—</strong>
            </div>
          </div>
          <div class="chart-canvas-wrapper">
            <canvas id="bbmChart"></canvas>
          </div>
          <div class="chart-empty-message" id="chartEmptyMessage" style="display:none;">
            <h3>DATA TIDAK DITEMUKAN</h3>
            <p>Belum ada transaksi untuk filter ini.</p>
          </div>
        </div>
      `;
      wrapper = container.querySelector(".chart-wrapper");
    }

    const data = dataUntukChart();

    // Update ringkasan angka
    const trxEl = document.getElementById("chartTotalTrx");
    const litEl = document.getElementById("chartTotalLiter");
    if (trxEl) trxEl.textContent = formatAngka(data.count);
    if (litEl) litEl.textContent = formatAngka(data.total) + " L";

    const canvas   = document.getElementById("bbmChart");
    const emptyMsg = document.getElementById("chartEmptyMessage");
    if (!canvas) return;

    // Tidak ada data → tampilkan pesan kosong
    if (!data.labels.length) {
      canvas.style.display = "none";
      if (emptyMsg) emptyMsg.style.display = "block";
      if (chartInstance) {
        chartInstance.destroy();
        chartInstance = null;
      }
      return;
    }

    canvas.style.display = "block";
    if (emptyMsg) emptyMsg.style.display = "none";

    if (typeof Chart === "undefined") {
      console.warn("Chart.js belum dimuat. Chart tidak dapat ditampilkan.");
      return;
    }

    if (chartInstance) chartInstance.destroy();

    const ctx = canvas.getContext("2d");

    // ⚡ Gradient fill area di bawah line
    const fillGradient = ctx.createLinearGradient(0, 0, 0, 320);
    fillGradient.addColorStop(0, "rgba(77, 208, 255, 0.45)");
    fillGradient.addColorStop(1, "rgba(77, 208, 255, 0.02)");

    chartInstance = new Chart(ctx, {
      type: "line",
      data: {
        labels: data.labels,
        datasets: [{
          label: "Total Konsumsi BBM (L)",
          data: data.values,
          borderColor: "#4dd0ff",
          backgroundColor: fillGradient,
          borderWidth: 3,
          fill: true,
          tension: 0.35,
          pointBackgroundColor: "#4dd0ff",
          pointBorderColor: "#ffffff",
          pointBorderWidth: 2,
          pointRadius: 5,
          pointHoverRadius: 8,
          pointHoverBackgroundColor: "#ffffff",
          pointHoverBorderColor: "#4dd0ff",
          pointHoverBorderWidth: 3
        }]
      },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 600, easing: "easeOutQuart" },
        interaction: {
          mode: "index",
          intersect: false
        },
        plugins: {
          legend: {
            labels: {
              color: "#eaf6ff",
              font: { weight: "bold", size: 12 },
              usePointStyle: true,
              pointStyle: "circle",
              padding: 14
            }
          },
          title: {
            display: true,
            text: buildChartTitle(data),
            color: "#eaf6ff",
            font: { size: 14, weight: "bold" },
            padding: { bottom: 12 }
          },
          tooltip: {
            backgroundColor: "rgba(10, 30, 55, 0.95)",
            borderColor: "#4dd0ff",
            borderWidth: 1,
            titleColor: "#eaf6ff",
            bodyColor: "#eaf6ff",
            padding: 10,
            displayColors: false,
            callbacks: {
              label: ctx => `Total: ${formatAngka(ctx.parsed.y)} L`
            }
          }
        },
        scales: {
          x: {
            ticks: {
              color: "#9fc4e0",
              maxRotation: 45,
              minRotation: 0,
              font: { size: 11 }
            },
            grid: { color: "rgba(120, 190, 255, 0.08)" }
          },
          y: {
            beginAtZero: true,
            ticks: {
              color: "#9fc4e0",
              callback: v => formatAngka(v),
              font: { size: 11 }
            },
            grid: { color: "rgba(120, 190, 255, 0.15)" }
          }
        }
      }
    });
  }

  // Pasang listener untuk dropdown filter chart
  // ⚡ Mode mutually exclusive:
  //    pilih DEPARTEMEN → otomatis kosongkan TEMPAT PENGISIAN
  //    pilih TEMPAT PENGISIAN → otomatis kosongkan DEPARTEMEN
  function pasangFilterChart() {
    const deptSel = document.getElementById("filterDepartment");
    const locSel  = document.getElementById("filterLocation");
    const monthIn = document.getElementById("slideFilterMonth");

    deptSel?.addEventListener("change", () => {
      // Kalau departemen dipilih, kosongkan tempat pengisian
      if (deptSel.value && locSel) {
        locSel.value = "";
      }
      renderChart();
    });

    locSel?.addEventListener("change", () => {
      // Kalau tempat pengisian dipilih, kosongkan departemen
      if (locSel.value && deptSel) {
        deptSel.value = "";
      }
      renderChart();
    });

    monthIn?.addEventListener("change", () => {
      filterBulanAktif = monthIn.value;

      const mainMonth = document.getElementById("filterMonth");
      if (mainMonth) mainMonth.value = monthIn.value;

      renderRingkasan();
      renderChart();

      if (jenisLaporanAktif) renderTabelDetail();
    });
  }

  // ==========================================================
  // 22. INISIALISASI
  // ==========================================================

  function init() {
    pasangKlikKartu();
    pasangFilterBulan();
    pasangFilterChart();

    buatFrameLaporan();
    renderChart();

    muatDashboard();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init, {
      once: true
    });
  } else {
    init();
  }

})();