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

  const db = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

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
    RAM: "totalRAM",
    WOWS: "totalWOWS",
    PRODUKSI: "totalPRODUKSI",
    "HHSE / SECURITY": "totalHHSE",
    "MANAGEMENT ZONA1": "totalMANAGEMENT",
    AMBULANCE: "totalAMBULANCE"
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
    return String(value ?? "").replace(
      /[&<>"']/g,
      (char) =>
        ({
          "&": "&amp;",
          "<": "&lt;",
          ">": "&gt;",
          '"': "&quot;",
          "'": "&#039;"
        }[char])
    );
  }

  function angka(value) {
    if (typeof value === "number") return value;

    const parsed = Number(String(value ?? "0").replace(",", "."));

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
      if (obj[nama] !== undefined && obj[nama] !== null && obj[nama] !== "") {
        return obj[nama];
      }
    }

    // Pencarian tanpa membedakan huruf besar/kecil
    const keys = Object.keys(obj);

    for (const nama of kandidat) {
      const ditemukan = keys.find(
        (key) => key.toLowerCase() === nama.toLowerCase()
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
    return ambilField(row, ["tanggal", "date", "Date", "tgl"]);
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
    return ambilField(row, ["driver", "nama_driver", "namaDriver", "Driver"]);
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
    return angka(
      ambilField(row, [
        "qty",
        "QTY (L)",
        "qty_l",
        "total_pengisian",
        "jumlah_liter"
      ])
    );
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
        throw new Error(`Tabel ${namaTabel}: ${error.message}`);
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

    dataDriver.forEach((driver) => {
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
    const targetManagement = ["MANAGEMENTZONA1", "SCMZONA1JAMBI", "SCMZONA1"];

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

    return records.filter((row) => bulanTransaksi(row) === bulan);
  }

  // ==========================================================
  // 10. RINGKASAN SPBI
  // ==========================================================

  function renderTotalSPBI(records) {
    Object.entries(daftarSPBI).forEach(([lokasi, id]) => {
      const total = records
        .filter((row) => kunci(lokasiTransaksi(row)) === kunci(lokasi))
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
        .filter((row) => cocokDepartemen(row, department))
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

      card.addEventListener("keydown", (event) => {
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

      card.addEventListener("keydown", (event) => {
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
      records = records.filter(
        (row) => kunci(lokasiTransaksi(row)) === kunci(nilaiLaporanAktif)
      );
    }

    if (jenisLaporanAktif === "department") {
      records = records.filter((row) =>
        cocokDepartemen(row, nilaiLaporanAktif)
      );
    }

    if (filterCariAktif) {
      const query = kunci(filterCariAktif);

      records = records.filter((row) => {
        const gabungan = [
          tanggalISO(row),
          nopolTransaksi(row),
          namaDriverTransaksi(row),
          lokasiTransaksi(row),
          departemenTransaksi(row)
        ]
          .map(kunci)
          .join(" ");

        return gabungan.includes(query);
      });
    }

    return records.sort((a, b) => tanggalISO(b).localeCompare(tanggalISO(a)));
  }

  // ==========================================================
  // 15. HTML BARIS TABEL
  // ==========================================================

  function barisTabel(records) {
    const laporanSPBI = jenisLaporanAktif === "location";

    return records
      .map((row) => {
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
      })
      .join("");
  }

  // ==========================================================
  // 16. RENDER TABEL DETAIL PADA FRAME SENDIRI
  // ==========================================================

  function renderTabelDetail() {
    const frame = document.getElementById("bbmReportFrame");

    if (!frame) return;

    const records = dataUntukLaporan();
    const laporanSPBI = jenisLaporanAktif === "location";

    const totalLiter = records.reduce((sum, row) => sum + qtyTransaksi(row), 0);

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
      ?.addEventListener("change", (event) => {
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
      ?.addEventListener("input", (event) => {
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

    const totalLiter = records.reduce((sum, row) => sum + qtyTransaksi(row), 0);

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

        if (parsedUrl.hostname === "raw.githubusercontent.com") {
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
        throw new Error("Fetch/CORS gagal: " + (err?.message || String(err)));
      }

      if (!response.ok) {
        throw new Error(`HTTP ${response.status}: ${response.statusText}`);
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
        throw new Error("URL bukan gambar. Content-Type: " + blob.type);
      }

      const bitmap = await createImageBitmap(blob);

      const MAX_SIZE = 600;

      const scale = Math.min(
        1,
        MAX_SIZE / Math.max(bitmap.width, bitmap.height)
      );

      const width = Math.max(1, Math.round(bitmap.width * scale));

      const height = Math.max(1, Math.round(bitmap.height * scale));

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
          (result) => {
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
        console.warn("Data driver tidak ditemukan:", namaDriver);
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
        console.warn("Kolom photo_driver kosong:", dataDriver.nama_driver);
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

    const safeSheetName =
      (nilaiLaporanAktif || "Dashboard")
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

    cellSub.value = "PERTAMINA FIELD JAMBI & KRP ZONA 1 JAMBI";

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
            console.log("Mengambil foto driver:", namaDriver, photoUrl);

            const imageBuffer = await convertFotoKeJpeg(photoUrl);

            imgId = wb.addImage({
              buffer: imageBuffer,
              extension: "jpeg"
            });

            imageCache.set(photoUrl, imgId);
          }

          // SISIPKAN FOTO KE KOLOM D

          ws.addImage(imgId, {
            tl: {
              col: 3.1,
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

          const pesanError = err?.message || String(err);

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

    const safeFile = (nilaiLaporanAktif || "Dashboard").replace(
      /[\\\/\?\*\[\]:]/g,
      "_"
    );

    const buffer = await wb.xlsx.writeBuffer();

    const blob = new Blob([buffer], {
      type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    });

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
      const scmRows = transaksiBBM.filter((row) =>
        cocokDepartemen(row, "SCM-POOL")
      );

      console.log("Transaksi SCM-POOL ditemukan:", scmRows.length);

      if (scmRows.length === 0) {
        console.warn(
          "SCM-POOL belum ditemukan. Periksa nilai departement " +
            "di tabel driver dan kecocokan nama driver."
        );

        console.table(
          dataDriver.map((row) => ({
            nama_driver: ambilField(row, [
              "nama_driver",
              "namaDriver",
              "driver",
              "nama"
            ]),
            departement: ambilField(row, [
              "departement",
              "department",
              "departemen"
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

  // ==========================================================
  // 22. DOWNLOAD EXCEL — CHART MONITORING KONSUMSI BBM KRP
  //     LAYOUT PERSIS SCREENSHOT + LEBAR AUTO-MATCH
  // ==========================================================

  async function downloadChartExcel() {
    if (typeof ExcelJS === "undefined") {
      alert("Library Excel belum dimuat. Refresh halaman.");
      return;
    }

    const btn = document.getElementById("chartDownloadBtn");
    const originalHTML = btn ? btn.innerHTML : "";

    if (btn) {
      btn.disabled = true;
      btn.innerHTML =
        '<span class="dl-icon">⏳</span><span>MENYIAPKAN...</span>';
    }

    try {
      // ======================================================
      // 1. AMBIL FILTER
      // ======================================================
      const bulanFilter =
        document.getElementById("slideFilterMonth")?.value || "";
      const deptFilter =
        document.getElementById("filterDepartment")?.value || "";
      const locFilter = document.getElementById("filterLocation")?.value || "";

      // ======================================================
      // 2. FILTER TRANSAKSI
      // ======================================================
      let records = transaksiBBM.slice();

      if (bulanFilter)
        records = records.filter((r) => bulanTransaksi(r) === bulanFilter);
      if (deptFilter)
        records = records.filter((r) => cocokDepartemen(r, deptFilter));
      if (locFilter)
        records = records.filter(
          (r) => kunci(lokasiTransaksi(r)) === kunci(locFilter)
        );

      // ======================================================
      // 3. AGREGASI PER TANGGAL
      // ======================================================
      const perTanggal = new Map();

      records.forEach((r) => {
        const d = tanggalISO(r);
        if (!d) return;
        if (!perTanggal.has(d)) perTanggal.set(d, { total: 0, trx: 0 });
        const cur = perTanggal.get(d);
        cur.total += qtyTransaksi(r);
        cur.trx += 1;
      });

      const rowsAsc = [...perTanggal.entries()]
        .sort((a, b) => a[0].localeCompare(b[0]))
        .map(([date, v], idx) => ({
          date,
          total: v.total,
          trx: v.trx,
          seq: idx + 1,
          delta: 0
        }));

      rowsAsc.forEach((r, i) => {
        r.delta = i === 0 ? 0 : r.total - rowsAsc[i - 1].total;
      });

      if (!rowsAsc.length) {
        alert("Tidak ada data untuk di-download.");
        return;
      }

      // Tampilan tabel: URUT TURUN (terbaru di atas)
      const rowsDisplay = rowsAsc.slice().reverse();

      // ======================================================
      // 4. KPI
      // ======================================================
      const totalLiter = rowsAsc.reduce((s, r) => s + r.total, 0);
      const totalTrx = rowsAsc.reduce((s, r) => s + r.trx, 0);
      const totalTransaksi = records.length;

      function formatBulanLabel(ym) {
        if (!ym) return "SEMUA BULAN";
        const [y, m] = ym.split("-");
        const bulanNames = [
          "January",
          "February",
          "March",
          "April",
          "May",
          "June",
          "July",
          "August",
          "September",
          "October",
          "November",
          "December"
        ];
        const idx = parseInt(m, 10) - 1;
        return idx >= 0 && idx < 12 ? `${bulanNames[idx]} ${y}` : ym;
      }

      const periodeText = formatBulanLabel(bulanFilter);
      const deptText = deptFilter || "SEMUA DEPARTEMEN";
      const locText = locFilter || "SEMUA TEMPAT PENGISIAN";

      // ======================================================
      // 5. WARNA TEMA
      // ======================================================
      const C = {
        bgDeep: "FF081A2E",
        bgPanel: "FF0E2640",
        bgCard: "FF102E50",
        bgHeader: "FF0F2D4A",
        bgRowAlt: "FF0B2038",
        border: "FF2E6B99",
        borderCy: "FF4DA0D8",
        cyan: "FF5BC8FF",
        textMain: "FFEAF6FF",
        textLabel: "FF9FC4E0",
        textMuted: "FF6B91B3",
        red: "FFFF5C5C",
        green: "FF34D399",
        white: "FFFFFFFF"
      };

      // ======================================================
      // 6. WORKBOOK — KOLOM LEBIH LEBAR
      //    👇 Tweak di sini kalau masih kurang / kelebihan lebar
      // ======================================================
      const wb = new ExcelJS.Workbook();
      wb.creator = "Fuel Efficiency Monitoring System";
      wb.created = new Date();

      const ws = wb.addWorksheet("Chart Monitoring BBM");

      // Lebar kolom (satuan karakter Excel)
      // Total px otomatis dihitung di bawah → dipakai untuk lebar grafik
      ws.columns = [
        { width: 10 }, // A: #
        { width: 26 }, // B: TANGGAL
        { width: 32 }, // C: TOTAL (L)
        { width: 16 }, // D: TRX
        { width: 34 }, // E: DELTA (kiri merge)
        { width: 35 } // F: DELTA (kanan merge)
      ];

      // Konversi lebar karakter → pixel (standar Excel, zoom 100%)
      const colToPx = (w) => Math.round(w * 7) + 5;
      const TABLE_WIDTH_PX = ws.columns.reduce(
        (s, c) => s + colToPx(c.width),
        0
      );

      // ======================================================
      // Helper styleBox
      // ======================================================
      function styleBox(rangeStr, opts = {}) {
        const {
          fill,
          fontColor,
          bold,
          size,
          italic,
          hAlign = "left",
          vAlign = "middle",
          borderColor = C.border,
          borderStyle = "thin",
          wrapText = false,
          numFmt
        } = opts;

        const [start, end] = rangeStr.split(":");
        const s = ws.getCell(start);
        const e = ws.getCell(end || start);
        const r1 = s.row,
          c1 = s.col;
        const r2 = e.row,
          c2 = e.col;

        for (let r = r1; r <= r2; r++) {
          for (let c = c1; c <= c2; c++) {
            const cell = ws.getCell(r, c);
            if (fill) {
              cell.fill = {
                type: "pattern",
                pattern: "solid",
                fgColor: { argb: fill }
              };
            }
            if (borderColor) {
              cell.border = {
                top: { style: borderStyle, color: { argb: borderColor } },
                bottom: { style: borderStyle, color: { argb: borderColor } },
                left: { style: borderStyle, color: { argb: borderColor } },
                right: { style: borderStyle, color: { argb: borderColor } }
              };
            }
            if (fontColor || bold !== undefined || size || italic) {
              cell.font = {
                name: "Inter",
                color: fontColor ? { argb: fontColor } : undefined,
                bold: !!bold,
                italic: !!italic,
                size: size || 11
              };
            }
            cell.alignment = { horizontal: hAlign, vertical: vAlign, wrapText };
            if (numFmt) cell.numFmt = numFmt;
          }
        }
      }

      // ======================================================
      // 7. BANNER HEADER (ROW 1–2)
      // ======================================================
      ws.mergeCells("A1:F2");
      ws.getCell("A1").value =
        "CHART MONITORING KONSUMSI BBM KRP\nFUEL EFFICIENCY MONITORING SYSTEM";
      styleBox("A1:F2", {
        fill: C.bgHeader,
        fontColor: C.textMain,
        bold: true,
        size: 14,
        hAlign: "left",
        borderColor: C.borderCy,
        wrapText: true
      });
      ws.getRow(1).height = 24;
      ws.getRow(2).height = 22;
      ws.getRow(3).height = 6;

      // ======================================================
      // 8. FILTER 3 KOTAK (ROW 4–5)
      // ======================================================
      ws.mergeCells("A4:B4");
      ws.mergeCells("C4:D4");
      ws.mergeCells("E4:F4");

      ws.getCell("A4").value = "PILIH BULAN";
      ws.getCell("C4").value = "PILIH DEPARTEMEN";
      ws.getCell("E4").value = "TEMPAT PENGISIAN";

      styleBox("A4:B4", {
        fill: C.bgDeep,
        fontColor: C.textLabel,
        bold: true,
        size: 9,
        borderColor: null
      });
      styleBox("C4:D4", {
        fill: C.bgDeep,
        fontColor: C.textLabel,
        bold: true,
        size: 9,
        borderColor: null
      });
      styleBox("E4:F4", {
        fill: C.bgDeep,
        fontColor: C.textLabel,
        bold: true,
        size: 9,
        borderColor: null
      });

      ws.mergeCells("A5:B5");
      ws.mergeCells("C5:D5");
      ws.mergeCells("E5:F5");

      ws.getCell("A5").value = periodeText;
      ws.getCell("C5").value = deptText;
      ws.getCell("E5").value = locText;

      styleBox("A5:B5", {
        fill: C.bgPanel,
        fontColor: C.textMain,
        bold: true,
        size: 11,
        borderColor: C.borderCy
      });
      styleBox("C5:D5", {
        fill: C.bgPanel,
        fontColor: C.textMain,
        bold: true,
        size: 11,
        borderColor: C.borderCy
      });
      styleBox("E5:F5", {
        fill: C.bgPanel,
        fontColor: C.textMain,
        bold: true,
        size: 11,
        borderColor: C.borderCy
      });

      ws.getRow(4).height = 16;
      ws.getRow(5).height = 28;
      ws.getRow(6).height = 8;

      // ======================================================
      // 9. KPI 2 KOTAK (ROW 7–8)
      // ======================================================
      ws.mergeCells("A7:C7");
      ws.mergeCells("D7:F7");
      ws.mergeCells("A8:C8");
      ws.mergeCells("D8:F8");

      ws.getCell("A7").value = "TOTAL TRANSAKSI";
      ws.getCell("D7").value = "TOTAL KONSUMSI BBM";

      styleBox("A7:C7", {
        fill: C.bgCard,
        fontColor: C.textLabel,
        bold: true,
        size: 9,
        borderColor: C.borderCy
      });
      styleBox("D7:F7", {
        fill: C.bgCard,
        fontColor: C.textLabel,
        bold: true,
        size: 9,
        borderColor: C.borderCy
      });

      ws.getCell("A8").value = totalTransaksi;
      ws.getCell("A8").numFmt = "#,##0";
      styleBox("A8:C8", {
        fill: C.bgCard,
        fontColor: C.cyan,
        bold: true,
        size: 16,
        borderColor: C.borderCy
      });

      ws.getCell("D8").value = `${formatAngka(totalLiter)} L`;
      styleBox("D8:F8", {
        fill: C.bgCard,
        fontColor: C.cyan,
        bold: true,
        size: 16,
        borderColor: C.borderCy
      });

      ws.getRow(7).height = 18;
      ws.getRow(8).height = 30;
      ws.getRow(9).height = 8;

      // ======================================================
      // 10. GRAFIK — LEBAR AUTO-MATCH TABEL, ASPEK AUTO
      // ======================================================
      const chartImageRowIdx = 10; // 1-indexed
      const ROW_H = 22;

      let chartEmbedded = false;
      let imgW = TABLE_WIDTH_PX;
      let imgH = Math.round(imgW * 0.45); // fallback rasio ~2.22:1
      let chartReserveRows = Math.ceil(imgH / ROW_H);

      // Paksa resize chart supaya canvas punya ukuran valid
      try {
        if (typeof chartInstance !== "undefined" && chartInstance?.resize) {
          chartInstance.resize();
        }
      } catch (e) {
        console.warn("[downloadChartExcel] resize chart gagal:", e);
      }

      // Kalau canvas tersedia, ambil aspect ratio ASLI dari chart
      if (
        typeof chartInstance !== "undefined" &&
        chartInstance?.canvas &&
        chartInstance.canvas.width > 0 &&
        chartInstance.canvas.height > 0
      ) {
        const ratio = chartInstance.canvas.height / chartInstance.canvas.width;
        imgH = Math.round(imgW * ratio);
        chartReserveRows = Math.ceil(imgH / ROW_H);
      }

      // Reservasi tinggi + background gelap
      for (let i = 0; i < chartReserveRows; i++) {
        ws.getRow(chartImageRowIdx + i).height = ROW_H;
        for (let c = 1; c <= 6; c++) {
          ws.getCell(chartImageRowIdx + i, c).fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: C.bgDeep }
          };
        }
      }

      // Embed canvas
      if (
        typeof chartInstance !== "undefined" &&
        chartInstance?.canvas &&
        chartInstance.canvas.width > 0
      ) {
        try {
          const srcCanvas = chartInstance.canvas;

          const tempCanvas = document.createElement("canvas");
          tempCanvas.width = srcCanvas.width;
          tempCanvas.height = srcCanvas.height;

          const ctx = tempCanvas.getContext("2d");
          ctx.fillStyle = "#081a2e";
          ctx.fillRect(0, 0, tempCanvas.width, tempCanvas.height);
          ctx.drawImage(srcCanvas, 0, 0);

          const base64 = tempCanvas.toDataURL("image/png");
          const imgId = wb.addImage({ base64, extension: "png" });

          // 🔑 KUNCI: width = TABLE_WIDTH_PX → persis sama dengan tabel
          ws.addImage(imgId, {
            tl: { col: 0, row: chartImageRowIdx - 1 },
            ext: { width: imgW, height: imgH },
            editAs: "oneCell"
          });

          chartEmbedded = true;
        } catch (err) {
          console.warn("[downloadChartExcel] Gagal embed chart:", err);
        }
      }

      // Fallback text (kalau chart belum ter-render)
      if (!chartEmbedded) {
        const fbStart = chartImageRowIdx;
        const fbEnd = chartImageRowIdx + chartReserveRows - 1;
        ws.mergeCells(`A${fbStart}:F${fbEnd}`);
        const fallback = ws.getCell(`A${fbStart}`);
        fallback.value =
          "Grafik belum dirender. Buka panel chart terlebih dahulu.";
        fallback.font = { italic: true, size: 10, color: { argb: C.red } };
        fallback.alignment = { horizontal: "center", vertical: "middle" };
      }

      // ======================================================
      // 11. SECTION TABEL "● DATA PER TANGGAL"
      // ======================================================
      const tableTitleRowIdx = chartImageRowIdx + chartReserveRows;
      const headerRowIdx = tableTitleRowIdx + 1;
      const dataStart = headerRowIdx + 1;

      ws.mergeCells(`A${tableTitleRowIdx}:F${tableTitleRowIdx}`);
      ws.getCell(`A${tableTitleRowIdx}`).value = "● DATA PER TANGGAL";
      styleBox(`A${tableTitleRowIdx}:F${tableTitleRowIdx}`, {
        fill: C.bgCard,
        fontColor: C.cyan,
        bold: true,
        size: 10,
        hAlign: "left",
        borderColor: C.borderCy
      });
      ws.getRow(tableTitleRowIdx).height = 22;

      // Header kolom
      ws.mergeCells(`E${headerRowIdx}:F${headerRowIdx}`);

      ws.getCell(`A${headerRowIdx}`).value = "#";
      ws.getCell(`B${headerRowIdx}`).value = "TANGGAL";
      ws.getCell(`C${headerRowIdx}`).value = "TOTAL (L)";
      ws.getCell(`D${headerRowIdx}`).value = "TRX";
      ws.getCell(`E${headerRowIdx}`).value = "DELTA";

      ["A", "B", "C", "D"].forEach((col) => {
        styleBox(`${col}${headerRowIdx}:${col}${headerRowIdx}`, {
          fill: C.bgPanel,
          fontColor: C.textLabel,
          bold: true,
          size: 9,
          hAlign: col === "C" ? "right" : col === "D" ? "center" : "left",
          borderColor: C.border
        });
      });
      styleBox(`E${headerRowIdx}:F${headerRowIdx}`, {
        fill: C.bgPanel,
        fontColor: C.textLabel,
        bold: true,
        size: 9,
        hAlign: "right",
        borderColor: C.border
      });
      ws.getRow(headerRowIdx).height = 22;

      // ======================================================
      // 12. DATA ROWS (URUT TURUN)
      // ======================================================
      rowsDisplay.forEach((r, i) => {
        const rowIdx = dataStart + i;
        const excelRow = ws.getRow(rowIdx);
        const rowFill = i % 2 === 0 ? C.bgDeep : C.bgRowAlt;

        excelRow.getCell(1).value = r.seq;

        const isoDate = r.date;
        const d = new Date(isoDate + "T00:00:00");
        if (!isNaN(d.getTime())) {
          excelRow.getCell(2).value = d;
          excelRow.getCell(2).numFmt = "DD/MM/YYYY";
        } else {
          excelRow.getCell(2).value = isoDate;
        }

        excelRow.getCell(3).value = r.total;
        excelRow.getCell(3).numFmt = "#,##0.00";

        excelRow.getCell(4).value = r.trx;
        excelRow.getCell(4).numFmt = "#,##0";

        ws.mergeCells(`E${rowIdx}:F${rowIdx}`);

        let deltaStr = "-";
        let deltaColor = C.textMuted;

        if (i === rowsDisplay.length - 1 && r.delta === 0) {
          deltaStr = "-";
        } else if (r.delta > 0) {
          deltaStr = `▲ ${formatAngka(Math.abs(r.delta))}`;
          deltaColor = C.red;
        } else if (r.delta < 0) {
          deltaStr = `▼ ${formatAngka(Math.abs(r.delta))}`;
          deltaColor = C.green;
        }

        ws.getCell(`E${rowIdx}`).value = deltaStr;

        styleBox(`A${rowIdx}:A${rowIdx}`, {
          fill: rowFill,
          fontColor: C.textMuted,
          size: 9,
          hAlign: "center",
          borderColor: C.border
        });
        styleBox(`B${rowIdx}:B${rowIdx}`, {
          fill: rowFill,
          fontColor: C.textMain,
          bold: true,
          size: 9,
          hAlign: "left",
          borderColor: C.border
        });
        styleBox(`C${rowIdx}:C${rowIdx}`, {
          fill: rowFill,
          fontColor: C.cyan,
          bold: true,
          size: 10,
          hAlign: "right",
          borderColor: C.border
        });
        styleBox(`D${rowIdx}:D${rowIdx}`, {
          fill: rowFill,
          fontColor: C.textLabel,
          size: 9,
          hAlign: "center",
          borderColor: C.border
        });
        styleBox(`E${rowIdx}:F${rowIdx}`, {
          fill: rowFill,
          fontColor: deltaColor,
          bold: true,
          size: 9,
          hAlign: "right",
          borderColor: C.border
        });

        excelRow.height = 20;
      });

      // ======================================================
      // 13. TOTAL ROW
      // ======================================================
      const totalRowIdx = dataStart + rowsDisplay.length;
      const totalRow = ws.getRow(totalRowIdx);

      ws.mergeCells(`A${totalRowIdx}:B${totalRowIdx}`);
      ws.getCell(`A${totalRowIdx}`).value = "TOTAL";
      ws.getCell(`C${totalRowIdx}`).value = totalLiter;
      ws.getCell(`C${totalRowIdx}`).numFmt = "#,##0.00";
      ws.getCell(`D${totalRowIdx}`).value = totalTrx;
      ws.getCell(`D${totalRowIdx}`).numFmt = "#,##0";

      ws.mergeCells(`E${totalRowIdx}:F${totalRowIdx}`);
      ws.getCell(`E${totalRowIdx}`).value = "";

      styleBox(`A${totalRowIdx}:B${totalRowIdx}`, {
        fill: C.bgCard,
        fontColor: C.white,
        bold: true,
        size: 10,
        hAlign: "center",
        borderColor: C.borderCy
      });
      styleBox(`C${totalRowIdx}:C${totalRowIdx}`, {
        fill: C.bgCard,
        fontColor: C.cyan,
        bold: true,
        size: 11,
        hAlign: "right",
        borderColor: C.borderCy
      });
      styleBox(`D${totalRowIdx}:D${totalRowIdx}`, {
        fill: C.bgCard,
        fontColor: C.white,
        bold: true,
        size: 10,
        hAlign: "center",
        borderColor: C.borderCy
      });
      styleBox(`E${totalRowIdx}:F${totalRowIdx}`, {
        fill: C.bgCard,
        fontColor: C.white,
        bold: true,
        size: 10,
        hAlign: "right",
        borderColor: C.borderCy
      });

      totalRow.height = 24;

      // ======================================================
      // 14. VIEW: HIDE GRIDLINES + FREEZE
      // ======================================================
      ws.views = [
        {
          showGridLines: false,
          state: "frozen",
          xSplit: 0,
          ySplit: 5
        }
      ];

      // ======================================================
      // 15. SIMPAN FILE
      // ======================================================
      const safeFile = (periodeText || "Chart").replace(
        /[\\\/\?\*\[\]:\s]+/g,
        "_"
      );

      const buffer = await wb.xlsx.writeBuffer();
      const blob = new Blob([buffer], {
        type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
      });

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = `Chart_Monitoring_BBM_${safeFile}.xlsx`;
      document.body.appendChild(link);
      link.click();
      link.remove();

      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (err) {
      console.error("Download chart Excel gagal:", err);
      alert("Gagal download Excel: " + (err?.message || String(err)));
    } finally {
      if (btn) {
        btn.disabled = false;
        btn.innerHTML = originalHTML;
      }
    }
  }

  window.downloadChartExcel = downloadChartExcel;
  // Slide panel hanya untuk fungsi buka/tutup.
  // Tidak ada tabel laporan yang dimasukkan ke filterPanelContent.

  // ==========================================================
  // 21. CHART MONITORING (SLIDE PANEL) — CANDLESTICK + NEON LINE
  //     • Red candle = naik (current >= prev)
  //     • Green candle = turun (current < prev)
  //     • First candle = netral (slate/gray)
  //     • Garis line NEON tipis + glow + area fill gradient
  //     • SMA trendline oranye tetap tampil sebagai tren
  // ==========================================================

  // ⚡ KONFIGURASI WARNA NEON LINE
  //    Ganti dua baris ini kalau mau warna lain.
  //    Neon Purple : #c084fc  → RGB 192, 132, 252
  //    Neon Blue   : #00f0ff  → RGB 0, 240, 255
  //    Neon Sky    : #38bdf8  → RGB 56, 189, 248
  const NEON_LINE_COLOR = "#c084fc";
  const NEON_LINE_RGB = "192, 132, 252";

  // Hitung SMA untuk trendline
  function hitungSMA(values, period) {
    const out = [];
    for (let i = 0; i < values.length; i++) {
      if (i < period - 1) {
        out.push(null);
      } else {
        let s = 0;
        for (let j = i - period + 1; j <= i; j++) s += values[j];
        out.push(+(s / period).toFixed(2));
      }
    }
    return out;
  }

  // Crosshair plugin — garis putus-putus mengikuti kursor
  const crosshairPlugin = {
    id: "crosshair",
    afterDatasetsDraw(chart) {
      const active = chart.tooltip?.getActiveElements?.();
      if (!active.length) return;

      const { ctx, chartArea } = chart;
      const { x, y } = active[0].element;

      ctx.save();
      ctx.strokeStyle = `rgba(${NEON_LINE_RGB}, 0.55)`;
      ctx.lineWidth = 1;
      ctx.setLineDash([4, 4]);

      ctx.beginPath();
      ctx.moveTo(x, chartArea.top);
      ctx.lineTo(x, chartArea.bottom);
      ctx.stroke();

      ctx.beginPath();
      ctx.moveTo(chartArea.left, y);
      ctx.lineTo(chartArea.right, y);
      ctx.stroke();

      ctx.restore();
    }
  };

  // ==========================================================
  // NEON GLOW PLUGIN — efek menyala untuk garis line (dataset 0)
  // ==========================================================
  const neonLinePlugin = {
    id: "neonLine",
    beforeDatasetDraw(chart, args) {
      if (args.index === 0) {
        const c = chart.ctx;
        c.save();
        c.shadowColor = NEON_LINE_COLOR;
        c.shadowBlur = 14; // ← intensitas glow neon (0 = tanpa glow)
        c.shadowOffsetX = 0;
        c.shadowOffsetY = 0;
      }
    },
    afterDatasetDraw(chart, args) {
      if (args.index === 0) {
        chart.ctx.restore();
      }
    }
  };

  // ==========================================================
  // CANDLESTICK PLUGIN
  // Menggambar body + wick seperti candlestick di setiap titik data.
  // Data hanya 1 nilai (close) → open disimulasikan dari nilai sebelumnya:
  //   open   = prev day value (hari pertama = current → netral)
  //   close  = current day value
  //   high   = max(open, close) + wick
  //   low    = min(open, close) - wick
  // Warna:
  //   • Merah  : close >= open (NAIK)
  //   • Hijau  : close <  open (TURUN)
  //   • Slate  : hari pertama (belum ada prev)
  // ==========================================================
  const candlestickPlugin = {
    id: "candlestickMarkers",
    afterDatasetsDraw(chart) {
      const dataset = chart.data.datasets[0];
      if (!dataset || !Array.isArray(dataset.data)) return;

      const meta = chart.getDatasetMeta(0);
      if (!meta || !Array.isArray(meta.data) || !meta.data.length) return;

      const values = dataset.data;
      const yScale = chart.scales.y;
      if (!yScale) return;

      const { ctx, chartArea } = chart;

      // Hitung lebar candle adaptif berdasarkan jarak antar titik
      const spacing =
        meta.data.length > 1 ? Math.abs(meta.data[1].x - meta.data[0].x) : 30;
      const candleWidth = Math.max(6, Math.min(16, spacing * 0.45));
      const wickWidth = Math.max(1.5, candleWidth * 0.18);
      const wickExtra = Math.max(8, candleWidth * 1.2);
      const minBody = Math.max(6, candleWidth * 0.5);

      // Clip supaya candle tidak keluar chart area
      ctx.save();
      ctx.beginPath();
      ctx.rect(
        chartArea.left,
        chartArea.top,
        chartArea.width,
        chartArea.height
      );
      ctx.clip();

      meta.data.forEach((point, i) => {
        const current = Number(values[i]);
        if (!Number.isFinite(current)) return;

        const hasPrev = i > 0 && Number.isFinite(Number(values[i - 1]));
        const prev = hasPrev ? Number(values[i - 1]) : current;

        // ⚡ Warna: merah untuk NAIK, hijau untuk TURUN
        let color, colorFill, colorBorder;
        if (!hasPrev) {
          // Hari pertama — netral
          color = "#94a3b8";
          colorFill = "rgba(148, 163, 184, 0.85)";
          colorBorder = "#cbd5e1";
        } else if (current >= prev) {
          // NAIK → MERAH
          color = "#ef4444";
          colorFill = "rgba(239, 68, 68, 0.90)";
          colorBorder = "#fca5a5";
        } else {
          // TURUN → HIJAU
          color = "#22c55e";
          colorFill = "rgba(34, 197, 94, 0.90)";
          colorBorder = "#86efac";
        }

        const x = point.x;
        const yCur = point.y;
        const yPrev = hasPrev ? yScale.getPixelForValue(prev) : yCur;

        let bodyTop = Math.min(yCur, yPrev);
        let bodyBottom = Math.max(yCur, yPrev);

        // Pastikan body minimal terlihat (untuk data flat)
        if (bodyBottom - bodyTop < minBody) {
          const mid = (bodyTop + bodyBottom) / 2;
          bodyTop = mid - minBody / 2;
          bodyBottom = mid + minBody / 2;
        }

        // Wick (extends above & below body)
        const wickTop = bodyTop - wickExtra;
        const wickBottom = bodyBottom + wickExtra;

        // ── Gambar WICK (garis vertikal) ──
        ctx.strokeStyle = color;
        ctx.lineWidth = wickWidth;
        ctx.lineCap = "round";
        ctx.beginPath();
        ctx.moveTo(x, wickTop);
        ctx.lineTo(x, wickBottom);
        ctx.stroke();

        // ── Gambar BODY (rounded rectangle + glow) ──
        ctx.shadowColor = color;
        ctx.shadowBlur = 10;
        ctx.fillStyle = colorFill;
        ctx.strokeStyle = colorBorder;
        ctx.lineWidth = 1;

        const bx = x - candleWidth / 2;
        const by = bodyTop;
        const bw = candleWidth;
        const bh = bodyBottom - bodyTop;
        const r = Math.min(2.5, bw / 3);

        ctx.beginPath();
        ctx.moveTo(bx + r, by);
        ctx.lineTo(bx + bw - r, by);
        ctx.quadraticCurveTo(bx + bw, by, bx + bw, by + r);
        ctx.lineTo(bx + bw, by + bh - r);
        ctx.quadraticCurveTo(bx + bw, by + bh, bx + bw - r, by + bh);
        ctx.lineTo(bx + r, by + bh);
        ctx.quadraticCurveTo(bx, by + bh, bx, by + bh - r);
        ctx.lineTo(bx, by + r);
        ctx.quadraticCurveTo(bx, by, bx + r, by);
        ctx.closePath();
        ctx.fill();
        ctx.stroke();

        ctx.shadowBlur = 0;
      });

      ctx.restore();
    }
  };

  // Kumpulkan data untuk chart
  function dataUntukChart() {
    const bulan =
      document.getElementById("slideFilterMonth")?.value ||
      document.getElementById("filterMonth")?.value ||
      filterBulanAktif ||
      "";

    const dept = document.getElementById("filterDepartment")?.value || "";
    const loc = document.getElementById("filterLocation")?.value || "";

    let records = transaksiBBM;

    if (bulan) {
      records = records.filter((row) => bulanTransaksi(row) === bulan);
    }

    if (dept) {
      records = records.filter((row) => cocokDepartemen(row, dept));
    } else if (loc) {
      records = records.filter(
        (row) => kunci(lokasiTransaksi(row)) === kunci(loc)
      );
    }

    const map = new Map();
    records.forEach((row) => {
      const tgl = tanggalISO(row);
      if (!tgl) return;
      const qty = qtyTransaksi(row);
      const cur = map.get(tgl) || { qty: 0, count: 0 };
      map.set(tgl, { qty: cur.qty + qty, count: cur.count + 1 });
    });

    const dates = [...map.keys()].sort();

    return {
      labels: dates.map((d) => formatTanggal(d)),
      dates,
      values: dates.map((d) => map.get(d).qty),
      counts: dates.map((d) => map.get(d).count),
      total: dates.reduce((s, d) => s + map.get(d).qty, 0),
      count: records.length,
      bulan,
      dept,
      loc
    };
  }

  function buildChartTitle(data) {
    if (data.dept) {
      return (
        `Grafik Konsumsi BBM — Departemen ${data.dept}` +
        (data.bulan ? `  |  Bulan: ${data.bulan}` : "")
      );
    }
    if (data.loc) {
      return (
        `Grafik Konsumsi BBM — ${data.loc}` +
        (data.bulan ? `  |  Bulan: ${data.bulan}` : "")
      );
    }
    if (data.bulan) {
      return `Grafik Konsumsi BBM — Bulan ${data.bulan}`;
    }
    return "Grafik Konsumsi BBM Per Tanggal";
  }

  function renderChart() {
    const container = document.getElementById("filterPanelContent");
    if (!container) return;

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
          <div class="chart-data-table-wrapper" id="chartDataTableWrapper">
            <div class="chart-data-table-header">
              <span class="dot"></span>
              <span>DATA PER TANGGAL</span>
            </div>
            <div class="chart-data-table-scroll">
              <table class="chart-data-table">
                <thead>
                  <tr>
                    <th>#</th>
                    <th>TANGGAL</th>
                    <th>TOTAL (L)</th>
                    <th>TRX</th>
                    <th>DELTA</th>
                  </tr>
                </thead>
                <tbody id="chartDataBody"></tbody>
              </table>
            </div>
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

    const trxEl = document.getElementById("chartTotalTrx");
    const litEl = document.getElementById("chartTotalLiter");
    if (trxEl) trxEl.textContent = formatAngka(data.count);
    if (litEl) litEl.textContent = formatAngka(data.total) + " L";

    const canvas = document.getElementById("bbmChart");
    const emptyMsg = document.getElementById("chartEmptyMessage");
    const tableWrapper = document.getElementById("chartDataTableWrapper");
    const tbody = document.getElementById("chartDataBody");

    // === UPDATE DATA TABLE ===
    if (tbody) {
      if (!data.dates.length) {
        tbody.innerHTML = `
          <tr>
            <td colspan="5" style="text-align:center; color:#6b91b3; padding:20px;">
              Tidak ada data
            </td>
          </tr>
        `;
      } else {
        const rows = data.dates
          .map((d, i) => ({
            date: d,
            label: data.labels[i],
            value: data.values[i],
            count: data.counts[i],
            delta: i > 0 ? data.values[i] - data.values[i - 1] : null
          }))
          .reverse();

        tbody.innerHTML = rows
          .map((row, idx) => {
            let deltaHtml;
            if (row.delta === null) {
              deltaHtml = `<span style="color:#6b91b3;">—</span>`;
            } else if (row.delta > 0) {
              // Naik → merah (konsisten dengan candle)
              deltaHtml = `<span style="color:#ef4444;">▲ ${formatAngka(
                row.delta
              )}</span>`;
            } else if (row.delta < 0) {
              // Turun → hijau (konsisten dengan candle)
              deltaHtml = `<span style="color:#22c55e;">▼ ${formatAngka(
                Math.abs(row.delta)
              )}</span>`;
            } else {
              deltaHtml = `<span style="color:#9fc4e0;">▬ 0</span>`;
            }

            return `
            <tr>
              <td class="col-idx">${data.dates.length - idx}</td>
              <td class="col-date">${row.label}</td>
              <td class="col-num">${formatAngka(row.value)}</td>
              <td class="col-trx">${row.count}</td>
              <td class="col-delta">${deltaHtml}</td>
            </tr>
          `;
          })
          .join("");
      }
    }

    // === EMPTY STATE ===
    if (!data.labels.length) {
      if (canvas) canvas.style.display = "none";
      if (emptyMsg) emptyMsg.style.display = "block";
      if (tableWrapper) tableWrapper.style.display = "none";
      if (chartInstance) {
        chartInstance.destroy();
        chartInstance = null;
      }
      return;
    }

    if (canvas) canvas.style.display = "block";
    if (emptyMsg) emptyMsg.style.display = "none";
    if (tableWrapper) tableWrapper.style.display = "block";

    if (!canvas) return;
    if (typeof Chart === "undefined") {
      console.warn("Chart.js belum dimuat.");
      return;
    }

    if (chartInstance) chartInstance.destroy();

    const ctx = canvas.getContext("2d");

    // === SMA TRENDLINE ===
    const smaPeriod = Math.min(
      3,
      Math.max(2, Math.floor(data.values.length / 3))
    );
    const trendValues =
      data.values.length >= 3 ? hitungSMA(data.values, smaPeriod) : null;

    // ⚡ GRADIENT FILL AREA DI BAWAH GARIS NEON
    const fillGradient = ctx.createLinearGradient(0, 0, 0, 320);
    fillGradient.addColorStop(0, `rgba(${NEON_LINE_RGB}, 0.18)`);
    fillGradient.addColorStop(1, `rgba(${NEON_LINE_RGB}, 0.01)`);

    // ⚡ MAIN DATASET: GARIS LINE NEON TIPIS
    const datasets = [
      {
        label: "Total Konsumsi BBM (L)",
        data: data.values,
        borderColor: NEON_LINE_COLOR,
        backgroundColor: fillGradient,
        borderWidth: 1.4, // ← tipis (sebelumnya 2.5)
        borderCapStyle: "round",
        borderJoinStyle: "round",
        fill: true,
        tension: 0.25,
        pointRadius: 0,
        pointHoverRadius: 0,
        hitRadius: 20,
        order: 2
      }
    ];

    if (trendValues) {
      datasets.push({
        label: `Trend SMA (${smaPeriod})`,
        data: trendValues,
        borderColor: "#f59e0b",
        backgroundColor: "transparent",
        borderWidth: 1.6,
        borderDash: [6, 4],
        fill: false,
        tension: 0.4,
        pointRadius: 0,
        pointHoverRadius: 4,
        pointHoverBackgroundColor: "#f59e0b",
        pointHoverBorderColor: "#ffffff",
        pointHoverBorderWidth: 2,
        order: 1
      });
    }

    // Plugin order:
    //   • neonLinePlugin  → glow garis line (dataset 0)
    //   • candlestickPlugin → gambar candle di atas
    //   • crosshairPlugin → crosshair paling atas
    chartInstance = new Chart(ctx, {
      type: "line",
      data: { labels: data.labels, datasets },
      plugins: [neonLinePlugin, candlestickPlugin, crosshairPlugin],
      options: {
        responsive: true,
        maintainAspectRatio: false,
        animation: { duration: 600, easing: "easeOutQuart" },
        interaction: { mode: "index", intersect: false },
        layout: {
          padding: { top: 12, bottom: 4 }
        },
        plugins: {
          legend: {
            labels: {
              color: "#eaf6ff",
              font: { weight: "bold", size: 11 },
              usePointStyle: true,
              pointStyle: "circle",
              padding: 14,
              // Sembunyikan legend untuk main dataset (candle-nya sendiri)
              filter: (item) => item.text !== "Total Konsumsi BBM (L)"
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
            backgroundColor: "rgba(8, 20, 40, 0.96)",
            borderColor: NEON_LINE_COLOR,
            borderWidth: 1,
            titleColor: NEON_LINE_COLOR,
            bodyColor: "#eaf6ff",
            padding: 12,
            displayColors: true,
            titleFont: { size: 12, weight: "bold" },
            bodyFont: { size: 12 },
            callbacks: {
              label: (ctx) => {
                const v = ctx.parsed.y;
                if (v === null || v === undefined) return null;
                const prefix = ctx.dataset.label.includes("Trend")
                  ? "Trend: "
                  : "Total: ";
                return `${prefix}${formatAngka(v)} L`;
              },
              afterBody: (items) => {
                const i = items[0]?.dataIndex;
                if (i === undefined) return "";
                const count = data.counts[i];
                const delta =
                  i > 0 ? data.values[i] - data.values[i - 1] : null;

                const lines = [`Jumlah transaksi: ${count}`];
                if (delta !== null) {
                  if (delta > 0) lines.push(`▲ Naik: ${formatAngka(delta)} L`);
                  else if (delta < 0)
                    lines.push(`▼ Turun: ${formatAngka(Math.abs(delta))} L`);
                  else lines.push(`▬ Flat`);
                }
                return lines;
              }
            }
          }
        },
        scales: {
          x: {
            ticks: {
              color: "#9fc4e0",
              maxRotation: 45,
              minRotation: 0,
              font: { size: 10, family: "'JetBrains Mono', monospace" }
            },
            grid: {
              color: "rgba(120, 190, 255, 0.06)",
              borderDash: [3, 3]
            }
          },
          y: {
            beginAtZero: true,
            ticks: {
              color: "#9fc4e0",
              callback: (v) => formatAngka(v),
              font: { size: 10, family: "'JetBrains Mono', monospace" }
            },
            grid: {
              color: "rgba(120, 190, 255, 0.10)",
              borderDash: [3, 3]
            }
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
    const locSel = document.getElementById("filterLocation");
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
