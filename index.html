<!DOCTYPE html>
<html lang="ru">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0" />
  <meta name="theme-color" content="#0b1120" />
  <meta name="mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-capable" content="yes" />
  <meta name="apple-mobile-web-app-status-bar-style" content="black-translucent" />
  <meta name="apple-mobile-web-app-title" content="Учёт нарядов" />
  <title>Учёт нарядов</title>
  <script src="https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js"></script>
  <style>
    :root {
      --bg: #0b1120;
      --card: #111827;
      --card-2: #1e293b;
      --text: #f8fafc;
      --muted: #94a3b8;
      --accent: #38bdf8;
      --accent-2: #22c55e;
      --border: #283548;
      --danger: #f87171;
      --today-bg: rgba(56, 189, 248, 0.12);
      --weekend-bg: rgba(148, 163, 184, 0.06);
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      font-size: 16px;
      line-height: 1.35;
    }
    .app {
      padding: 10px;
      max-width: 100%;
    }
    .header {
      display: flex;
      flex-direction: column;
      gap: 8px;
      margin-bottom: 10px;
    }
    .title-row {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }
    h1 {
      margin: 0;
      font-size: 20px;
      font-weight: 700;
      letter-spacing: 0.2px;
    }
    .header-controls {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }
    .month-picker-wrap {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: var(--card);
      border: 1px solid var(--border);
      padding: 4px 8px;
      border-radius: 8px;
      font-size: 13px;
      color: var(--muted);
    }
    .month-picker-wrap input[type="month"] {
      background: var(--bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 4px 7px;
      font-size: 14px;
      font-weight: 600;
      color-scheme: dark;
    }
    .storage-badge {
      font-size: 12px;
      color: var(--muted);
      background: var(--card);
      border: 1px solid var(--border);
      padding: 4px 8px;
      border-radius: 999px;
    }
    .toolbar {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }
    button, .file-label {
      background: var(--card-2);
      color: var(--text);
      border: 1px solid var(--border);
      padding: 8px 11px;
      border-radius: 8px;
      cursor: pointer;
      font-size: 14px;
      font-weight: 500;
      display: inline-flex;
      align-items: center;
      gap: 6px;
      user-select: none;
    }
    button:active, .file-label:active {
      transform: scale(0.99);
    }
    button:disabled {
      opacity: 0.6;
      cursor: wait;
    }
    button.primary {
      background: var(--accent);
      color: #041826;
      border-color: var(--accent);
      font-weight: 700;
    }
    button.excel-btn {
      background: var(--accent-2);
      color: #052e16;
      border-color: var(--accent-2);
      font-weight: 700;
    }
    button.danger {
      color: #fecaca;
      border-color: rgba(248, 113, 113, 0.45);
    }
    button.active-filter {
      background: rgba(56, 189, 248, 0.2);
      border-color: var(--accent);
      color: #e0f2fe;
      font-weight: 700;
    }
    .settings {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 10px;
      margin-bottom: 10px;
    }
    .field label {
      display: block;
      font-size: 13px;
      color: var(--muted);
      margin-bottom: 4px;
    }
    .field input {
      width: 100%;
      background: var(--bg);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 7px;
      padding: 7px 6px;
      font-size: 17px;
      font-weight: 600;
      text-align: center;
    }
    .summary {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
      margin-bottom: 10px;
    }
    .stat {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 9px 10px;
    }
    .stat .label {
      font-size: 13px;
      color: var(--muted);
    }
    .stat .value {
      font-size: 21px;
      font-weight: 700;
      margin-top: 2px;
      font-variant-numeric: tabular-nums;
    }
    .pace-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 9px 12px;
      margin-bottom: 10px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
      font-size: 14px;
    }
    .pace-card strong {
      color: var(--accent);
      font-variant-numeric: tabular-nums;
    }
    .progress-wrap {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 10px;
      margin-bottom: 10px;
    }
    .progress-top {
      display: flex;
      justify-content: space-between;
      align-items: center;
      font-size: 15px;
      font-weight: 600;
      gap: 8px;
    }
    .progress-bar {
      height: 12px;
      background: var(--bg);
      border-radius: 999px;
      overflow: hidden;
      margin-top: 7px;
    }
    .progress-fill {
      height: 100%;
      background: linear-gradient(90deg, var(--accent), var(--accent-2));
      width: 0%;
      transition: width 0.25s ease;
    }
    .filters-bar {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
      margin-bottom: 8px;
      align-items: center;
    }
    .filters-bar .filter-label {
      font-size: 13px;
      color: var(--muted);
      margin-right: 2px;
    }
    .filters-bar button {
      padding: 6px 10px;
      font-size: 13px;
    }
    .table-wrap {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 10px;
      overflow-x: auto;
    }
    table {
      width: 100%;
      min-width: 680px;
      border-collapse: collapse;
      table-layout: fixed;
    }
    th, td {
      border-bottom: 1px solid var(--border);
      padding: 6px 3px;
      font-size: 14px;
      vertical-align: middle;
    }
    th {
      background: var(--card-2);
      color: #cbd5e1;
      font-size: 13px;
      font-weight: 700;
      text-align: center;
      white-space: nowrap;
    }
    tr.weekend-row {
      background: var(--weekend-bg);
    }
    tr.today-row {
      background: var(--today-bg);
      box-shadow: inset 3px 0 0 var(--accent);
    }
    td.date-cell {
      font-size: 13px;
      font-weight: 600;
      white-space: nowrap;
      padding-left: 6px;
      font-variant-numeric: tabular-nums;
    }
    .today-pill {
      display: inline-block;
      margin-left: 4px;
      padding: 1px 5px;
      border-radius: 5px;
      font-size: 10px;
      font-weight: 700;
      background: var(--accent);
      color: #041826;
      vertical-align: middle;
    }
    td.num {
      text-align: center;
      font-variant-numeric: tabular-nums;
      white-space: nowrap;
    }
    .stepper {
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 2px;
    }
    .step-btn {
      padding: 2px 5px;
      font-size: 13px;
      font-weight: 700;
      border-radius: 5px;
      line-height: 1.2;
      background: var(--card-2);
      border: 1px solid var(--border);
      color: var(--text);
    }
    td input.count-input {
      width: 34px;
      min-width: 0;
      background: transparent;
      color: var(--text);
      border: 1px solid transparent;
      border-radius: 6px;
      padding: 4px 1px;
      font-size: 14.5px;
      font-weight: 600;
      text-align: center;
      font-variant-numeric: tabular-nums;
    }
    td input.comment-input {
      width: 100%;
      min-width: 0;
      background: transparent;
      color: var(--text);
      border: 1px solid transparent;
      border-radius: 6px;
      padding: 5px 4px;
      font-size: 13.5px;
      font-weight: 400;
      text-align: left;
    }
    td input:focus {
      outline: none;
      background: var(--bg);
      border-color: var(--accent);
    }
    .photo-btn {
      width: 100%;
      padding: 5px 3px;
      font-size: 13px;
      font-weight: 700;
      justify-content: center;
      border-radius: 7px;
      background: var(--card-2);
      border: 1px solid var(--border);
      color: var(--text);
    }
    .photo-btn.has-photos {
      background: rgba(56, 189, 248, 0.16);
      border-color: var(--accent);
      color: #e0f2fe;
    }
    .total-row td {
      background: var(--card-2);
      font-weight: 700;
      font-size: 15px;
    }
    .note {
      margin-top: 10px;
      font-size: 13px;
      color: var(--muted);
    }

    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(2, 6, 23, 0.86);
      display: none;
      align-items: center;
      justify-content: center;
      padding: 12px;
      z-index: 60;
    }
    .modal-backdrop.open {
      display: flex;
    }
    .modal-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 14px;
      padding: 14px;
      width: 100%;
      max-width: 680px;
      max-height: 90vh;
      display: flex;
      flex-direction: column;
      gap: 12px;
    }
    .modal-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      gap: 10px;
    }
    .modal-title {
      font-size: 18px;
      font-weight: 700;
    }
    .gallery-grid {
      display: grid;
      grid-template-columns: repeat(3, minmax(0, 1fr));
      gap: 8px;
      overflow-y: auto;
      padding-right: 2px;
      max-height: 62vh;
    }
    .gallery-item {
      position: relative;
      aspect-ratio: 1 / 1;
      border-radius: 8px;
      overflow: hidden;
      border: 1px solid var(--border);
      background: var(--bg);
    }
    .gallery-item img {
      width: 100%;
      height: 100%;
      object-fit: cover;
      display: block;
      cursor: pointer;
    }
    .gallery-del {
      position: absolute;
      top: 4px;
      right: 4px;
      padding: 3px 7px;
      font-size: 13px;
      border-radius: 6px;
      background: rgba(15, 23, 42, 0.88);
      border-color: rgba(248, 113, 113, 0.7);
      color: #fecaca;
    }
    .viewer-img {
      max-width: 100%;
      max-height: 68vh;
      object-fit: contain;
      border-radius: 8px;
      align-self: center;
    }
    .modal-footer {
      display: flex;
      justify-content: space-between;
      gap: 8px;
      flex-wrap: wrap;
    }
    .empty-gallery {
      text-align: center;
      color: var(--muted);
      padding: 28px 10px;
      font-size: 15px;
    }
  </style>
</head>
<body>
  <div class="app">
    <div class="header">
      <div class="title-row">
        <h1 id="pageTitle">УЧЁТ НАРЯДОВ — ДЕКАБРЬ 2026</h1>
        <div class="header-controls">
          <label class="month-picker-wrap" for="monthPicker">
            <span>Период:</span>
            <input type="month" id="monthPicker" min="2020-01" max="2035-12" />
          </label>
          <span class="storage-badge" id="storageStatus">IndexedDB (по месяцам и дням)</span>
        </div>
      </div>
      <div class="toolbar">
        <button id="exportExcelBtn" class="excel-btn" type="button" onclick="exportExcel()">📊 Сохранить как файл Excel</button>
        <button class="primary" type="button" onclick="exportJSON()">Бэкап (.json)</button>
        <label class="file-label">
          Загрузить .json
          <input type="file" accept="application/json" onchange="importJSON(event)" hidden />
        </label>
        <button type="button" onclick="exportCSV()">Экспорт (.csv)</button>
        <button type="button" onclick="refreshPageCache()">🔄 Обновить кэш</button>
        <button class="danger" type="button" onclick="resetCurrentMonth()">Сброс месяца</button>
      </div>
    </div>

    <div class="settings">
      <div class="field">
        <label for="goalInput">Цель (%)</label>
        <input type="number" step="any" id="goalInput" />
      </div>
      <div class="field">
        <label for="normalRateInput">Обычный (%)</label>
        <input type="number" step="any" id="normalRateInput" />
      </div>
      <div class="field">
        <label for="restringRateInput">Перетяжка (%)</label>
        <input type="number" step="any" id="restringRateInput" />
      </div>
    </div>

    <div class="summary" id="summaryCards"></div>

    <div class="pace-card" id="paceCard">
      <span>Оставшиеся дни: <strong id="remDaysText">—</strong></span>
      <span>Нужный темп: <strong id="reqPaceText">—</strong></span>
      <span>Текущий темп: <strong id="curPaceText">—</strong></span>
    </div>

    <div class="progress-wrap">
      <div class="progress-top">
        <span>Прогресс цели</span>
        <span id="progressText">0%</span>
      </div>
      <div class="progress-bar">
        <div class="progress-fill" id="progressFill"></div>
      </div>
    </div>

    <div class="filters-bar">
      <span class="filter-label">Фильтр:</span>
      <button type="button" id="filter-all" class="active-filter" onclick="setFilter('all')">Все</button>
      <button type="button" id="filter-data" onclick="setFilter('data')">С данными</button>
      <button type="button" id="filter-photos" onclick="setFilter('photos')">С фото</button>
    </div>

    <div class="table-wrap">
      <table>
        <colgroup>
          <col style="width: 15%;" />
          <col style="width: 8%;" />
          <col style="width: 16%;" />
          <col style="width: 13%;" />
          <col style="width: 13%;" />
          <col style="width: 8%;" />
          <col style="width: 9%;" />
          <col style="width: 10%;" />
          <col style="width: 8%;" />
        </colgroup>
        <thead>
          <tr>
            <th>Дата</th>
            <th>Фото</th>
            <th>Коммент</th>
            <th>Об</th>
            <th>Пер</th>
            <th>Всего</th>
            <th>День%</th>
            <th>Накоп%</th>
            <th>Ост</th>
          </tr>
        </thead>
        <tbody id="tableBody"></tbody>
      </table>
    </div>

    <p class="note">
      Выберите любой месяц и год сверху — каждый период хранится отдельно в IndexedDB вместе с фотографиями и комментариями.
    </p>
  </div>

  <div class="modal-backdrop" id="galleryModal" onclick="closeGalleryModal()">
    <div class="modal-card" onclick="event.stopPropagation()">
      <div class="modal-header">
        <div class="modal-title" id="galleryTitle">Фото за день</div>
        <label class="file-label primary">
          + Добавить фото
          <input type="file" accept="image/*" multiple hidden onchange="addPhotosFromGallery(event)" />
        </label>
      </div>
      <div class="gallery-grid" id="galleryGrid"></div>
      <div class="modal-footer">
        <span id="galleryCount" style="color: var(--muted); font-size: 14px; align-self: center;"></span>
        <button type="button" onclick="closeGalleryModal()">Закрыть</button>
      </div>
    </div>
  </div>

  <div class="modal-backdrop" id="photoViewerModal" onclick="closePhotoViewer()">
    <div class="modal-card" onclick="event.stopPropagation()">
      <img class="viewer-img" id="viewerImg" src="" alt="Фото наряда" />
      <div class="modal-footer">
        <button class="danger" type="button" id="viewerDeleteBtn">Удалить это фото</button>
        <button type="button" onclick="closePhotoViewer()">Назад к списку</button>
      </div>
    </div>
  </div>

  <script>
    const LEGACY_STORAGE_KEY = "naryady_dec_2026_v3";
    const DB_NAME = "NaryadyTrackerMultiMonthDB";
    const DB_VERSION = 1;
    const STORE_DAYS = "daily_records";
    const STORE_META = "month_settings";
    const CACHE_NAME = "naryady-pwa-cache-v2";

    const MONTH_NAMES_UPPER = [
      "ЯНВАРЬ", "ФЕВРАЛЬ", "МАРТ", "АПРЕЛЬ", "МАЙ", "ИЮНЬ",
      "ИЮЛЬ", "АВГУСТ", "СЕНТЯБРЬ", "ОКТЯБРЬ", "НОЯБРЬ", "ДЕКАБРЬ"
    ];

    const MONTH_NAMES_LOWER = [
      "январь", "февраль", "март", "апрель", "май", "июнь",
      "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь"
    ];

    const DEFAULT_SETTINGS = {
      goal: 200,
      rateNormal: 0.8,
      rateRestring: 1.7
    };

    const DEC_2026_SEED = {
      "01.12.2026": { normal: 5, restring: 0, comment: "" },
      "02.12.2026": { normal: 5, restring: 0, comment: "" },
      "03.12.2026": { normal: 12, restring: 0, comment: "" },
      "04.12.2026": { normal: 5, restring: 1, comment: "" },
      "05.12.2026": { normal: 5, restring: 0, comment: "" },
      "07.12.2026": { normal: 7, restring: 0, comment: "" },
      "08.12.2026": { normal: 4, restring: 3, comment: "" }
    };

    let currentYM = "2026-12";
    let activeRowIdx = null;
    let activePhotoIdx = null;
    let currentFilter = "all";
    let state = {
      ym: "2026-12",
      ...structuredClone(DEFAULT_SETTINGS),
      rows: []
    };
    let dbPromise = null;

    function parseYM(ymStr) {
      const m = /^(\d{4})-(\d{2})$/.exec(String(ymStr || "").trim());
      if (m) {
        const year = Number(m[1]);
        const monthIndex = Number(m[2]) - 1;
        if (year >= 1970 && year <= 2100 && monthIndex >= 0 && monthIndex <= 11) {
          return { year, monthIndex };
        }
      }
      return { year: 2026, monthIndex: 11 };
    }

    function formatDMY(day, monthIndex, year) {
      const dd = String(day).padStart(2, "0");
      const mm = String(monthIndex + 1).padStart(2, "0");
      return `${dd}.${mm}.${year}`;
    }

    function buildMonthRows(ymStr, existingByDate = new Map()) {
      const { year, monthIndex } = parseYM(ymStr);
      const daysCount = new Date(year, monthIndex + 1, 0).getDate();
      const rows = [];

      for (let d = 1; d <= daysCount; d++) {
        const dateStr = formatDMY(d, monthIndex, year);
        const saved = existingByDate.get(dateStr);
        const seed = ymStr === "2026-12" ? DEC_2026_SEED[dateStr] : null;

        rows.push({
          date: dateStr,
          normal: saved ? (saved.normal ?? "") : (seed ? seed.normal : ""),
          restring: saved ? (saved.restring ?? "") : (seed ? seed.restring : ""),
          comment: saved ? (saved.comment ?? "") : (seed ? seed.comment : ""),
          photos: saved && Array.isArray(saved.photos) ? saved.photos : []
        });
      }
      return rows;
    }

    function setupAppManifestAndSW() {
      try {
        const svgIcon = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 192 192"><rect width="192" height="192" rx="40" fill="#1f4e78"/><text x="96" y="118" font-size="82" text-anchor="middle" fill="#ffffff" font-family="sans-serif" font-weight="bold">Н</text></svg>`;
        const iconUrl = "data:image/svg+xml;base64," + btoa(unescape(encodeURIComponent(svgIcon)));

        const appleIconLink = document.createElement("link");
        appleIconLink.rel = "apple-touch-icon";
        appleIconLink.href = iconUrl;
        document.head.appendChild(appleIconLink);

        const manifest = {
          name: "Учёт нарядов",
          short_name: "Учёт нарядов",
          start_url: location.href,
          scope: location.href,
          display: "standalone",
          background_color: "#0b1120",
          theme_color: "#0b1120",
          icons: [
            { src: iconUrl, sizes: "192x192", type: "image/svg+xml", purpose: "any" }
          ]
        };
        const blob = new Blob([JSON.stringify(manifest)], { type: "application/manifest+json" });
        const manifestLink = document.createElement("link");
        manifestLink.rel = "manifest";
        manifestLink.href = URL.createObjectURL(blob);
        document.head.appendChild(manifestLink);
      } catch {}

      if ("serviceWorker" in navigator && (location.protocol === "https:" || location.hostname === "localhost" || location.hostname === "127.0.0.1")) {
        const swCode = `
          const CACHE = "${CACHE_NAME}";
          self.addEventListener("install", (event) => {
            event.waitUntil(
              caches.open(CACHE).then((cache) => cache.addAll([self.registration.scope]).catch(() => {}))
            );
            self.skipWaiting();
          });
          self.addEventListener("activate", (event) => {
            event.waitUntil(
              caches.keys().then((keys) => Promise.all(keys.filter((k) => k !== CACHE).map((k) => caches.delete(k))))
            );
            self.clients.claim();
          });
          self.addEventListener("fetch", (event) => {
            if (event.request.method !== "GET") return;
            event.respondWith(
              caches.match(event.request).then((cached) => {
                const networkFetch = fetch(event.request)
                  .then((response) => {
                    if (response && response.ok && event.request.url.startsWith(self.location.origin)) {
                      const clone = response.clone();
                      caches.open(CACHE).then((c) => c.put(event.request, clone)).catch(() => {});
                    }
                    return response;
                  })
                  .catch(() => cached);
                return cached || networkFetch;
              })
            );
          });
        `;
        const swBlob = new Blob([swCode], { type: "application/javascript" });
        const swUrl = URL.createObjectURL(swBlob);
        navigator.serviceWorker.register(swUrl).catch(() => {});
      }
    }

    async function refreshPageCache() {
      try {
        if ("caches" in window) {
          const keys = await caches.keys();
          await Promise.all(keys.map((k) => caches.delete(k)));
        }
        if ("serviceWorker" in navigator) {
          const regs = await navigator.serviceWorker.getRegistrations();
          await Promise.all(regs.map((r) => r.unregister()));
        }
      } catch {}
      location.reload();
    }

    function openDB() {
      if (dbPromise) return dbPromise;
      dbPromise = new Promise((resolve, reject) => {
        if (!("indexedDB" in window)) {
          reject(new Error("IndexedDB недоступен"));
          return;
        }
        const req = indexedDB.open(DB_NAME, DB_VERSION);
        req.onupgradeneeded = (e) => {
          const db = e.target.result;
          if (!db.objectStoreNames.contains(STORE_DAYS)) {
            const dayStore = db.createObjectStore(STORE_DAYS, { keyPath: "key" });
            dayStore.createIndex("ym", "ym", { unique: false });
          }
          if (!db.objectStoreNames.contains(STORE_META)) {
            db.createObjectStore(STORE_META, { keyPath: "ym" });
          }
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
      return dbPromise;
    }

    async function idbGetDaysByYM(ymStr) {
      const db = await openDB();
      return new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_DAYS, "readonly");
        const index = tx.objectStore(STORE_DAYS).index("ym");
        const req = index.getAll(ymStr);
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => reject(req.error);
      });
    }

    async function idbGetAllDays() {
      const db = await openDB();
      return new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_DAYS, "readonly");
        const req = tx.objectStore(STORE_DAYS).getAll();
        req.onsuccess = () => resolve(req.result || []);
        req.onerror = () => reject(req.error);
      });
    }

    async function idbGetMonthMeta(ymStr) {
      const db = await openDB();
      return new Promise((resolve, reject) => {
        const tx = db.transaction(STORE_META, "readonly");
        const req = tx.objectStore(STORE_META).get(ymStr);
        req.onsuccess = () => resolve(req.result || null);
        req.onerror = () => reject(req.error);
      });
    }

    async function saveMonthMetaToDB(ymStr, meta) {
      try {
        const db = await openDB();
        await new Promise((resolve, reject) => {
          const tx = db.transaction(STORE_META, "readwrite");
          tx.objectStore(STORE_META).put({
            ym: ymStr,
            goal: Number(meta.goal ?? DEFAULT_SETTINGS.goal),
            rateNormal: Number(meta.rateNormal ?? DEFAULT_SETTINGS.rateNormal),
            rateRestring: Number(meta.rateRestring ?? DEFAULT_SETTINGS.rateRestring)
          });
          tx.oncomplete = () => resolve();
          tx.onerror = () => reject(tx.error);
        });
      } catch (e) {
        console.error("Ошибка сохранения настроек месяца:", e);
      }
    }

    async function saveDayToDB(ymStr, row) {
      try {
        const db = await openDB();
        const record = {
          key: `${ymStr}::${row.date}`,
          ym: ymStr,
          date: row.date,
          normal: row.normal ?? "",
          restring: row.restring ?? "",
          comment: row.comment ?? "",
          photos: Array.isArray(row.photos) ? row.photos : []
        };
        await new Promise((resolve, reject) => {
          const tx = db.transaction(STORE_DAYS, "readwrite");
          tx.objectStore(STORE_DAYS).put(record);
          tx.oncomplete = () => resolve();
          tx.onerror = () => reject(tx.error);
        });
      } catch (e) {
        console.error("Ошибка сохранения дня и фото в IndexedDB:", e);
      }
    }

    async function saveMonthStateToDB(targetState) {
      try {
        const db = await openDB();
        await new Promise((resolve, reject) => {
          const tx = db.transaction(STORE_DAYS, "readwrite");
          const store = tx.objectStore(STORE_DAYS);
          const idx = store.index("ym");
          const keyReq = idx.getAllKeys(targetState.ym);
          keyReq.onsuccess = () => {
            for (const k of keyReq.result || []) {
              store.delete(k);
            }
            for (const row of targetState.rows) {
              store.put({
                key: `${targetState.ym}::${row.date}`,
                ym: targetState.ym,
                date: row.date,
                normal: row.normal ?? "",
                restring: row.restring ?? "",
                comment: row.comment ?? "",
                photos: Array.isArray(row.photos) ? row.photos : []
              });
            }
          };
          tx.oncomplete = () => resolve();
          tx.onerror = () => reject(tx.error);
        });
        await saveMonthMetaToDB(targetState.ym, targetState);
      } catch (e) {
        console.error("Ошибка сохранения месяца в IndexedDB:", e);
      }
    }

    function readLegacyLocalStorage() {
      try {
        const raw =
          localStorage.getItem(LEGACY_STORAGE_KEY) ||
          localStorage.getItem("naryady_dec_2026_v2") ||
          localStorage.getItem("naryady_dec_2026_v1");
        if (!raw) return null;
        return JSON.parse(raw);
      } catch {
        return null;
      }
    }

    function clearLegacyLocalStorage() {
      try {
        localStorage.removeItem(LEGACY_STORAGE_KEY);
        localStorage.removeItem("naryady_dec_2026_v2");
        localStorage.removeItem("naryady_dec_2026_v1");
      } catch {}
    }

    function readLegacyDB(dbName, storeName, recordKey = null) {
      return new Promise((resolve) => {
        if (!("indexedDB" in window)) return resolve(null);
        const req = indexedDB.open(dbName, 1);
        req.onupgradeneeded = (e) => {
          const db = e.target.result;
          if (!db.objectStoreNames.contains(storeName)) {
            db.createObjectStore(storeName, storeName === "daily_records" ? { keyPath: "date" } : undefined);
          }
        };
        req.onsuccess = (e) => {
          const db = e.target.result;
          if (!db.objectStoreNames.contains(storeName)) return resolve(null);
          const tx = db.transaction(storeName, "readonly");
          const store = tx.objectStore(storeName);
          const getReq = recordKey ? store.get(recordKey) : store.getAll();
          getReq.onsuccess = () => resolve(getReq.result || null);
          getReq.onerror = () => resolve(null);
        };
        req.onerror = () => resolve(null);
      });
    }

    async function migrateLegacyIfNeeded() {
      const allDays = await idbGetAllDays();
      const decMeta = await idbGetMonthMeta("2026-12");
      if (allDays.length > 0 || decMeta) return false;

      const lsData = readLegacyLocalStorage();
      if (lsData && Array.isArray(lsData.rows)) {
        const rows = buildMonthRows("2026-12", new Map(lsData.rows.map((r) => [r.date, r])));
        await saveMonthStateToDB({
          ym: "2026-12",
          goal: Number(lsData.goal ?? DEFAULT_SETTINGS.goal),
          rateNormal: Number(lsData.rateNormal ?? DEFAULT_SETTINGS.rateNormal),
          rateRestring: Number(lsData.rateRestring ?? DEFAULT_SETTINGS.rateRestring),
          rows
        });
        clearLegacyLocalStorage();
        return true;
      }

      const oldDaily = await readLegacyDB("NaryadyTrackerDailyDB", "daily_records");
      const oldMeta = await readLegacyDB("NaryadyTrackerDailyDB", "meta_settings", "month_settings");
      if (Array.isArray(oldDaily) && oldDaily.length > 0) {
        const rows = buildMonthRows("2026-12", new Map(oldDaily.map((r) => [r.date, r])));
        await saveMonthStateToDB({
          ym: "2026-12",
          goal: Number(oldMeta?.goal ?? DEFAULT_SETTINGS.goal),
          rateNormal: Number(oldMeta?.rateNormal ?? DEFAULT_SETTINGS.rateNormal),
          rateRestring: Number(oldMeta?.rateRestring ?? DEFAULT_SETTINGS.rateRestring),
          rows
        });
        return true;
      }

      const singleDb = await readLegacyDB("NaryadyTrackerDB", "app_state", "december_2026");
      if (singleDb && Array.isArray(singleDb.rows)) {
        const rows = buildMonthRows("2026-12", new Map(singleDb.rows.map((r) => [r.date, r])));
        await saveMonthStateToDB({
          ym: "2026-12",
          goal: Number(singleDb.goal ?? DEFAULT_SETTINGS.goal),
          rateNormal: Number(singleDb.rateNormal ?? DEFAULT_SETTINGS.rateNormal),
          rateRestring: Number(singleDb.rateRestring ?? DEFAULT_SETTINGS.rateRestring),
          rows
        });
        return true;
      }

      return false;
    }

    async function loadMonth(ymStr) {
      currentYM = ymStr;
      const statusEl = document.getElementById("storageStatus");
      try {
        const migrated = await migrateLegacyIfNeeded();
        const [savedDays, savedMeta] = await Promise.all([
          idbGetDaysByYM(ymStr),
          idbGetMonthMeta(ymStr)
        ]);
        const dayMap = new Map(savedDays.map((d) => [d.date, d]));
        state = {
          ym: ymStr,
          goal: Number(savedMeta?.goal ?? DEFAULT_SETTINGS.goal),
          rateNormal: Number(savedMeta?.rateNormal ?? DEFAULT_SETTINGS.rateNormal),
          rateRestring: Number(savedMeta?.rateRestring ?? DEFAULT_SETTINGS.rateRestring),
          rows: buildMonthRows(ymStr, dayMap)
        };
        if (!savedMeta && savedDays.length === 0 && ymStr !== "2026-12") {
          await saveMonthMetaToDB(ymStr, state);
        }
        statusEl.textContent = migrated ? "IndexedDB • мигрировано" : "IndexedDB • по месяцам";
      } catch (e) {
        console.error("Ошибка загрузки месяца:", e);
        state = {
          ym: ymStr,
          ...structuredClone(DEFAULT_SETTINGS),
          rows: buildMonthRows(ymStr)
        };
        statusEl.textContent = "Память устройства";
      }
    }

    function parseDateParts(dateStr, fallbackDay = 1) {
      const m = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(String(dateStr || "").trim());
      if (m) {
        return {
          day: Number(m[1]),
          monthIndex: Number(m[2]) - 1,
          year: Number(m[3])
        };
      }
      const { year, monthIndex } = parseYM(currentYM);
      return { day: fallbackDay, monthIndex, year };
    }

    function isWeekendDate(parts) {
      const dt = new Date(parts.year, parts.monthIndex, parts.day);
      const wd = dt.getDay();
      return wd === 0 || wd === 6;
    }

    function isTodayDate(parts) {
      const now = new Date();
      return (
        now.getFullYear() === parts.year &&
        now.getMonth() === parts.monthIndex &&
        now.getDate() === parts.day
      );
    }

    function fmtNum(val, decimals = 1) {
      if (val === "" || val === null || val === undefined || Number.isNaN(val)) return "";
      return Number(val.toFixed(decimals)).toString();
    }

    function computeAll() {
      let totalNormal = 0;
      let totalRestring = 0;
      let totalOrders = 0;
      let totalDayPct = 0;
      let cumulative = 0;
      let hasAnyPct = false;
      let activeDaysCount = 0;

      const computedRows = state.rows.map((row, idx) => {
        const nVal = row.normal === "" ? null : Number(row.normal);
        const rVal = row.restring === "" ? null : Number(row.restring);
        const hasInput = (nVal !== null && !Number.isNaN(nVal)) || (rVal !== null && !Number.isNaN(rVal));

        const nNum = nVal && !Number.isNaN(nVal) ? nVal : 0;
        const rNum = rVal && !Number.isNaN(rVal) ? rVal : 0;

        totalNormal += nNum;
        totalRestring += rNum;

        const totalDay = hasInput ? nNum + rNum : null;
        if (totalDay !== null) totalOrders += totalDay;

        const dayPct = totalDay !== null ? nNum * state.rateNormal + rNum * state.rateRestring : null;
        if (dayPct !== null) {
          totalDayPct += dayPct;
          cumulative += dayPct;
          hasAnyPct = true;
          activeDaysCount += 1;
        }

        const cumDisplay = hasAnyPct ? cumulative : null;
        const leftDisplay = cumDisplay !== null ? state.goal - cumDisplay : null;
        const parts = parseDateParts(row.date, idx + 1);

        return {
          ...row,
          idx,
          parts,
          hasInput,
          totalDay,
          dayPct,
          cumDisplay,
          leftDisplay
        };
      });

      const finalPct = hasAnyPct ? cumulative : 0;
      const finalLeft = state.goal - finalPct;

      const now = new Date();
      const { year, monthIndex } = parseYM(currentYM);
      const daysInMonth = state.rows.length || new Date(year, monthIndex + 1, 0).getDate();
      let remainingDays = 0;
      if (now.getFullYear() < year || (now.getFullYear() === year && now.getMonth() < monthIndex)) {
        remainingDays = daysInMonth;
      } else if (now.getFullYear() === year && now.getMonth() === monthIndex) {
        remainingDays = Math.max(0, daysInMonth - now.getDate() + 1);
      }

      const requiredPace = remainingDays > 0 ? Math.max(0, finalLeft) / remainingDays : 0;
      const currentPace = activeDaysCount > 0 ? finalPct / activeDaysCount : 0;

      return {
        computedRows,
        totalNormal,
        totalRestring,
        totalOrders,
        totalDayPct,
        finalPct,
        finalLeft,
        remainingDays,
        requiredPace,
        currentPace
      };
    }

    function updateSummaryAndTotals(data) {
      document.getElementById("summaryCards").innerHTML = `
        <div class="stat"><div class="label">Цель (%)</div><div class="value">${fmtNum(state.goal, 2)}</div></div>
        <div class="stat"><div class="label">Обычных</div><div class="value">${fmtNum(data.totalNormal, 0)}</div></div>
        <div class="stat"><div class="label">Перетяжек</div><div class="value">${fmtNum(data.totalRestring, 0)}</div></div>
        <div class="stat"><div class="label">Всего</div><div class="value">${fmtNum(data.totalOrders, 0)}</div></div>
        <div class="stat"><div class="label">Набрано %</div><div class="value">${fmtNum(data.finalPct, 1)}</div></div>
        <div class="stat"><div class="label">Осталось %</div><div class="value">${fmtNum(data.finalLeft, 1)}</div></div>
      `;

      document.getElementById("remDaysText").textContent = `${data.remainingDays} дн.`;
      document.getElementById("reqPaceText").textContent = `${fmtNum(data.requiredPace, 2)}%/дн.`;
      document.getElementById("curPaceText").textContent = `${fmtNum(data.currentPace, 2)}%/раб.дн.`;

      const ratio = state.goal > 0 ? Math.max(0, Math.min(100, (data.finalPct / state.goal) * 100)) : 0;
      document.getElementById("progressFill").style.width = ratio + "%";
      document.getElementById("progressText").textContent = `${fmtNum(data.finalPct, 1)} / ${fmtNum(state.goal, 1)} (${ratio.toFixed(1)}%)`;

      data.computedRows.forEach((r) => {
        const tr = document.querySelector(`tr[data-row-idx="${r.idx}"]`);
        if (!tr) return;
        tr.querySelector(".cell-total").textContent = r.totalDay === null ? "" : fmtNum(r.totalDay, 0);
        tr.querySelector(".cell-day-pct").textContent = r.dayPct === null ? "" : fmtNum(r.dayPct, 1);
        tr.querySelector(".cell-cum-pct").textContent = r.cumDisplay === null ? "" : fmtNum(r.cumDisplay, 1);
        tr.querySelector(".cell-left-pct").textContent = r.leftDisplay === null ? "" : fmtNum(r.leftDisplay, 1);
      });

      const totalTr = document.getElementById("totalRow");
      if (totalTr) {
        totalTr.querySelector(".tot-normal").textContent = fmtNum(data.totalNormal, 0);
        totalTr.querySelector(".tot-restring").textContent = fmtNum(data.totalRestring, 0);
        totalTr.querySelector(".tot-orders").textContent = fmtNum(data.totalOrders, 0);
        totalTr.querySelector(".tot-day-pct").textContent = fmtNum(data.totalDayPct, 1);
        totalTr.querySelector(".tot-final-pct").textContent = fmtNum(data.finalPct, 1);
        totalTr.querySelector(".tot-final-left").textContent = fmtNum(data.finalLeft, 1);
      }
    }

    function render() {
      const { year, monthIndex } = parseYM(currentYM);
      const monthUpper = MONTH_NAMES_UPPER[monthIndex] || "МЕСЯЦ";
      const heading = `УЧЁТ НАРЯДОВ — ${monthUpper} ${year}`;
      document.getElementById("pageTitle").textContent = heading;
      document.title = heading;
      document.getElementById("monthPicker").value = currentYM;
      document.getElementById("goalInput").value = state.goal;
      document.getElementById("normalRateInput").value = state.rateNormal;
      document.getElementById("restringRateInput").value = state.rateRestring;

      const data = computeAll();
      const tbody = document.getElementById("tableBody");
      tbody.innerHTML = "";

      const filteredRows = data.computedRows.filter((r) => {
        if (currentFilter === "data") return r.hasInput || Boolean(r.comment && r.comment.trim()) || (r.photos && r.photos.length > 0);
        if (currentFilter === "photos") return Array.isArray(r.photos) && r.photos.length > 0;
        return true;
      });

      filteredRows.forEach((r) => {
        const photoCount = (r.photos || []).length;
        const btnClass = photoCount > 0 ? "photo-btn has-photos" : "photo-btn";
        const btnLabel = photoCount > 0 ? `📷${photoCount}` : "📷";
        const today = isTodayDate(r.parts);
        const weekend = isWeekendDate(r.parts);
        const rowClasses = [
          weekend ? "weekend-row" : "",
          today ? "today-row" : ""
        ].filter(Boolean).join(" ");

        const tr = document.createElement("tr");
        tr.setAttribute("data-row-idx", r.idx);
        if (rowClasses) tr.className = rowClasses;

        tr.innerHTML = `
          <td class="date-cell">${r.date}${today ? '<span class="today-pill">сегодня</span>' : ""}</td>
          <td>
            <button type="button" class="${btnClass}" onclick="openGalleryModal(${r.idx})" title="Открыть фото за ${r.date}">
              ${btnLabel}
            </button>
          </td>
          <td>
            <input class="comment-input" type="text" value="${escapeHtml(r.comment || "")}" placeholder="..." oninput="updateCell(${r.idx}, 'comment', this.value)" />
          </td>
          <td class="num">
            <div class="stepper">
              <button type="button" class="step-btn" onclick="stepCell(${r.idx}, 'normal', -1)" title="Уменьшить">−</button>
              <input class="count-input" type="number" min="0" step="1" value="${r.normal}" oninput="updateCell(${r.idx}, 'normal', this.value)" />
              <button type="button" class="step-btn" onclick="stepCell(${r.idx}, 'normal', 1)" title="Увеличить">+</button>
            </div>
          </td>
          <td class="num">
            <div class="stepper">
              <button type="button" class="step-btn" onclick="stepCell(${r.idx}, 'restring', -1)" title="Уменьшить">−</button>
              <input class="count-input" type="number" min="0" step="1" value="${r.restring}" oninput="updateCell(${r.idx}, 'restring', this.value)" />
              <button type="button" class="step-btn" onclick="stepCell(${r.idx}, 'restring', 1)" title="Увеличить">+</button>
            </div>
          </td>
          <td class="num cell-total">${r.totalDay === null ? "" : fmtNum(r.totalDay, 0)}</td>
          <td class="num cell-day-pct">${r.dayPct === null ? "" : fmtNum(r.dayPct, 1)}</td>
          <td class="num cell-cum-pct">${r.cumDisplay === null ? "" : fmtNum(r.cumDisplay, 1)}</td>
          <td class="num cell-left-pct">${r.leftDisplay === null ? "" : fmtNum(r.leftDisplay, 1)}</td>
        `;
        tbody.appendChild(tr);
      });

      const totalTr = document.createElement("tr");
      totalTr.id = "totalRow";
      totalTr.className = "total-row";
      totalTr.innerHTML = `
        <td class="date-cell">ИТОГО</td>
        <td></td>
        <td></td>
        <td class="num tot-normal">${fmtNum(data.totalNormal, 0)}</td>
        <td class="num tot-restring">${fmtNum(data.totalRestring, 0)}</td>
        <td class="num tot-orders">${fmtNum(data.totalOrders, 0)}</td>
        <td class="num tot-day-pct">${fmtNum(data.totalDayPct, 1)}</td>
        <td class="num tot-final-pct">${fmtNum(data.finalPct, 1)}</td>
        <td class="num tot-final-left">${fmtNum(data.finalLeft, 1)}</td>
      `;
      tbody.appendChild(totalTr);

      updateSummaryAndTotals(data);

      if (activeRowIdx !== null && document.getElementById("galleryModal").classList.contains("open")) {
        renderGallery();
      }
    }

    function setFilter(filterName) {
      currentFilter = filterName;
      ["all", "data", "photos"].forEach((f) => {
        const btn = document.getElementById(`filter-${f}`);
        if (btn) btn.classList.toggle("active-filter", f === filterName);
      });
      render();
    }

    function escapeHtml(str) {
      return String(str)
        .replaceAll("&", "&amp;")
        .replaceAll("<", "&lt;")
        .replaceAll(">", "&gt;")
        .replaceAll('"', "&quot;");
    }

    async function updateCell(idx, field, val) {
      if (field === "comment") {
        state.rows[idx].comment = val;
      } else {
        state.rows[idx][field] = val === "" ? "" : Math.max(0, Number(val));
      }
      await saveDayToDB(currentYM, state.rows[idx]);
      updateSummaryAndTotals(computeAll());
    }

    async function stepCell(idx, field, delta) {
      const cur = state.rows[idx][field];
      const baseNum = cur === "" || cur === null || cur === undefined ? 0 : Number(cur);
      const nextVal = Math.max(0, (Number.isNaN(baseNum) ? 0 : baseNum) + delta);
      state.rows[idx][field] = nextVal;
      await saveDayToDB(currentYM, state.rows[idx]);

      const tr = document.querySelector(`tr[data-row-idx="${idx}"]`);
      if (tr) {
        const inputs = tr.querySelectorAll("input.count-input");
        if (field === "normal" && inputs[0]) inputs[0].value = nextVal;
        if (field === "restring" && inputs[1]) inputs[1].value = nextVal;
      }
      updateSummaryAndTotals(computeAll());
    }

    function compressImageToDataUrl(file, maxSize = 1280, quality = 0.75) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = (e) => {
          const img = new Image();
          img.onload = () => {
            let { width, height } = img;
            if (width > maxSize || height > maxSize) {
              if (width > height) {
                height = Math.round((height * maxSize) / width);
                width = maxSize;
              } else {
                width = Math.round((width * maxSize) / height);
                height = maxSize;
              }
            }
            const canvas = document.createElement("canvas");
            canvas.width = width;
            canvas.height = height;
            const ctx = canvas.getContext("2d");
            ctx.drawImage(img, 0, 0, width, height);
            resolve(canvas.toDataURL("image/jpeg", quality));
          };
          img.onerror = reject;
          img.src = e.target.result;
        };
        reader.onerror = reject;
        reader.readAsDataURL(file);
      });
    }

    function openGalleryModal(rowIdx) {
      activeRowIdx = rowIdx;
      renderGallery();
      document.getElementById("galleryModal").classList.add("open");
    }

    function closeGalleryModal() {
      activeRowIdx = null;
      document.getElementById("galleryModal").classList.remove("open");
    }

    function renderGallery() {
      if (activeRowIdx === null) return;
      const row = state.rows[activeRowIdx];
      const photos = row.photos || [];
      document.getElementById("galleryTitle").textContent = `Фото — ${row.date}`;
      document.getElementById("galleryCount").textContent = `Всего фото: ${photos.length}`;

      const grid = document.getElementById("galleryGrid");
      if (!photos.length) {
        grid.innerHTML = `<div class="empty-gallery" style="grid-column: 1 / -1;">Фото за этот день пока нет. Нажмите «+ Добавить фото», чтобы выбрать сразу несколько.</div>`;
        return;
      }

      grid.innerHTML = photos
        .map(
          (src, pIdx) => `
          <div class="gallery-item">
            <img src="${src}" alt="Фото ${pIdx + 1}" onclick="openPhotoViewer(${activeRowIdx}, ${pIdx})" />
            <button type="button" class="gallery-del" onclick="deletePhoto(${activeRowIdx}, ${pIdx})" title="Удалить">✕</button>
          </div>
        `
        )
        .join("");
    }

    async function addPhotosFromGallery(event) {
      if (activeRowIdx === null) return;
      const files = Array.from(event.target.files || []);
      event.target.value = "";
      if (!files.length) return;

      const targetRowIdx = activeRowIdx;
      const targetYM = currentYM;
      state.rows[targetRowIdx].photos = state.rows[targetRowIdx].photos || [];

      const converted = await Promise.all(
        files.map((file) => compressImageToDataUrl(file).catch(() => null))
      );

      for (const dataUrl of converted) {
        if (dataUrl) {
          state.rows[targetRowIdx].photos.push(dataUrl);
        }
      }

      await saveDayToDB(targetYM, state.rows[targetRowIdx]);
      render();
    }

    async function deletePhoto(rowIdx, photoIdx) {
      state.rows[rowIdx].photos.splice(photoIdx, 1);
      await saveDayToDB(currentYM, state.rows[rowIdx]);
      render();
    }

    function openPhotoViewer(rowIdx, photoIdx) {
      const src = state.rows[rowIdx]?.photos?.[photoIdx];
      if (!src) return;
      activePhotoIdx = photoIdx;
      document.getElementById("viewerImg").src = src;
      document.getElementById("photoViewerModal").classList.add("open");
    }

    function closePhotoViewer() {
      activePhotoIdx = null;
      document.getElementById("photoViewerModal").classList.remove("open");
    }

    document.getElementById("viewerDeleteBtn").addEventListener("click", async () => {
      if (activeRowIdx === null || activePhotoIdx === null) return;
      state.rows[activeRowIdx].photos.splice(activePhotoIdx, 1);
      await saveDayToDB(currentYM, state.rows[activeRowIdx]);
      closePhotoViewer();
      render();
    });

    async function resetCurrentMonth() {
      const { year, monthIndex } = parseYM(currentYM);
      const label = `${MONTH_NAMES_LOWER[monthIndex] || currentYM} ${year}`;
      if (!confirm(`Очистить все данные и фото за ${label}?`)) return;
      state = {
        ym: currentYM,
        ...structuredClone(DEFAULT_SETTINGS),
        rows: buildMonthRows(currentYM)
      };
      await saveMonthStateToDB(state);
      render();
    }

    function exportJSON() {
      const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `uchet-naryadov-${currentYM}.json`;
      a.click();
      URL.revokeObjectURL(url);
    }

    function importJSON(event) {
      const file = event.target.files[0];
      event.target.value = "";
      if (!file) return;
      const reader = new FileReader();
      reader.onload = async (e) => {
        try {
          const parsed = JSON.parse(e.target.result);
          if (!Array.isArray(parsed.rows)) throw new Error("Неверный формат файла");
          const targetYM = /^\d{4}-\d{2}$/.test(parsed.ym) ? parsed.ym : currentYM;
          const mapByDate = new Map(parsed.rows.map((r) => [r.date, r]));
          state = {
            ym: targetYM,
            goal: Number(parsed.goal ?? DEFAULT_SETTINGS.goal),
            rateNormal: Number(parsed.rateNormal ?? DEFAULT_SETTINGS.rateNormal),
            rateRestring: Number(parsed.rateRestring ?? DEFAULT_SETTINGS.rateRestring),
            rows: buildMonthRows(targetYM, mapByDate)
          };
          currentYM = targetYM;
          await saveMonthStateToDB(state);
          render();
        } catch (err) {
          alert("Ошибка при загрузке JSON: " + err.message);
        }
      };
      reader.readAsText(file);
    }

    function exportCSV() {
      const data = computeAll();
      const headers = ["Дата", "Обычные наряды", "Перетяжки", "Всего нарядов", "За день (%)", "Накоплено (%)", "Фото (шт.)", "Комментарий", "Осталось до цели"];
      const lines = [headers.join(";")];

      data.computedRows.forEach((r) => {
        lines.push([
          r.date,
          r.normal,
          r.restring,
          fmtNum(r.totalDay, 0),
          fmtNum(r.dayPct, 1),
          fmtNum(r.cumDisplay, 1),
          (r.photos || []).length,
          `"${(r.comment || "").replaceAll('"', '""')}"`,
          fmtNum(r.leftDisplay, 1)
        ].join(";"));
      });

      const blob = new Blob(["\uFEFF" + lines.join("\n")], { type: "text/csv;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `uchet-naryadov-${currentYM}.csv`;
      a.click();
      URL.revokeObjectURL(url);
    }

    function exportOfflineFallbackXLS(calc, monthNameUpper, year) {
      const totalPhotos = state.rows.reduce((sum, r) => sum + ((r.photos || []).length), 0);
      const rowsXml = calc.computedRows.map((r) => `
        <Row>
          <Cell><Data ss:Type="String">${escapeHtml(r.date)}</Data></Cell>
          <Cell><Data ss:Type="${r.normal === "" ? "String" : "Number"}">${r.normal === "" ? "" : Number(r.normal)}</Data></Cell>
          <Cell><Data ss:Type="${r.restring === "" ? "String" : "Number"}">${r.restring === "" ? "" : Number(r.restring)}</Data></Cell>
          <Cell><Data ss:Type="${r.totalDay === null ? "String" : "Number"}">${r.totalDay === null ? "" : r.totalDay}</Data></Cell>
          <Cell><Data ss:Type="${r.dayPct === null ? "String" : "Number"}">${r.dayPct === null ? "" : Number(r.dayPct.toFixed(1))}</Data></Cell>
          <Cell><Data ss:Type="${r.cumDisplay === null ? "String" : "Number"}">${r.cumDisplay === null ? "" : Number(r.cumDisplay.toFixed(1))}</Data></Cell>
          <Cell><Data ss:Type="Number">${(r.photos || []).length}</Data></Cell>
          <Cell><Data ss:Type="String">${escapeHtml(r.comment || "")}</Data></Cell>
          <Cell><Data ss:Type="${r.leftDisplay === null ? "String" : "Number"}">${r.leftDisplay === null ? "" : Number(r.leftDisplay.toFixed(1))}</Data></Cell>
        </Row>
      `).join("");

      const xml = `<?xml version="1.0"?>
<?mso-application progid="Excel.Sheet"?>
<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"
 xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet">
  <Worksheet ss:Name="Наряды ${monthNameUpper.toLowerCase()}">
    <Table>
      <Row><Cell><Data ss:Type="String">УЧЁТ НАРЯДОВ — ${monthNameUpper} ${year}</Data></Cell></Row>
      <Row>
        <Cell><Data ss:Type="String">Дата</Data></Cell>
        <Cell><Data ss:Type="String">Обычные наряды</Data></Cell>
        <Cell><Data ss:Type="String">Перетяжки</Data></Cell>
        <Cell><Data ss:Type="String">Всего нарядов</Data></Cell>
        <Cell><Data ss:Type="String">За день (%)</Data></Cell>
        <Cell><Data ss:Type="String">Накоплено (%)</Data></Cell>
        <Cell><Data ss:Type="String">Фото (шт.)</Data></Cell>
        <Cell><Data ss:Type="String">Комментарий</Data></Cell>
        <Cell><Data ss:Type="String">Осталось (%)</Data></Cell>
      </Row>
      ${rowsXml}
    </Table>
  </Worksheet>
  <Worksheet ss:Name="Сводка">
    <Table>
      <Row><Cell><Data ss:Type="String">Цель (%)</Data></Cell><Cell><Data ss:Type="Number">${Number(state.goal) || 0}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Обычных нарядов</Data></Cell><Cell><Data ss:Type="Number">${calc.totalNormal}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Перетяжек</Data></Cell><Cell><Data ss:Type="Number">${calc.totalRestring}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Всего нарядов</Data></Cell><Cell><Data ss:Type="Number">${calc.totalOrders}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Набрано (%)</Data></Cell><Cell><Data ss:Type="Number">${Number(calc.finalPct.toFixed(1))}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Осталось (%)</Data></Cell><Cell><Data ss:Type="Number">${Number(calc.finalLeft.toFixed(1))}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Оставшиеся дни</Data></Cell><Cell><Data ss:Type="Number">${calc.remainingDays}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Нужный темп (%/дн.)</Data></Cell><Cell><Data ss:Type="Number">${Number(calc.requiredPace.toFixed(2))}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Текущий темп (%/раб.дн.)</Data></Cell><Cell><Data ss:Type="Number">${Number(calc.currentPace.toFixed(2))}</Data></Cell></Row>
      <Row><Cell><Data ss:Type="String">Прикреплено фото (шт.)</Data></Cell><Cell><Data ss:Type="Number">${totalPhotos}</Data></Cell></Row>
    </Table>
  </Worksheet>
</Workbook>`;

      const blob = new Blob([xml], { type: "application/vnd.ms-excel;charset=utf-8;" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `uchet_naryadov_${currentYM}.xls`;
      a.click();
      URL.revokeObjectURL(url);
    }

    async function exportExcel() {
      const calc = computeAll();
      const { year, monthIndex } = parseYM(currentYM);
      const monthNameUpper = MONTH_NAMES_UPPER[monthIndex] || "МЕСЯЦ";
      const daysInMonth = state.rows.length;

      if (!window.ExcelJS) {
        exportOfflineFallbackXLS(calc, monthNameUpper, year);
        return;
      }

      const btn = document.getElementById("exportExcelBtn");
      const prevText = btn.textContent;
      btn.disabled = true;
      btn.textContent = "⏳ Формирую Excel...";

      try {
        const workbook = new ExcelJS.Workbook();
        const headerDarkFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1F4E78" } };
        const tableHeadFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF4472C4" } };
        const paramFill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFF2CC" } };
        const whiteBoldFont = { color: { argb: "FFFFFFFF" }, bold: true, size: 11 };
        const thinBorder = {
          top: { style: "thin", color: { argb: "FFD9D9D9" } },
          left: { style: "thin", color: { argb: "FFD9D9D9" } },
          bottom: { style: "thin", color: { argb: "FFD9D9D9" } },
          right: { style: "thin", color: { argb: "FFD9D9D9" } }
        };

        const mainSheetName = `Наряды ${monthNameUpper.toLowerCase()}`;
        const wsMain = workbook.addWorksheet(mainSheetName);
        wsMain.mergeCells("A1:I1");
        const titleCell = wsMain.getCell("A1");
        titleCell.value = `УЧЁТ НАРЯДОВ — ${monthNameUpper} ${year}`;
        titleCell.fill = headerDarkFill;
        titleCell.font = { color: { argb: "FFFFFFFF" }, bold: true, size: 13 };
        titleCell.alignment = { vertical: "middle", horizontal: "center" };
        wsMain.getRow(1).height = 28;

        wsMain.getCell("A3").value = "Цель";
        wsMain.getCell("A3").font = { bold: true };
        wsMain.getCell("B3").value = Number(state.goal) || 0;
        wsMain.getCell("B3").numFmt = '0.0"%"';
        wsMain.getCell("B3").fill = paramFill;

        wsMain.getCell("C3").value = "Обычный наряд (%)";
        wsMain.getCell("C3").font = { bold: true };
        wsMain.getCell("D3").value = Number(state.rateNormal) || 0;
        wsMain.getCell("D3").numFmt = '0.0"%"';
        wsMain.getCell("D3").fill = paramFill;

        wsMain.getCell("E3").value = "Перетяжка (%)";
        wsMain.getCell("E3").font = { bold: true };
        wsMain.getCell("F3").value = Number(state.rateRestring) || 0;
        wsMain.getCell("F3").numFmt = '0.0"%"';
        wsMain.getCell("F3").fill = paramFill;

        const headers = [
          "Дата", "Обычные наряды", "Перетяжки", "Всего нарядов",
          "За день (%)", "Накоплено (%)", "Фото нарядов",
          "Комментарий", "Осталось до цели"
        ];
        const headerRow = wsMain.getRow(5);
        headerRow.height = 24;
        headers.forEach((h, idx) => {
          const cell = headerRow.getCell(idx + 1);
          cell.value = h;
          cell.fill = tableHeadFill;
          cell.font = whiteBoldFont;
          cell.alignment = { vertical: "middle", horizontal: "center", wrapText: true };
          cell.border = thinBorder;
        });

        let totalPhotos = 0;
        for (let i = 0; i < daysInMonth; i++) {
          const r = 6 + i;
          const rowItem = state.rows[i] || {};
          const parts = parseDateParts(rowItem.date, i + 1);
          const row = wsMain.getRow(r);

          const dateCell = row.getCell(1);
          dateCell.value = new Date(Date.UTC(parts.year, parts.monthIndex, parts.day));
          dateCell.numFmt = "d\\ mmmm";
          dateCell.alignment = { horizontal: "center" };

          const nVal = rowItem.normal === "" || rowItem.normal === null || rowItem.normal === undefined
            ? null
            : Number(rowItem.normal);
          const rVal = rowItem.restring === "" || rowItem.restring === null || rowItem.restring === undefined
            ? null
            : Number(rowItem.restring);

          if (nVal !== null && !Number.isNaN(nVal)) row.getCell(2).value = nVal;
          if (rVal !== null && !Number.isNaN(rVal)) row.getCell(3).value = rVal;

          row.getCell(4).value = { formula: `IF(COUNTA(B${r}:C${r})=0,"",SUM(B${r}:C${r}))` };
          row.getCell(5).value = { formula: `IF(D${r}="","",B${r}*$D$3+C${r}*$F$3)` };
          row.getCell(5).numFmt = '0.0"%"';

          row.getCell(6).value = { formula: `IF(COUNT(E$6:E${r})=0,"",SUM(E$6:E${r}))` };
          row.getCell(6).numFmt = '0.0"%"';

          const photoCnt = Array.isArray(rowItem.photos) ? rowItem.photos.length : 0;
          totalPhotos += photoCnt;
          if (photoCnt > 0) {
            row.getCell(7).value = `Фото: ${photoCnt} шт.`;
          }
          if (rowItem.comment) {
            row.getCell(8).value = String(rowItem.comment);
          }

          row.getCell(9).value = { formula: `IF(F${r}="","",$B$3-F${r})` };
          row.getCell(9).numFmt = '0.0"%"';

          for (let c = 1; c <= 9; c++) {
            row.getCell(c).border = thinBorder;
            if ((c >= 2 && c <= 6) || c === 9) {
              row.getCell(c).alignment = { horizontal: "center" };
            }
          }
        }

        const lastDataRow = 5 + daysInMonth;
        const totalRowNum = lastDataRow + 1;
        const totalRow = wsMain.getRow(totalRowNum);
        totalRow.height = 22;

        totalRow.getCell(1).value = "ИТОГО";
        totalRow.getCell(2).value = { formula: `SUM(B6:B${lastDataRow})` };
        totalRow.getCell(3).value = { formula: `SUM(C6:C${lastDataRow})` };
        totalRow.getCell(4).value = { formula: `SUM(D6:D${lastDataRow})` };
        totalRow.getCell(5).value = { formula: `SUM(E6:E${lastDataRow})` };
        totalRow.getCell(5).numFmt = '0.0"%"';
        totalRow.getCell(6).value = { formula: `MAX(F6:F${lastDataRow})` };
        totalRow.getCell(6).numFmt = '0.0"%"';
        totalRow.getCell(9).value = { formula: `IF(F${totalRowNum}="","",$B$3-F${totalRowNum})` };
        totalRow.getCell(9).numFmt = '0.0"%"';

        for (let c = 1; c <= 9; c++) {
          const cell = totalRow.getCell(c);
          cell.fill = headerDarkFill;
          cell.font = whiteBoldFont;
          cell.alignment = { horizontal: "center", vertical: "middle" };
        }

        wsMain.columns = [
          { width: 15 }, { width: 17 }, { width: 14 }, { width: 16 },
          { width: 14 }, { width: 16 }, { width: 20 }, { width: 28 }, { width: 18 }
        ];

        const wsSummary = workbook.addWorksheet("Сводка");
        wsSummary.mergeCells("A1:B1");
        const sumTitle = wsSummary.getCell("A1");
        sumTitle.value = `СВОДКА ЗА ${monthNameUpper} ${year}`;
        sumTitle.fill = headerDarkFill;
        sumTitle.font = { color: { argb: "FFFFFFFF" }, bold: true, size: 12 };
        sumTitle.alignment = { horizontal: "center", vertical: "middle" };
        wsSummary.getRow(1).height = 26;

        const qSheet = `'${mainSheetName.replaceAll("'", "''")}'`;
        const summaryItems = [
          { label: "Цель (%)", val: { formula: `=${qSheet}!B3` }, fmt: '0.0"%"' },
          { label: "Обычный наряд (%)", val: { formula: `=${qSheet}!D3` }, fmt: '0.0"%"' },
          { label: "Перетяжка (%)", val: { formula: `=${qSheet}!F3` }, fmt: '0.0"%"' },
          { label: "Дней в месяце", val: daysInMonth, fmt: "0" },
          { label: "Обычных нарядов", val: { formula: `=${qSheet}!B${totalRowNum}` }, fmt: "0" },
          { label: "Перетяжек", val: { formula: `=${qSheet}!C${totalRowNum}` }, fmt: "0" },
          { label: "Всего нарядов", val: { formula: `=${qSheet}!D${totalRowNum}` }, fmt: "0" },
          { label: "Набрано (%)", val: { formula: `=${qSheet}!F${totalRowNum}` }, fmt: '0.0"%"' },
          { label: "Осталось (%)", val: { formula: `=${qSheet}!I${totalRowNum}` }, fmt: '0.0"%"' },
          { label: "Оставшиеся дни", val: calc.remainingDays, fmt: "0" },
          { label: "Нужный темп (%/дн.)", val: Number(calc.requiredPace.toFixed(2)), fmt: '0.00"%"' },
          { label: "Текущий темп (%/раб.дн.)", val: Number(calc.currentPace.toFixed(2)), fmt: '0.00"%"' },
          { label: "Прикреплено фото (шт.)", val: totalPhotos, fmt: "0" }
        ];

        summaryItems.forEach((item, idx) => {
          const r = 3 + idx;
          const cLabel = wsSummary.getCell(`A${r}`);
          const cVal = wsSummary.getCell(`B${r}`);
          cLabel.value = item.label;
          cLabel.font = { bold: true };
          cLabel.border = thinBorder;

          cVal.value = item.val;
          cVal.numFmt = item.fmt;
          cVal.alignment = { horizontal: "center" };
          cVal.border = thinBorder;
        });

        wsSummary.columns = [{ width: 28 }, { width: 18 }];

        const buffer = await workbook.xlsx.writeBuffer();
        const blob = new Blob([buffer], {
          type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `uchet_naryadov_${currentYM}.xlsx`;
        a.click();
        URL.revokeObjectURL(url);
      } catch (err) {
        exportOfflineFallbackXLS(calc, monthNameUpper, year);
      } finally {
        btn.disabled = false;
        btn.textContent = prevText;
      }
    }

    document.getElementById("monthPicker").addEventListener("change", async (e) => {
      if (!e.target.value) return;
      await loadMonth(e.target.value);
      render();
    });

    document.getElementById("goalInput").addEventListener("change", async (e) => {
      state.goal = Number(e.target.value) || 0;
      await saveMonthMetaToDB(currentYM, state);
      updateSummaryAndTotals(computeAll());
    });

    document.getElementById("normalRateInput").addEventListener("change", async (e) => {
      state.rateNormal = Number(e.target.value) || 0;
      await saveMonthMetaToDB(currentYM, state);
      updateSummaryAndTotals(computeAll());
    });

    document.getElementById("restringRateInput").addEventListener("change", async (e) => {
      state.rateRestring = Number(e.target.value) || 0;
      await saveMonthMetaToDB(currentYM, state);
      updateSummaryAndTotals(computeAll());
    });

    setupAppManifestAndSW();
    (async () => {
      await loadMonth("2026-12");
      render();
    })();
  </script>
</body>
</html>
