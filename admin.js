// admin.js — Modul Panel Administrator MUTQIN v2.0
const MutqinAdminModule = (() => {
  let state = {
    halaqah: {},
    infoHalaqah: {},
    guru: {},
    siswa: {}
  };

  async function loadAllAdminData() {
    const [halaqah, infoHalaqah, guru, siswa] = await Promise.all([
      readOnce("halaqah"),
      readOnce("info_halaqah"),
      readOnce("guru"),
      readOnce("siswa")
    ]);
    state.halaqah = halaqah || {};
    state.infoHalaqah = infoHalaqah || {};
    state.guru = guru || {};
    state.siswa = siswa || {};
  }

  function renderLayout(container) {
    container.innerHTML = `
      <div class="card">
        <div style="display:flex;flex-wrap:wrap;gap:8px;margin-bottom:16px;">
          <button type="button" class="btn btn-outline admin-tab active" data-tab="ringkasan">Ringkasan</button>
          <button type="button" class="btn btn-outline admin-tab" data-tab="halaqah">Halaqah &amp; Ruang</button>
          <button type="button" class="btn btn-outline admin-tab" data-tab="guru">Akun Guru</button>
          <button type="button" class="btn btn-outline admin-tab" data-tab="siswa">Data Siswa</button>
          <button type="button" class="btn btn-outline admin-tab" data-tab="keamanan">Keamanan &amp; Cadangan</button>
        </div>
        <div id="adminNotice" class="muted" style="margin-bottom:12px;"></div>
        <div id="adminTabContent"></div>
      </div>
    `;

    container.querySelectorAll(".admin-tab").forEach((btn) => {
      btn.addEventListener("click", () => {
        container.querySelectorAll(".admin-tab").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        renderActiveTab(btn.dataset.tab);
      });
    });
  }

  function setNotice(msg, isError = false) {
    const el = document.getElementById("adminNotice");
    if (!el) return;
    el.textContent = msg;
    el.style.color = isError ? "#b91c1c" : "#15803d";
  }

  function renderActiveTab(tab) {
    const mount = document.getElementById("adminTabContent");
    if (!mount) return;

    if (tab === "ringkasan") {
      const totalHalaqah = Object.keys(state.halaqah).length;
      const totalGuru = Object.keys(state.guru).length;
      const totalSiswa = Object.keys(state.siswa).length;
      mount.innerHTML = `
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(180px,1fr));gap:12px;">
          <div class="card" style="background:var(--bg-soft);margin:0;">
            <div class="muted">Kelompok Halaqah</div>
            <div style="font-size:24px;font-weight:700;color:var(--green-900);">${totalHalaqah}</div>
          </div>
          <div class="card" style="background:var(--bg-soft);margin:0;">
            <div class="muted">Guru Pembimbing</div>
            <div style="font-size:24px;font-weight:700;color:var(--green-900);">${totalGuru}</div>
          </div>
          <div class="card" style="background:var(--bg-soft);margin:0;">
            <div class="muted">Siswa / Santri</div>
            <div style="font-size:24px;font-weight:700;color:var(--green-900);">${totalSiswa}</div>
          </div>
        </div>
      `;
      return;
    }

    if (tab === "halaqah") {
      const rows = Object.entries(state.halaqah)
        .map(([id, item]) => {
          const info = state.infoHalaqah[id] || {};
          return `
            <tr>
              <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(item.nama || "")}</td>
              <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(info.nomor || "-")}</td>
              <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(info.ruang || "-")}</td>
              <td style="padding:8px;border-bottom:1px solid #e2e8f0;">
                <button type="button" class="btn btn-outline" data-del-halaqah="${escapeHtml(id)}">Hapus</button>
              </td>
            </tr>
          `;
        })
        .join("");

      mount.innerHTML = `
        <form id="formHalaqah" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;margin-bottom:16px;">
          <input type="text" id="hlqNama" placeholder="Nama Halaqah (misal: Al-Kautsar)" required />
          <input type="text" id="hlqNomor" placeholder="No. Kelompok (misal: 01)" />
          <input type="text" id="hlqRuang" placeholder="Ruang / Tempat" />
          <button type="submit" class="btn btn-primary">+ Tambah Halaqah</button>
        </form>
        <div style="overflow-x:auto;">
          <table style="width:100%;border-collapse:collapse;font-size:14px;">
            <thead>
              <tr style="background:var(--bg-soft);text-align:left;">
                <th style="padding:8px;">Nama Halaqah</th>
                <th style="padding:8px;">No. Kelompok</th>
                <th style="padding:8px;">Ruang</th>
                <th style="padding:8px;">Aksi</th>
              </tr>
            </thead>
            <tbody>${rows || `<tr><td colspan="4" class="muted" style="padding:12px;">Belum ada data halaqah.</td></tr>`}</tbody>
          </table>
        </div>
      `;

      document.getElementById("formHalaqah").addEventListener("submit", async (e) => {
        e.preventDefault();
        const nama = document.getElementById("hlqNama").value.trim();
        const nomor = document.getElementById("hlqNomor").value.trim();
        const ruang = document.getElementById("hlqRuang").value.trim();
        if (!nama) return;

        const id = await pushNode("halaqah", { nama, updatedAt: Date.now() });
        await updateNode(`info_halaqah/${id}`, { nomor, ruang });
        state.halaqah[id] = { id, nama };
        state.infoHalaqah[id] = { nomor, ruang };
        setNotice(`Halaqah "${nama}" berhasil disimpan.`);
        renderActiveTab("halaqah");
      });

      mount.querySelectorAll("[data-del-halaqah]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          const id = btn.dataset.delHalaqah;
          await removeNode(`halaqah/${id}`);
          await removeNode(`info_halaqah/${id}`);
          delete state.halaqah[id];
          delete state.infoHalaqah[id];
          setNotice("Halaqah dihapus.");
          renderActiveTab("halaqah");
        });
      });
      return;
    }

    if (tab === "guru") {
      const halaqahOptions = Object.values(state.halaqah)
        .map((h) => `<option value="${escapeHtml(h.nama)}">${escapeHtml(h.nama)}</option>`)
        .join("");

      const rows = Object.entries(state.guru)
        .map(([id, g]) => `
          <tr>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(g.nama || "")}</td>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(g.username || "")}</td>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(g.halaqah || "-")}</td>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">
              <button type="button" class="btn btn-outline" data-del-guru="${escapeHtml(id)}">Hapus</button>
            </td>
          </tr>
        `)
        .join("");

      mount.innerHTML = `
        <form id="formGuru" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:10px;margin-bottom:16px;">
          <input type="text" id="guruNama" placeholder="Nama Guru Pembimbing" required />
          <input type="text" id="guruUser" placeholder="Username Login" required />
          <input type="password" id="guruPass" placeholder="Password Awal" required />
          <select id="guruHlq">
            <option value="">-- Pilih Halaqah --</option>
            ${halaqahOptions}
          </select>
          <button type="submit" class="btn btn-primary">+ Simpan Guru</button>
        </form>
        <div style="overflow-x:auto;">
          <table style="width:100%;border-collapse:collapse;font-size:14px;">
            <thead>
              <tr style="background:var(--bg-soft);text-align:left;">
                <th style="padding:8px;">Nama Guru</th>
                <th style="padding:8px;">Username</th>
                <th style="padding:8px;">Halaqah</th>
                <th style="padding:8px;">Aksi</th>
              </tr>
            </thead>
            <tbody>${rows || `<tr><td colspan="4" class="muted" style="padding:12px;">Belum ada akun guru.</td></tr>`}</tbody>
          </table>
        </div>
      `;

      document.getElementById("formGuru").addEventListener("submit", async (e) => {
        e.preventDefault();
        const nama = document.getElementById("guruNama").value.trim();
        const username = document.getElementById("guruUser").value.trim();
        const password = document.getElementById("guruPass").value.trim();
        const halaqah = document.getElementById("guruHlq").value;

        const id = await pushNode("guru", { nama, username, halaqah, updatedAt: Date.now() });
        await MutqinAuthModule.saveUserSecret("guru", id, password, { nama, username });
        state.guru[id] = { id, nama, username, halaqah };
        setNotice(`Akun guru "${nama}" tersimpan.`);
        renderActiveTab("guru");
      });

      mount.querySelectorAll("[data-del-guru]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          const id = btn.dataset.delGuru;
          await removeNode(`guru/${id}`);
          await removeNode(`auth_secrets/guru/${id}`);
          delete state.guru[id];
          setNotice("Akun guru dihapus.");
          renderActiveTab("guru");
        });
      });
      return;
    }

    if (tab === "siswa") {
      const halaqahOptions = Object.values(state.halaqah)
        .map((h) => `<option value="${escapeHtml(h.nama)}">${escapeHtml(h.nama)}</option>`)
        .join("");

      const rows = Object.entries(state.siswa)
        .map(([id, s]) => `
          <tr>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(s.nis || "-")}</td>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(s.nama || "")}</td>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(s.kelas || "-")}</td>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">${escapeHtml(s.halaqah || "-")}</td>
            <td style="padding:8px;border-bottom:1px solid #e2e8f0;">
              <button type="button" class="btn btn-outline" data-del-siswa="${escapeHtml(id)}">Hapus</button>
            </td>
          </tr>
        `)
        .join("");

      mount.innerHTML = `
        <form id="formSiswa" style="display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:10px;margin-bottom:16px;">
          <input type="text" id="siswaNis" placeholder="NIS" required />
          <input type="text" id="siswaNama" placeholder="Nama Siswa" required />
          <input type="text" id="siswaKelas" placeholder="Kelas (misal: 4A)" />
          <select id="siswaHlq">
            <option value="">-- Halaqah --</option>
            ${halaqahOptions}
          </select>
          <input type="text" id="siswaPin" placeholder="PIN Siswa/Ortu" required />
          <button type="submit" class="btn btn-primary">+ Tambah Siswa</button>
        </form>
        <div style="overflow-x:auto;">
          <table style="width:100%;border-collapse:collapse;font-size:14px;">
            <thead>
              <tr style="background:var(--bg-soft);text-align:left;">
                <th style="padding:8px;">NIS</th>
                <th style="padding:8px;">Nama Siswa</th>
                <th style="padding:8px;">Kelas</th>
                <th style="padding:8px;">Halaqah</th>
                <th style="padding:8px;">Aksi</th>
              </tr>
            </thead>
            <tbody>${rows || `<tr><td colspan="5" class="muted" style="padding:12px;">Belum ada data siswa.</td></tr>`}</tbody>
          </table>
        </div>
      `;

      document.getElementById("formSiswa").addEventListener("submit", async (e) => {
        e.preventDefault();
        const nis = document.getElementById("siswaNis").value.trim();
        const nama = document.getElementById("siswaNama").value.trim();
        const kelas = document.getElementById("siswaKelas").value.trim();
        const halaqah = document.getElementById("siswaHlq").value;
        const pin = document.getElementById("siswaPin").value.trim();

        const id = await pushNode("siswa", { nis, nama, kelas, halaqah, updatedAt: Date.now() });
        await MutqinAuthModule.saveUserSecret("siswa", id, pin, { santriId: id, nis, nama });
        state.siswa[id] = { id, nis, nama, kelas, halaqah };
        setNotice(`Siswa "${nama}" tersimpan.`);
        renderActiveTab("siswa");
      });

      mount.querySelectorAll("[data-del-siswa]").forEach((btn) => {
        btn.addEventListener("click", async () => {
          const id = btn.dataset.delSiswa;
          await removeNode(`siswa/${id}`);
          await removeNode(`auth_secrets/siswa/${id}`);
          delete state.siswa[id];
          setNotice("Data siswa dihapus.");
          renderActiveTab("siswa");
        });
      });
      return;
    }

    if (tab === "keamanan") {
      mount.innerHTML = `
        <div style="display:grid;grid-template-columns:repeat(auto-fit,minmax(260px,1fr));gap:16px;">
          <div class="card" style="margin:0;">
            <h3 style="color:var(--green-900);font-size:16px;margin-bottom:10px;">Ubah Kata Sandi Admin</h3>
            <form id="formAdminPass">
              <div class="form-group">
                <label for="newAdminPass">Kata Sandi Baru</label>
                <input type="password" id="newAdminPass" minlength="6" required />
              </div>
              <button type="submit" class="btn btn-primary">Simpan Sandi Admin</button>
            </form>
          </div>
          <div class="card" style="margin:0;">
            <h3 style="color:var(--green-900);font-size:16px;margin-bottom:10px;">Ekspor Cadangan JSON</h3>
            <p class="muted" style="margin-bottom:12px;">Unduh salinan data <code>mutqin_v2</code> (tanpa kredensial rahasia) sebagai arsip aman.</p>
            <button type="button" id="btnExportJson" class="btn btn-outline">Unduh Cadangan (.json)</button>
          </div>
        </div>
      `;

      document.getElementById("formAdminPass").addEventListener("submit", async (e) => {
        e.preventDefault();
        const pass = document.getElementById("newAdminPass").value.trim();
        await MutqinAuthModule.saveUserSecret("admin", "admin", pass, { username: "admin" });
        document.getElementById("newAdminPass").value = "";
        setNotice("Kata sandi administrator berhasil diperbarui.");
      });

      document.getElementById("btnExportJson").addEventListener("click", () => {
        const backup = {
          exportedAt: new Date().toISOString(),
          halaqah: state.halaqah,
          info_halaqah: state.infoHalaqah,
          guru: state.guru,
          siswa: state.siswa
        };
        const blob = new Blob([JSON.stringify(backup, null, 2)], { type: "application/json" });
        const url = URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        a.download = `mutqin-v2-backup-${Date.now()}.json`;
        a.click();
        URL.revokeObjectURL(url);
        setNotice("File cadangan JSON berhasil diunduh.");
      });
    }
  }

  async function mount(container) {
    renderLayout(container);
    setNotice("Memuat data administrator...");
    await loadAllAdminData();
    setNotice("Data siap.");
    renderActiveTab("ringkasan");
  }

  return { mount };
})();
