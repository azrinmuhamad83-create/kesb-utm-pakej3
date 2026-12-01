"use strict";

// Rekod pemeriksaan dengan foto bukti. Disimpan dalam IndexedDB pada telefon sahaja (tidak ke GitHub, tidak dalam JSON ITP).
// Rujukan aktiviti = nombor ITP (cth. 3.2), sama seperti dalam Lampiran A.
(function () {
  const DB_NAME = "kesb-utm-pakej3-rekod";
  const STORE = "rekod";
  const MAKS_SISI = 1600;
  let dbPromise;
  let konteks = null; // { rujukan, trade, aktiviti, titik }
  let fotoBaharu = []; // Blob[]

  const $ = (id) => document.getElementById(id);

  function bukaDb() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        const req = indexedDB.open(DB_NAME, 1);
        req.onupgradeneeded = () => {
          const store = req.result.createObjectStore(STORE, { keyPath: "id", autoIncrement: true });
          store.createIndex("rujukan", "rujukan");
        };
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
    }
    return dbPromise;
  }

  async function tx(mode, fn) {
    const db = await bukaDb();
    return new Promise((resolve, reject) => {
      const t = db.transaction(STORE, mode);
      const result = fn(t.objectStore(STORE));
      t.oncomplete = () => resolve(result && result.result !== undefined ? result.result : undefined);
      t.onerror = () => reject(t.error);
    });
  }

  const semuaRekod = () => tx("readonly", (s) => s.getAll());
  const rekodUntuk = async (rujukan) => (await semuaRekod()).filter((r) => r.rujukan === rujukan);
  const simpanRekod = (r) => tx("readwrite", (s) => s.add(r));
  const padamRekod = (id) => tx("readwrite", (s) => s.delete(id));

  function kecilkan(file) {
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        const skala = Math.min(1, MAKS_SISI / Math.max(img.width, img.height));
        const canvas = document.createElement("canvas");
        canvas.width = Math.round(img.width * skala);
        canvas.height = Math.round(img.height * skala);
        canvas.getContext("2d").drawImage(img, 0, 0, canvas.width, canvas.height);
        URL.revokeObjectURL(url);
        canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error("Foto tidak dapat diproses."))), "image/jpeg", 0.82);
      };
      img.onerror = () => { URL.revokeObjectURL(url); reject(new Error("Fail bukan gambar yang sah.")); };
      img.src = url;
    });
  }

  function lokalMasa(d = new Date()) {
    const p = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}T${p(d.getHours())}:${p(d.getMinutes())}`;
  }

  function status(mesej, ralat) {
    const el = $("rekod-status");
    el.textContent = mesej || "";
    el.classList.toggle("status-error", Boolean(ralat));
  }

  function pratonton() {
    const grid = $("rekod-pratonton");
    grid.replaceChildren();
    fotoBaharu.forEach((blob, i) => {
      const box = document.createElement("div");
      box.className = "rekod-foto";
      const img = document.createElement("img");
      img.src = URL.createObjectURL(blob);
      img.alt = `Foto ${i + 1}`;
      img.onload = () => URL.revokeObjectURL(img.src);
      const del = document.createElement("button");
      del.type = "button";
      del.textContent = "×";
      del.setAttribute("aria-label", "Buang foto");
      del.addEventListener("click", () => { fotoBaharu.splice(i, 1); pratonton(); });
      box.append(img, del);
      grid.append(box);
    });
  }

  async function senaraiTerdahulu() {
    const kotak = $("rekod-senarai");
    kotak.replaceChildren();
    const rekod = (await rekodUntuk(konteks.rujukan)).sort((a, b) => (a.masa < b.masa ? 1 : -1));
    rekod.forEach((r) => {
      const item = document.createElement("div");
      item.className = "rekod-item";
      const baris = document.createElement("div");
      const hasil = document.createElement("strong");
      hasil.textContent = r.keputusan;
      if (r.keputusan === "Gagal") hasil.className = "gagal";
      baris.append(hasil, ` · ${r.masa.replace("T", " ")} · ${r.lokasi} · ${r.foto.length} foto`);
      item.append(baris);
      if (r.nota) item.append(Object.assign(document.createElement("div"), { textContent: r.nota }));
      const grid = document.createElement("div");
      grid.className = "rekod-foto-grid";
      r.foto.forEach((blob) => {
        const img = document.createElement("img");
        img.src = URL.createObjectURL(blob);
        img.alt = "Foto bukti";
        img.style.cssText = "width:64px;height:64px;object-fit:cover;border-radius:6px";
        img.onload = () => URL.revokeObjectURL(img.src);
        grid.append(img);
      });
      item.append(grid);
      const kongsi = document.createElement("button");
      kongsi.type = "button";
      kongsi.className = "button button-secondary";
      kongsi.textContent = "Kongsi / muat turun foto";
      kongsi.addEventListener("click", () => kongsiFoto(r));
      const buang = document.createElement("button");
      buang.type = "button";
      buang.className = "button button-link-danger";
      buang.textContent = "Padam rekod";
      buang.addEventListener("click", async () => {
        if (!window.confirm("Padam rekod ini bersama fotonya?")) return;
        await padamRekod(r.id);
        await senaraiTerdahulu();
        segarBadge();
      });
      item.append(kongsi, buang);
      kotak.append(item);
    });
  }

  async function kongsiFoto(r) {
    const fail = r.foto.map((b, i) => new File([b], `ITP-${r.rujukan}_${r.masa.slice(0, 10)}_${i + 1}.jpg`, { type: "image/jpeg" }));
    const teks = `ITP ${r.rujukan} – ${r.keputusan} – ${r.lokasi} – ${r.masa.replace("T", " ")}`;
    if (navigator.canShare && navigator.canShare({ files: fail })) {
      try { await navigator.share({ files: fail, title: teks, text: teks }); return; } catch (e) { if (e.name === "AbortError") return; }
    }
    fail.forEach((f) => {
      const a = document.createElement("a");
      a.href = URL.createObjectURL(f);
      a.download = f.name;
      document.body.append(a);
      a.click();
      a.remove();
    });
  }

  async function segarBadge() {
    const semua = await semuaRekod().catch(() => []);
    document.querySelectorAll("[data-rekod-ref]").forEach((el) => {
      const rekod = semua.filter((r) => r.rujukan === el.dataset.rekodRef).sort((a, b) => (a.masa < b.masa ? 1 : -1));
      el.textContent = rekod.length ? `${rekod.length} rekod · terkini: ${rekod[0].keputusan}` : "";
    });
  }
  window.segarBadgeRekod = segarBadge;

  window.bukaRekod = async function (data, t, a) {
    const trade = data.itp[t];
    const aktiviti = trade.aktiviti[a];
    konteks = { rujukan: `${t + 1}.${a + 1}`, trade: trade.trade, aktiviti: aktiviti.aktiviti, titik: aktiviti.titik || "R" };
    fotoBaharu = [];
    $("rekod-title").textContent = `Rekod pemeriksaan ${konteks.rujukan} (${konteks.titik})`;
    $("rekod-aktiviti").textContent = `${trade.trade}: ${aktiviti.aktiviti}`;
    $("rekod-masa").value = lokalMasa();
    $("rekod-lokasi").value = "";
    $("rekod-nota").value = "";
    $("rekod-keputusan").value = "Lulus";
    $("rekod-foto").value = "";
    status("");
    pratonton();
    try { await senaraiTerdahulu(); } catch (e) { status(`Storan telefon tidak dapat dibaca: ${e.message}`, true); }
    $("rekod-dialog").showModal();
  };

  document.addEventListener("DOMContentLoaded", () => {
    $("rekod-foto").addEventListener("change", async (e) => {
      status("Memproses foto…");
      try {
        for (const f of e.target.files) fotoBaharu.push(await kecilkan(f));
        status("");
      } catch (err) { status(err.message, true); }
      e.target.value = "";
      pratonton();
    });

    $("rekod-tutup").addEventListener("click", () => $("rekod-dialog").close());

    $("rekod-simpan").addEventListener("click", async () => {
      const masa = $("rekod-masa").value;
      const lokasi = $("rekod-lokasi").value.trim();
      const keputusan = $("rekod-keputusan").value;
      if (!masa || !lokasi) return status("Isi tarikh/masa dan lokasi.", true);
      if (keputusan !== "Gagal" && fotoBaharu.length === 0) return status("Sekurang-kurangnya satu foto bukti diperlukan sebelum Lulus.", true);
      try {
        await simpanRekod({
          rujukan: konteks.rujukan, trade: konteks.trade, aktiviti: konteks.aktiviti, titik: konteks.titik,
          masa, lokasi, keputusan, nota: $("rekod-nota").value.trim(), foto: fotoBaharu,
        });
        fotoBaharu = [];
        $("rekod-lokasi").value = "";
        $("rekod-nota").value = "";
        pratonton();
        status("Rekod disimpan pada telefon ini.", false);
        await senaraiTerdahulu();
        segarBadge();
      } catch (err) { status(`Rekod tidak dapat disimpan: ${err.message}`, true); }
    });

    $("rekod-eksport").addEventListener("click", async () => {
      const semua = await semuaRekod();
      const toDataUrl = (b) => new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(b); });
      const keluar = [];
      for (const r of semua) keluar.push({ ...r, id: undefined, foto: await Promise.all(r.foto.map(toDataUrl)) });
      const blob = new Blob([JSON.stringify(keluar, null, 2)], { type: "application/json" });
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = `rekod-pemeriksaan-${new Date().toISOString().slice(0, 10)}.json`;
      document.body.append(a);
      a.click();
      a.remove();
    });
  });
})();
