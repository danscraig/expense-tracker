(() => {
  "use strict";

  const sb = window.supabase.createClient(SUPABASE_URL, SUPABASE_ANON_KEY);

  const LEGACY_STORAGE_KEY = "expenseTrackerData_v1";
  const LAST_TRACK_KEY = "expenseTrackerLastTrack_v1";

  const PRESET_CATEGORIES = [
    "Acessórios", "Apostas", "Cabeleireiro", "Comida", "Gasolina", "Geral",
    "Ginásio", "Investimentos", "IRS", "Lazer", "Ordenado", "Prendas",
    "Produtos de Beleza", "Restaurantes", "Roupa", "Saídas à Noite", "Saúde",
    "Shein", "Subscrições", "Supermercado", "Tecnologia", "Transportes",
    "Unhas", "Viagens"
  ];

  const state = {
    session: null,
    tracks: [],
    currentTrackId: null,
    data: [],
    editId: null,
    sort: { key: "date", dir: "desc" },
    search: "",
    categoryFilterValue: "",
    typeFilterValue: "",
    sourceFilterValue: "",
    pendingDelete: null,
    pendingTrackDelete: null,
    tab: "home",
    homeRange: "month",
    homeMonth: "",
    txRange: "all",
    txMonth: "",
  };

  // ---------- helpers ----------

  function normalize(s) {
    return (s || "").toString().normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
  }

  // Amounts can be typed with a comma or a dot: "12,5", "12.5", "1.234,56" and "1,234.56"
  // all work (the last separator is the decimal one). Returns NaN when it is not a number.
  function parseAmount(raw) {
    let s = String(raw == null ? "" : raw).trim().replace(/[\s\u00a0\u20ac]/g, "");
    if (!s) return NaN;
    const lastComma = s.lastIndexOf(","), lastDot = s.lastIndexOf(".");
    if (lastComma > -1 && lastDot > -1) {
      const dec = lastComma > lastDot ? "," : ".";
      const thousands = dec === "," ? "." : ",";
      s = s.split(thousands).join("").replace(dec, ".");
    } else if (lastComma > -1) {
      s = s.replace(/,/g, (m, i) => (i === lastComma ? "." : ""));
    } else if (lastDot > -1) {
      s = s.replace(/\./g, (m, i) => (i === lastDot ? "." : ""));
    }
    return /^(\d+\.?\d*|\.\d+)$/.test(s) ? parseFloat(s) : NaN;
  }

  // Keep only digits, commas and dots while typing (the phone keyboard may offer more).
  function limitToNumberChars(id) {
    const el = document.getElementById(id);
    el.addEventListener("input", () => {
      const clean = el.value.replace(/[^\d.,]/g, "");
      if (clean !== el.value) el.value = clean;
    });
  }

  function fmtMoney(n) {
    const v = Number(n) || 0;
    const sign = v < 0 ? "-" : "";
    return sign + "€" + Math.abs(v).toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  }

  function toast(msg, opts = {}) {
    const el = document.getElementById("toast");
    const msgEl = document.getElementById("toastMessage");
    const actionEl = document.getElementById("toastAction");

    msgEl.textContent = msg;
    if (opts.actionLabel && opts.onAction) {
      actionEl.textContent = opts.actionLabel;
      actionEl.classList.remove("hidden");
      actionEl.onclick = () => {
        opts.onAction();
        el.classList.add("hidden");
        clearTimeout(toast._t);
      };
    } else {
      actionEl.classList.add("hidden");
      actionEl.onclick = null;
    }

    el.classList.remove("hidden");
    clearTimeout(toast._t);
    toast._t = setTimeout(() => el.classList.add("hidden"), opts.duration || 3000);
  }

  function todayISO() {
    const d = new Date();
    return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0") + "-" + String(d.getDate()).padStart(2, "0");
  }

  function typeFromRaw(raw) {
    const n = normalize(raw);
    if (n === "rendimento" || n === "income") return "income";
    if (n === "investimento" || n === "investment") return "investment";
    return "expense";
  }

  function slugify(s) {
    return (s || "export").toString().toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/(^-|-$)/g, "") || "export";
  }

  // Excel serial date (or JS Date from SheetJS cellDates) -> "YYYY-MM-DD"
  function excelValueToISO(val) {
    if (val instanceof Date) {
      return val.getUTCFullYear() + "-" + String(val.getUTCMonth() + 1).padStart(2, "0") + "-" + String(val.getUTCDate()).padStart(2, "0");
    }
    if (typeof val === "number") {
      const ms = Date.UTC(1899, 11, 30) + val * 86400000;
      const d = new Date(ms);
      return d.getUTCFullYear() + "-" + String(d.getUTCMonth() + 1).padStart(2, "0") + "-" + String(d.getUTCDate()).padStart(2, "0");
    }
    if (typeof val === "string") {
      const parsed = new Date(val);
      if (!isNaN(parsed)) {
        return parsed.getFullYear() + "-" + String(parsed.getMonth() + 1).padStart(2, "0") + "-" + String(parsed.getDate()).padStart(2, "0");
      }
    }
    return null;
  }

  function escapeHtml(s) {
    return (s || "").toString().replace(/[&<>"']/g, (c) => ({
      "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
    }[c]));
  }

  function fromDbRow(row) {
    return {
      id: row.id,
      amount: Number(row.amount),
      category: row.category,
      date: row.date,
      note: row.note || "",
      type: row.type,
      subcategory: row.subcategory || "",
      recurring: !!row.recurring_id,
    };
  }

  // ---------- track main category / subcategories ----------
  // A non-General track with a main category has ONE category (the main one) for all its
  // transactions, which is also what reaches General when it is closed. Inside the track
  // the user splits it further with subcategories, which never leave the track.

  const NO_SUB = "(no subcategory)";

  function trackUsesSubs() {
    const t = state.tracks.find((x) => x.id === state.currentTrackId);
    return !!t && !t.is_general && !!t.main_category;
  }

  // The category shown in the table, filters and charts of the current track.
  function displayCategory(e) {
    return trackUsesSubs() ? (e.subcategory || NO_SUB) : e.category;
  }

  // Registers subcategory names that came from an import / restore in the track's own list.
  async function addMissingSubcategories(track, names) {
    const have = new Set((track.subcategories || []).map(normalize));
    const added = [];
    names.forEach((n) => {
      if (n && !have.has(normalize(n))) { have.add(normalize(n)); added.push(n); }
    });
    if (added.length) await saveTrackFields(track, { subcategories: [...(track.subcategories || []), ...added] });
  }

  async function saveTrackFields(track, fields) {
    const { data, error } = await sb.from("tracks").update(fields).eq("id", track.id).select().single();
    if (error) throw error;
    Object.assign(track, data);
  }

  // ---------- category dropdowns ----------

  function refreshDatalists() {
    const cats = new Set(PRESET_CATEGORIES);
    state.data.forEach((e) => {
      if (e.category) cats.add(e.category);
    });
    const sortedCats = [...cats].sort();

    const categorySelectEl = document.getElementById("category");
    const currentCategoryValue = categorySelectEl.value;
    categorySelectEl.innerHTML =
      `<option value="" disabled${currentCategoryValue ? "" : " selected"}>Select a category</option>` +
      sortedCats.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("") +
      `<option value="__new__">+ Add new category…</option>`;
    if (sortedCats.includes(currentCategoryValue)) categorySelectEl.value = currentCategoryValue;

    // In a track with a main category the filters list its subcategories instead.
    let filterCats = sortedCats;
    if (trackUsesSubs()) {
      const subs = new Set(currentTrack().subcategories || []);
      state.data.forEach((e) => subs.add(e.subcategory || NO_SUB));
      filterCats = [...subs].sort();
    }
    if (!filterCats.includes(state.categoryFilterValue)) state.categoryFilterValue = "";

    const categoryFilterEl = document.getElementById("categoryFilter");
    categoryFilterEl.innerHTML =
      `<option value="">All Categories</option>` +
      filterCats.map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("");
    categoryFilterEl.value = state.categoryFilterValue;

    // The Dashboard's category filter shows the same options and shares the
    // same setting as the one above the transactions table.
    const dashCategoryEl = document.getElementById("dashCategoryFilter");
    dashCategoryEl.innerHTML = categoryFilterEl.innerHTML;
    dashCategoryEl.value = categoryFilterEl.value;
    // ...and so does the Home one.
    const homeCategoryEl = document.getElementById("homeCategoryFilter");
    homeCategoryEl.innerHTML = categoryFilterEl.innerHTML;
    homeCategoryEl.value = categoryFilterEl.value;

    refreshYearFilter();
    refreshMonthPickers();
  }

  // ---------- auth ----------

  const authScreen = document.getElementById("authScreen");
  const appContent = document.getElementById("appContent");
  const authForm = document.getElementById("authForm");
  const authEmail = document.getElementById("authEmail");
  const authPassword = document.getElementById("authPassword");
  const authError = document.getElementById("authError");
  const authSubmitBtn = document.getElementById("authSubmitBtn");
  const authToggleBtn = document.getElementById("authToggleBtn");
  const authToggleText = document.getElementById("authToggleText");
  const authTitle = document.getElementById("authTitle");
  const logoutBtn = document.getElementById("logoutBtn");

  let authMode = "signin";

  function updateAuthUI() {
    if (authMode === "signin") {
      authTitle.textContent = "Sign In";
      authSubmitBtn.textContent = "Sign In";
      authToggleText.textContent = "Don't have an account?";
      authToggleBtn.textContent = "Sign Up";
    } else {
      authTitle.textContent = "Sign Up";
      authSubmitBtn.textContent = "Sign Up";
      authToggleText.textContent = "Already have an account?";
      authToggleBtn.textContent = "Sign In";
    }
    authError.classList.add("hidden");
  }

  authToggleBtn.addEventListener("click", () => {
    authMode = authMode === "signin" ? "signup" : "signin";
    updateAuthUI();
  });

  authForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    authError.classList.add("hidden");
    authSubmitBtn.disabled = true;
    const email = authEmail.value.trim();
    const password = authPassword.value;
    try {
      const { error } = authMode === "signin"
        ? await sb.auth.signInWithPassword({ email, password })
        : await sb.auth.signUp({ email, password });
      if (error) throw error;
    } catch (err) {
      authError.textContent = err.message || "Something went wrong.";
      authError.classList.remove("hidden");
    } finally {
      authSubmitBtn.disabled = false;
    }
  });

  logoutBtn.addEventListener("click", async () => {
    await sb.auth.signOut();
  });

  let initialized = false;

  sb.auth.onAuthStateChange((_event, session) => {
    state.session = session;
    if (session) {
      authScreen.classList.add("hidden");
      appContent.classList.remove("hidden");
      logoutBtn.classList.remove("hidden");
      document.getElementById("settingsEmail").textContent = session.user && session.user.email ? "Signed in as " + session.user.email : "";
      initAfterLogin();
    } else {
      initialized = false;
      authScreen.classList.remove("hidden");
      appContent.classList.add("hidden");
      logoutBtn.classList.add("hidden");
      authForm.reset();
    }
  });

  async function initAfterLogin() {
    if (initialized) return;
    initialized = true;
    try {
      state.tracks = await loadTracks();
      const generalTrack = state.tracks.find((t) => t.is_general);
      const lastId = localStorage.getItem(LAST_TRACK_KEY);
      state.currentTrackId = (lastId && state.tracks.some((t) => t.id === lastId)) ? lastId : generalTrack.id;
      await maybeMigrateLegacyData(generalTrack.id);
      await refreshCurrentTrackData();
      applyDefaultRange();
      renderTrackSelect();
      renderAll();
      refreshBackupBanner();
      await applyRecurring();
    } catch (err) {
      toast("Could not load your data: " + err.message);
    }
  }

  // ---------- tracks ----------

  async function loadTracks() {
    const { data, error } = await sb.from("tracks").select("*").order("is_general", { ascending: false }).order("name");
    if (error) throw error;
    let tracks = data || [];
    if (!tracks.some((t) => t.is_general)) {
      const { data: created, error: createErr } = await sb.from("tracks")
        .insert({ name: "General", is_general: true, status: "open", user_id: state.session.user.id })
        .select().single();
      if (createErr) throw createErr;
      tracks = [created, ...tracks];
    }
    return tracks;
  }

  async function refreshCurrentTrackData() {
    const requestedTrackId = state.currentTrackId;
    const { data, error } = await sb.from("expenses").select("*").eq("track_id", requestedTrackId).order("date", { ascending: false });
    if (error) throw error;
    // Ignore stale responses: if the user switched tracks again while this
    // request was in flight, a slower earlier response must not clobber data
    // that already belongs to the now-current track.
    if (state.currentTrackId !== requestedTrackId) return;
    state.data = (data || []).map(fromDbRow);
  }

  function currentTrack() {
    return state.tracks.find((t) => t.id === state.currentTrackId);
  }

  // General defaults to "This month"; every other track to "All time".
  function defaultRange() {
    const t = currentTrack();
    return t && !t.is_general ? "all" : "month";
  }
  function applyDefaultRange() {
    const r = defaultRange();
    state.homeRange = r;
    document.getElementById("homeRangeSelect").value = r;
    rangeSelect.value = r;
    customRange.classList.add("hidden");
    state.txRange = "all";
    document.getElementById("txRangeSelect").value = "all";
    document.getElementById("txMonthSelect").classList.add("hidden");
    document.getElementById("homeMonthSelect").classList.toggle("hidden", r !== "pick");
  }

  function isCurrentTrackClosed() {
    const t = currentTrack();
    return !!t && t.status === "closed";
  }

  const trackSelect = document.getElementById("trackSelect");
  const closeTrackBtn = document.getElementById("closeTrackBtn");
  const reopenTrackBtn = document.getElementById("reopenTrackBtn");
  const deleteTrackBtn = document.getElementById("deleteTrackBtn");

  function renderTrackSelect() {
    trackSelect.innerHTML = state.tracks
      .map((t) => `<option value="${t.id}">${escapeHtml(t.name)}${t.status === "closed" ? " (closed)" : ""}</option>`)
      .join("") + `<option value="__new__">+ New Track…</option>`;
    trackSelect.value = state.currentTrackId;
    updateTrackControls();
  }

  const trackMainLabel = document.getElementById("trackMainLabel");
  const trackCatsBtn = document.getElementById("trackCatsBtn");

  // Add Expense form: in a track with a main category the category is fixed and a
  // subcategory dropdown (the track's own list) takes its place.
  function updateFormForTrack() {
    const uses = trackUsesSubs();
    document.getElementById("categoryRow").classList.toggle("hidden", uses);
    document.getElementById("category").required = !uses;
    document.getElementById("subcategoryRow").classList.toggle("hidden", !uses);
    if (!uses) return;
    const track = currentTrack();
    document.getElementById("subcategoryLabel").textContent = `Subcategory · ${track.main_category}`;
    const sel = document.getElementById("subcategory");
    const current = sel.value;
    const subs = [...(track.subcategories || [])].sort();
    sel.innerHTML = `<option value="">No subcategory</option>` +
      subs.map((s) => `<option value="${escapeHtml(s)}">${escapeHtml(s)}</option>`).join("");
    sel.value = subs.includes(current) ? current : "";
  }

  function updateTrackControls() {
    const track = currentTrack();
    const isClosed = !!track && track.status === "closed";
    const uses = trackUsesSubs();
    trackMainLabel.textContent = uses ? `Main category: ${track.main_category}` : "";
    trackMainLabel.classList.toggle("hidden", !uses);
    trackCatsBtn.textContent = uses ? "Subcategories" : "Set main category";
    trackCatsBtn.classList.toggle("hidden", !track || track.is_general);
    updateFormForTrack();
    closeTrackBtn.classList.toggle("hidden", !track || track.is_general || isClosed);
    reopenTrackBtn.classList.toggle("hidden", !track || track.is_general || !isClosed);
    deleteTrackBtn.classList.toggle("hidden", !track || track.is_general);
    document.body.classList.toggle("track-closed", isClosed);
  }

  trackSelect.addEventListener("change", async () => {
    if (trackSelect.value === "__new__") {
      trackSelect.value = state.currentTrackId;
      openNewTrackModal();
      return;
    }
    await switchTrack(trackSelect.value);
  });

  // ---- new track (name + main category) ----

  const newTrackModal = document.getElementById("newTrackModal");
  const newTrackForm = document.getElementById("newTrackForm");
  const newTrackName = document.getElementById("newTrackName");
  const newTrackCategory = document.getElementById("newTrackCategory");

  function fillMainCategorySelect(select, selected) {
    const cats = new Set(PRESET_CATEGORIES);
    state.tracks.forEach((t) => { if (t.main_category) cats.add(t.main_category); });
    if (selected) cats.add(selected);
    select.innerHTML = `<option value="" disabled>Select a category</option>` +
      [...cats].sort().map((c) => `<option value="${escapeHtml(c)}">${escapeHtml(c)}</option>`).join("") +
      `<option value="__new__">+ Add new category…</option>`;
    select.value = selected || "";
    select.dataset.last = select.value;
  }

  function wireNewCategoryOption(select) {
    select.addEventListener("change", () => {
      if (select.value === "__new__") {
        const name = (prompt("New category name:") || "").trim();
        if (!name) { select.value = select.dataset.last || ""; return; }
        fillMainCategorySelect(select, name);
      }
      select.dataset.last = select.value;
    });
  }
  wireNewCategoryOption(newTrackCategory);

  function openNewTrackModal() {
    newTrackForm.reset();
    fillMainCategorySelect(newTrackCategory, "");
    newTrackModal.classList.remove("hidden");
    newTrackName.focus();
  }

  document.getElementById("newTrackCloseBtn").addEventListener("click", () => newTrackModal.classList.add("hidden"));

  newTrackForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const name = newTrackName.value.trim();
    const main = newTrackCategory.value;
    if (!name || !main || main === "__new__") { toast("Please fill in the name and the main category."); return; }
    const btn = document.getElementById("newTrackCreateBtn");
    btn.disabled = true;
    try {
      const { data, error } = await sb.from("tracks")
        .insert({ name, is_general: false, status: "open", user_id: state.session.user.id, main_category: main, subcategories: [] })
        .select().single();
      if (error) throw error;
      state.tracks.push(data);
      newTrackModal.classList.add("hidden");
      await switchTrack(data.id);
      renderTrackSelect();
      toast(`Track "${name}" created.`);
    } catch (err) {
      toast("Could not create track: " + err.message);
    } finally {
      btn.disabled = false;
    }
  });

  // ---- subcategories of the current track (add / delete) ----

  const trackCatsModal = document.getElementById("trackCatsModal");
  const trackCatsBody = document.getElementById("trackCatsBody");

  function renderTrackCats() {
    const track = currentTrack();
    if (!track || track.is_general) return;
    const closed = track.status === "closed";
    document.getElementById("trackCatsTitle").textContent = track.main_category ? "Subcategories" : "Main category";

    if (!track.main_category) {
      trackCatsBody.innerHTML = closed
        ? `<p class="sub-hint">Reopen this track to set its main category.</p>`
        : `<p class="sub-hint">Choose the main category. Existing categories become subcategories.</p>
           <div class="field-row"><select id="setMainSelect"></select></div>
           <div class="modal-actions"><button type="button" class="btn btn-primary" id="setMainBtn">Set main category</button></div>`;
      if (!closed) {
        const sel = document.getElementById("setMainSelect");
        fillMainCategorySelect(sel, "");
        wireNewCategoryOption(sel);
      }
      return;
    }

    const counts = {};
    state.data.forEach((e) => { if (e.subcategory) counts[e.subcategory] = (counts[e.subcategory] || 0) + 1; });
    const subs = [...(track.subcategories || [])].sort();
    trackCatsBody.innerHTML =
      `<p class="sub-hint">Main category: <strong>${escapeHtml(track.main_category)}</strong>${closed ? " · read-only" : ""}</p>` +
      (subs.length
        ? `<ul class="recurring-list">${subs.map((s) => `<li class="recurring-item">
            <span class="recurring-main"><span>${escapeHtml(s)}</span><span class="recurring-sub">${counts[s] || 0} transaction${(counts[s] || 0) === 1 ? "" : "s"}</span></span>
            ${closed ? "" : `<span class="recurring-actions"><button type="button" class="btn btn-danger" data-del-sub="${escapeHtml(s)}">Delete</button></span>`}
          </li>`).join("")}</ul>`
        : `<p class="empty-note">No subcategories yet.</p>`) +
      (closed ? "" : `<form class="sub-add-form" id="subAddForm"><input type="text" id="subAddInput" placeholder="New subcategory" required><button type="submit" class="btn btn-primary">Add</button></form>`);
  }

  trackCatsBtn.addEventListener("click", () => {
    renderTrackCats();
    trackCatsModal.classList.remove("hidden");
  });
  document.getElementById("trackCatsCloseBtn").addEventListener("click", () => trackCatsModal.classList.add("hidden"));

  trackCatsBody.addEventListener("submit", async (e) => {
    if (e.target.id !== "subAddForm") return;
    e.preventDefault();
    const track = currentTrack();
    if (!track || track.status === "closed") return;
    const input = document.getElementById("subAddInput");
    const name = input.value.trim();
    if (!name) return;
    const subs = track.subcategories || [];
    if (subs.some((s) => normalize(s) === normalize(name))) { toast(`"${name}" already exists.`); return; }
    try {
      await saveTrackFields(track, { subcategories: [...subs, name] });
      renderTrackCats();
      updateFormForTrack();
      refreshDatalists();
    } catch (err) {
      toast("Could not add subcategory: " + err.message);
    }
  });

  trackCatsBody.addEventListener("click", async (e) => {
    const track = currentTrack();
    if (!track || track.is_general || track.status === "closed") return;

    const delBtn = e.target.closest("[data-del-sub]");
    if (delBtn) {
      const name = delBtn.dataset.delSub;
      const n = state.data.filter((x) => x.subcategory === name).length;
      if (!confirm(`Delete subcategory "${name}"?` + (n ? ` Its ${n} transaction${n === 1 ? "" : "s"} will stay in the track with no subcategory.` : ""))) return;
      try {
        if (n) {
          const { error } = await sb.from("expenses").update({ subcategory: null }).eq("track_id", track.id).eq("subcategory", name);
          if (error) throw error;
        }
        await saveTrackFields(track, { subcategories: (track.subcategories || []).filter((s) => s !== name) });
        await refreshCurrentTrackData();
        renderAll();
        updateFormForTrack();
        renderTrackCats();
        toast(`Subcategory "${name}" deleted.`);
      } catch (err) {
        toast("Could not delete subcategory: " + err.message);
      }
      return;
    }

    if (e.target.id === "setMainBtn") {
      const main = document.getElementById("setMainSelect").value;
      if (!main || main === "__new__") { toast("Pick a main category first."); return; }
      try {
        // Every current category of the track becomes a subcategory; all its
        // transactions then carry the main category.
        const idsByCat = {};
        state.data.forEach((x) => { if (x.category && x.category !== main) (idsByCat[x.category] = idsByCat[x.category] || []).push(x.id); });
        for (const [cat, ids] of Object.entries(idsByCat)) {
          for (let i = 0; i < ids.length; i += 100) {
            const { error } = await sb.from("expenses").update({ subcategory: cat, category: main }).in("id", ids.slice(i, i + 100));
            if (error) throw error;
          }
        }
        const subs = [...new Set([...(track.subcategories || []), ...Object.keys(idsByCat)])];
        await saveTrackFields(track, { main_category: main, subcategories: subs });
        await refreshCurrentTrackData();
        renderAll();
        updateTrackControls();
        renderTrackCats();
        toast(`Main category set to "${main}".`);
      } catch (err) {
        toast("Could not set main category: " + err.message);
      }
    }
  });

  async function switchTrack(id) {
    if (state.editId) exitEditMode();
    state.currentTrackId = id;
    state.categoryFilterValue = "";
    localStorage.setItem(LAST_TRACK_KEY, id);
    applyDefaultRange();
    try {
      await refreshCurrentTrackData();
    } catch (err) {
      toast("Could not load track data: " + err.message);
    }
    updateTrackControls();
    renderAll();
  }

  closeTrackBtn.addEventListener("click", async () => {
    const track = currentTrack();
    if (!track || track.is_general) return;
    if (!confirm(`Close "${track.name}"? Its transactions will be copied to General (reopening removes them again).`)) return;
    try {
      const { data, error } = await sb.rpc("close_track", { p_track_id: track.id });
      if (error) throw error;
      Object.assign(track, data);
      renderTrackSelect();
      toast(`"${track.name}" closed.`);
    } catch (err) {
      toast("Could not close track: " + err.message);
    }
  });

  reopenTrackBtn.addEventListener("click", async () => {
    const track = currentTrack();
    if (!track || track.is_general) return;
    try {
      const { data, error } = await sb.rpc("reopen_track", { p_track_id: track.id });
      if (error) throw error;
      Object.assign(track, data);
      renderTrackSelect();
      toast(`"${track.name}" reopened.`);
    } catch (err) {
      toast("Could not reopen track: " + err.message);
    }
  });

  deleteTrackBtn.addEventListener("click", () => {
    const track = currentTrack();
    if (!track || track.is_general) return;
    if (!confirm(`Delete "${track.name}" for good? This removes the track and all its transactions. You'll have 10 seconds to undo.`)) return;

    const generalTrack = state.tracks.find((t) => t.is_general);
    const trackIndex = state.tracks.findIndex((t) => t.id === track.id);
    const cachedData = state.data;

    if (state.editId) exitEditMode();
    state.tracks.splice(trackIndex, 1);
    state.currentTrackId = generalTrack.id;
    state.categoryFilterValue = "";
    localStorage.setItem(LAST_TRACK_KEY, generalTrack.id);
    applyDefaultRange();
    renderTrackSelect();
    refreshCurrentTrackData().then(renderAll).catch((err) => toast("Could not load track data: " + err.message));

    const pending = { track, trackIndex, data: cachedData };
    pending.timer = setTimeout(async () => {
      if (state.pendingTrackDelete !== pending) return;
      state.pendingTrackDelete = null;
      const { error } = await sb.from("tracks").delete().eq("id", track.id);
      if (error) toast("Could not delete track on server: " + error.message);
    }, 10000);
    state.pendingTrackDelete = pending;

    toast(`"${track.name}" deleted.`, {
      duration: 10000,
      actionLabel: "Undo",
      onAction: () => {
        if (state.pendingTrackDelete !== pending) return;
        clearTimeout(pending.timer);
        state.pendingTrackDelete = null;
        state.tracks.splice(Math.min(pending.trackIndex, state.tracks.length), 0, pending.track);
        state.currentTrackId = pending.track.id;
        localStorage.setItem(LAST_TRACK_KEY, pending.track.id);
        state.data = pending.data;
        applyDefaultRange();
        renderTrackSelect();
        renderAll();
        toast(`"${pending.track.name}" restored.`);
      },
    });
  });

  // ---------- legacy localStorage migration ----------

  async function maybeMigrateLegacyData(generalTrackId) {
    const raw = localStorage.getItem(LEGACY_STORAGE_KEY);
    if (!raw) return;
    let legacy;
    try {
      legacy = JSON.parse(raw);
    } catch {
      return;
    }
    if (!Array.isArray(legacy) || legacy.length === 0) return;

    const { count, error: countErr } = await sb.from("expenses").select("id", { count: "exact", head: true }).eq("track_id", generalTrackId);
    if (countErr || (count && count > 0)) return;

    if (!confirm(`Found ${legacy.length} transaction(s) saved locally in this browser. Import them into your account's General track now?`)) {
      return;
    }
    try {
      const rows = legacy.map((e) => ({
        amount: e.amount, category: e.category, date: e.date,
        note: e.note || "", type: e.type || "expense",
      }));
      const { data: importedCount, error } = await sb.rpc("import_legacy_data", { p_rows: rows });
      if (error) throw error;
      localStorage.setItem(LEGACY_STORAGE_KEY + "_imported_" + todayISO(), raw);
      localStorage.removeItem(LEGACY_STORAGE_KEY);
      toast(`Imported ${importedCount} transaction(s) from this browser's local data.`);
    } catch (err) {
      toast("Could not import local data: " + err.message);
    }
  }

  // ---------- form: add / edit ----------

  const form = document.getElementById("expenseForm");
  const formTitle = document.getElementById("formTitle");
  const submitBtn = document.getElementById("submitBtn");
  const cancelEditBtn = document.getElementById("cancelEditBtn");

  document.getElementById("date").value = todayISO();

  const categorySelect = document.getElementById("category");
  let lastCategoryValue = "";

  categorySelect.addEventListener("change", () => {
    if (categorySelect.value === "__new__") {
      const name = (prompt("New category name:") || "").trim();
      if (!name) {
        categorySelect.value = lastCategoryValue;
        return;
      }
      const opt = document.createElement("option");
      opt.value = name;
      opt.textContent = name;
      categorySelect.insertBefore(opt, categorySelect.querySelector('option[value="__new__"]'));
      categorySelect.value = name;
    }
    lastCategoryValue = categorySelect.value;
  });

  form.addEventListener("submit", async (e) => {
    e.preventDefault();
    if (isCurrentTrackClosed()) {
      toast("This track is closed. Reopen it to make changes.");
      return;
    }
    const amount = parseAmount(document.getElementById("amount").value);
    const uses = trackUsesSubs();
    const category = uses ? currentTrack().main_category : document.getElementById("category").value.trim();
    const subcategory = uses ? (document.getElementById("subcategory").value || null) : null;
    const date = document.getElementById("date").value;
    const note = document.getElementById("note").value.trim();
    const type = document.getElementById("type").value;

    if (!amount || amount <= 0 || !category || !date) {
      toast("Please fill in amount, category and date.");
      return;
    }

    submitBtn.disabled = true;
    try {
      if (state.editId) {
        const { data, error } = await sb.from("expenses")
          .update({ amount, category, date, note, type, ...(uses ? { subcategory } : {}) })
          .eq("id", state.editId)
          .select().single();
        if (error) throw error;
        const idx = state.data.findIndex((e) => e.id === state.editId);
        if (idx !== -1) state.data[idx] = fromDbRow(data);
        toast("Expense updated.");
      } else {
        const { data, error } = await sb.from("expenses")
          .insert({ amount, category, date, note, type, ...(uses ? { subcategory } : {}), track_id: state.currentTrackId, user_id: state.session.user.id })
          .select().single();
        if (error) throw error;
        state.data.push(fromDbRow(data));
        toast("Expense added.");
      }
      exitEditMode();
      renderAll();
    } catch (err) {
      toast("Could not save: " + err.message);
    } finally {
      submitBtn.disabled = false;
    }
  });

  cancelEditBtn.addEventListener("click", () => exitEditMode());

  function enterEditMode(rec) {
    openExpenseModal();
    state.editId = rec.id;
    document.getElementById("expenseId").value = rec.id;
    document.getElementById("amount").value = rec.amount;
    document.getElementById("category").value = rec.category;
    lastCategoryValue = rec.category;
    if (trackUsesSubs()) document.getElementById("subcategory").value = rec.subcategory || "";
    document.getElementById("date").value = rec.date;
    document.getElementById("note").value = rec.note || "";
    document.getElementById("type").value = rec.type || "expense";
    formTitle.textContent = "Edit Expense";
    submitBtn.textContent = "Save Changes";
    cancelEditBtn.classList.remove("hidden");
    document.getElementById("deleteExpenseBtn").classList.remove("hidden");
  }

  document.getElementById("deleteExpenseBtn").addEventListener("click", () => {
    if (state.editId) deleteExpense(state.editId);
  });

  function exitEditMode() {
    state.editId = null;
    form.reset();
    document.getElementById("date").value = todayISO();
    document.getElementById("type").value = "expense";
    lastCategoryValue = "";
    formTitle.textContent = "Add Expense";
    submitBtn.textContent = "Add Expense";
    cancelEditBtn.classList.add("hidden");
    document.getElementById("deleteExpenseBtn").classList.add("hidden");
    closeExpenseModal();
  }

  // ---------- add / edit window ----------

  const expenseModal = document.getElementById("expenseModal");

  function openExpenseModal() {
    expenseModal.classList.remove("hidden");
  }

  function closeExpenseModal() {
    expenseModal.classList.add("hidden");
  }

  // The "+" in the middle of the tab bar: add an expense from any tab.
  document.getElementById("addFab").addEventListener("click", () => {
    if (isCurrentTrackClosed()) {
      toast("This track is closed. Reopen it to make changes.");
      return;
    }
    if (state.editId) exitEditMode();
    openExpenseModal();
    document.getElementById("amount").focus();
  });

  document.getElementById("expenseCloseBtn").addEventListener("click", () => exitEditMode());

  // ---------- tabs ----------

  const tabButtons = Array.from(document.querySelectorAll(".tab-btn"));

  function showTab(name) {
    state.tab = name;
    tabButtons.forEach((b) => {
      const on = b.dataset.tab === name;
      b.classList.toggle("active", on);
      b.setAttribute("aria-selected", on ? "true" : "false");
    });
    document.querySelectorAll(".tab-pane").forEach((p) => p.classList.toggle("hidden", p.id !== "tab-" + name));
    // Charts drawn while their tab was hidden have no size; draw them again now.
    if (name === "analytics") renderDashboard();
    if (name === "home") renderHome();
    window.scrollTo({ top: 0 });
  }

  tabButtons.forEach((b, i) => {
    b.addEventListener("click", () => showTab(b.dataset.tab));
    b.addEventListener("keydown", (e) => {
      if (e.key !== "ArrowRight" && e.key !== "ArrowLeft") return;
      const next = tabButtons[(i + (e.key === "ArrowRight" ? 1 : -1) + tabButtons.length) % tabButtons.length];
      next.focus();
      showTab(next.dataset.tab);
    });
  });

  function deleteExpense(id) {
    if (isCurrentTrackClosed()) {
      toast("This track is closed. Reopen it to make changes.");
      return;
    }
    const index = state.data.findIndex((e) => e.id === id);
    if (index === -1) return;

    const [record] = state.data.splice(index, 1);
    if (state.editId === id) exitEditMode();
    renderAll();

    const pending = { record, index };
    pending.timer = setTimeout(async () => {
      if (state.pendingDelete !== pending) return;
      state.pendingDelete = null;
      const { error } = await sb.from("expenses").delete().eq("id", id);
      if (error) toast("Could not delete on server: " + error.message);
    }, 10000);
    state.pendingDelete = pending;

    toast("Expense deleted.", {
      duration: 10000,
      actionLabel: "Undo",
      onAction: () => {
        if (state.pendingDelete !== pending) return;
        clearTimeout(pending.timer);
        state.data.splice(Math.min(pending.index, state.data.length), 0, pending.record);
        state.pendingDelete = null;
        renderAll();
        toast("Expense restored.");
      },
    });
  }

  // ---------- date range filter (dashboard only) ----------

  const rangeSelect = document.getElementById("rangeSelect");
  const customRange = document.getElementById("customRange");
  const dayFilter = document.getElementById("dayFilter");
  const monthFilter = document.getElementById("monthFilter");
  const yearFilter = document.getElementById("yearFilter");

  const MONTH_NAMES = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

  dayFilter.innerHTML = `<option value="all">All</option>` +
    Array.from({ length: 31 }, (_, i) => i + 1).map((d) => `<option value="${d}">${d}</option>`).join("");
  monthFilter.innerHTML = `<option value="all">All</option>` +
    MONTH_NAMES.map((name, i) => `<option value="${i + 1}">${name}</option>`).join("");

  rangeSelect.addEventListener("change", () => {
    customRange.classList.toggle("hidden", rangeSelect.value !== "custom");
    renderDashboard();
  });
  dayFilter.addEventListener("change", renderDashboard);
  monthFilter.addEventListener("change", renderDashboard);
  yearFilter.addEventListener("change", renderDashboard);

  function refreshYearFilter() {
    const years = new Set([new Date().getFullYear()]);
    state.data.forEach((e) => years.add(Number(e.date.slice(0, 4))));
    const sortedYears = [...years].sort((a, b) => b - a);
    const currentValue = yearFilter.value || "all";
    yearFilter.innerHTML = `<option value="all">All</option>` +
      sortedYears.map((y) => `<option value="${y}">${y}</option>`).join("");
    yearFilter.value = sortedYears.includes(Number(currentValue)) ? currentValue : "all";
  }

  function matchesCustomDate(e) {
    const [y, m, d] = e.date.split("-").map(Number);
    if (dayFilter.value !== "all" && d !== Number(dayFilter.value)) return false;
    if (monthFilter.value !== "all" && m !== Number(monthFilter.value)) return false;
    if (yearFilter.value !== "all" && y !== Number(yearFilter.value)) return false;
    return true;
  }

  function getRangeBounds() {
    const now = new Date();
    const mode = rangeSelect.value;
    if (mode === "year") {
      return { from: `${now.getFullYear()}-01-01`, to: `${now.getFullYear()}-12-31` };
    }
    if (mode === "month") {
      const y = now.getFullYear(), m = now.getMonth() + 1;
      const lastDay = new Date(y, m, 0).getDate();
      return { from: `${y}-${String(m).padStart(2, "0")}-01`, to: `${y}-${String(m).padStart(2, "0")}-${String(lastDay).padStart(2, "0")}` };
    }
    return { from: null, to: null };
  }

  function filterByRange(data) {
    if (rangeSelect.value === "custom") return data.filter(matchesCustomDate);
    const { from, to } = getRangeBounds();
    return data.filter((e) => (!from || e.date >= from) && (!to || e.date <= to));
  }

  // ---------- dashboard ----------

  let categoryChart = null;
  let timeChart = null;
  let pctChart = null;
  const SPEND_TARGET_PCT = 60;

  // One look for every chart: the page font, muted text, faint grid, dark tooltips.
  if (window.Chart) {
    Chart.defaults.font.family = getComputedStyle(document.body).fontFamily;
    Chart.defaults.font.size = 12;
    Chart.defaults.color = "#716e76";
    Chart.defaults.borderColor = "rgba(54, 75, 89, 0.08)";
    Chart.defaults.plugins.legend.labels.usePointStyle = true;
    Chart.defaults.plugins.legend.labels.boxWidth = 8;
    Chart.defaults.plugins.tooltip.backgroundColor = "#192229";
    Chart.defaults.plugins.tooltip.padding = 10;
    Chart.defaults.plugins.tooltip.cornerRadius = 8;
    Chart.defaults.plugins.tooltip.boxPadding = 4;
  }

  // "Accessible Orchid" data colors, taken from the theme used in 2026.pbix
  const BASE_PALETTE = ["#364B59", "#C480A7", "#663466", "#6E98B5", "#67002E", "#5D8099", "#3F213F", "#EC64A9"];
  const SHADE_STEPS = [0, 0.35, -0.3, 0.6, -0.55];

  function shadeColor(hex, percent) {
    const num = parseInt(hex.slice(1), 16);
    const r = (num >> 16) & 0xff, g = (num >> 8) & 0xff, b = num & 0xff;
    const mix = (c) => percent >= 0 ? c + (255 - c) * percent : c * (1 + percent);
    return "#" + [r, g, b].map((c) => Math.round(mix(c)).toString(16).padStart(2, "0")).join("");
  }

  function paletteColor(i) {
    const base = BASE_PALETTE[i % BASE_PALETTE.length];
    const cycle = Math.floor(i / BASE_PALETTE.length);
    if (cycle === 0) return base;
    return shadeColor(base, SHADE_STEPS[cycle % SHADE_STEPS.length]);
  }

  function matchesFilters(e) {
    return (!state.categoryFilterValue || displayCategory(e) === state.categoryFilterValue) &&
      (!state.typeFilterValue || e.type === state.typeFilterValue) &&
      (!state.sourceFilterValue || e.recurring === (state.sourceFilterValue === "recurring"));
  }

  function renderDashboard() {
    updateFilterBadges();
    updateDashFilterNote();
    const filtered = filterByRange(state.data).filter(matchesFilters);
    const expenses = filtered.filter((e) => e.type === "expense");
    const income = filtered.filter((e) => e.type === "income");
    const investments = filtered.filter((e) => e.type === "investment");

    renderMeasures();
    renderCategoryChart(expenses);
    renderTimeChart(expenses);
    renderYoyChart();
    renderPctChart();
  }

  // ---------- measures: % change against earlier periods ----------

  // The period being compared follows the Analytics range filter. A period that is still
  // running (this month, this year) is compared like for like: up to the same day.
  function measurePeriods() {
    const now = new Date();
    const ny = now.getFullYear(), nm = now.getMonth() + 1, nd = now.getDate();
    const pad = (n) => String(n).padStart(2, "0");
    const dim = (y, m) => new Date(y, m, 0).getDate();
    const iso = (y, m, d) => y + "-" + pad(m) + "-" + pad(d);

    let kind = null, y = ny, m = nm, d = 1;
    const mode = rangeSelect.value;
    if (mode === "month") kind = "month";
    else if (mode === "year") kind = "year";
    else if (mode === "custom" && yearFilter.value !== "all") {
      y = Number(yearFilter.value);
      const mv = monthFilter.value, dv = dayFilter.value;
      if (mv === "all" && dv === "all") kind = "year";
      else if (mv !== "all" && dv === "all") { kind = "month"; m = Number(mv); }
      else if (mv !== "all" && dv !== "all") { kind = "day"; m = Number(mv); d = Number(dv); }
    }
    if (!kind) return null;

    // [from, to] of a day, month or year, ending today if it is the one in progress
    const span = (k, yy, mm, dd) => {
      if (k === "day") return [iso(yy, mm, Math.min(dd, dim(yy, mm))), iso(yy, mm, Math.min(dd, dim(yy, mm)))];
      if (k === "month") {
        const live = kind === "month" && y === ny && m === nm;
        return [iso(yy, mm, 1), iso(yy, mm, live ? Math.min(nd, dim(yy, mm)) : dim(yy, mm))];
      }
      const live = kind === "year" && y === ny;
      return [iso(yy, 1, 1), live ? iso(yy, nm, Math.min(nd, dim(yy, nm))) : iso(yy, 12, 31)];
    };

    const cur = span(kind, y, m, d);

    if (kind === "day") {
      const p = new Date(y, m - 1, d - 1);
      return { kind, cur, prev: span("day", p.getFullYear(), p.getMonth() + 1, p.getDate()), prevLabel: "vs previous day", ly: span("day", y - 1, m, d), lyLabel: "vs same day last year" };
    }
    if (kind === "month") {
      const p = m === 1 ? { y: y - 1, m: 12 } : { y, m: m - 1 };
      return { kind, cur, prev: span("month", p.y, p.m, 1), prevLabel: "vs previous month", ly: span("month", y - 1, m, 1), lyLabel: "vs same month last year" };
    }
    return { kind, cur, prev: null, ly: span("year", y - 1, 1, 1), lyLabel: "vs previous year" };
  }

  function renderMeasures() {
    const box = document.getElementById("measures");
    const periods = measurePeriods();
    if (!periods) { box.innerHTML = ""; box.classList.add("hidden"); return; }
    // Same category / entries / type filters as the charts.
    const exp = state.data.filter((e) => e.type === "expense" && matchesFilters(e));
    const sum = ([from, to]) => exp.reduce((s, e) => (e.date >= from && e.date <= to ? s + e.amount : s), 0);
    const now = sum(periods.cur);

    const card = (label, range) => {
      const before = sum(range);
      // Nothing to compare with, or no change at all: no card.
      if (!(before > 0)) return "";
      const pct = (now - before) / before * 100;
      if (Math.abs(pct) < 0.05) return "";
      const cls = pct > 0 ? "neg" : pct < 0 ? "pos" : "";
      return `<div class="stat-card"><span class="stat-label">${label}</span><span class="stat-value ${cls}">${pct > 0 ? "+" : ""}${pct.toFixed(1)}%</span></div>`;
    };
    const html = (periods.prev ? card(periods.prevLabel, periods.prev) : "") + card(periods.lyLabel, periods.ly);
    box.innerHTML = html;
    box.classList.toggle("hidden", !html);
  }

  // Month by month, this year next to last year.
  let yoyChart = null;
  function renderYoyChart() {
    const ctx = document.getElementById("yoyChart");
    const emptyNote = document.getElementById("yoyEmpty");
    if (yoyChart) { yoyChart.destroy(); yoyChart = null; }

    const y = new Date().getFullYear();
    const cur = new Array(12).fill(0), before = new Array(12).fill(0);
    state.data.forEach((e) => {
      if (e.type !== "expense" || !matchesFilters(e)) return;
      const yy = Number(e.date.slice(0, 4)), mm = Number(e.date.slice(5, 7)) - 1;
      if (yy === y) cur[mm] += e.amount; else if (yy === y - 1) before[mm] += e.amount;
    });
    const hasBefore = before.some((v) => v > 0);
    if (!cur.some((v) => v > 0) && !hasBefore) {
      ctx.classList.add("hidden");
      emptyNote.classList.remove("hidden");
      return;
    }
    ctx.classList.remove("hidden");
    emptyNote.classList.add("hidden");

    const datasets = [];
    if (hasBefore) datasets.push({ label: String(y - 1), data: before, backgroundColor: "#c9d3da", borderRadius: 4 });
    datasets.push({ label: String(y), data: cur, backgroundColor: "#364B59", borderRadius: 4 });
    yoyChart = new Chart(ctx, {
      type: "bar",
      data: { labels: SHORT_MONTHS, datasets },
      options: {
        responsive: true,
        plugins: { tooltip: { callbacks: { label: (c) => `${c.dataset.label}: ${fmtMoney(c.parsed.y)}` } } },
        scales: { x: { grid: { display: false } }, y: { beginAtZero: true, ticks: { callback: (v) => fmtMoney(v) } } },
      },
    });
  }

  // Expenses as a share of income, month by month. Uses every month of the track
  // (ignores the range and filters above, since a trend needs more than one month).
  function renderPctChart() {
    const ctx = document.getElementById("pctChart");
    const emptyNote = document.getElementById("pctEmpty");
    if (pctChart) { pctChart.destroy(); pctChart = null; }

    const byMonth = {};
    state.data.forEach((e) => {
      const m = e.date.slice(0, 7);
      const x = byMonth[m] || (byMonth[m] = { income: 0, expense: 0 });
      if (e.type === "income") x.income += e.amount;
      else if (e.type === "expense") x.expense += e.amount;
    });
    const months = Object.keys(byMonth).sort();
    if (!months.some((m) => byMonth[m].income > 0)) {
      ctx.classList.add("hidden");
      emptyNote.classList.remove("hidden");
      return;
    }
    ctx.classList.remove("hidden");
    emptyNote.classList.add("hidden");

    const labels = [];
    for (let m = months[0]; m <= months[months.length - 1]; m = shiftMonth(m, 1)) labels.push(m);
    const pct = labels.map((m) => {
      const x = byMonth[m];
      return x && x.income > 0 ? Math.round(x.expense / x.income * 1000) / 10 : null;
    });

    pctChart = new Chart(ctx, {
      type: "line",
      data: {
        labels,
        datasets: [
          {
            label: "Spent of income",
            data: pct,
            borderColor: "#364B59",
            backgroundColor: "#364B59",
            pointBackgroundColor: pct.map((v) => (v != null && v > SPEND_TARGET_PCT ? "#bd3978" : "#364B59")),
            pointRadius: 4,
            tension: 0.25,
          },
          {
            label: `Target ${SPEND_TARGET_PCT}%`,
            data: labels.map(() => SPEND_TARGET_PCT),
            borderColor: "#6e98b5",
            borderDash: [6, 6],
            borderWidth: 2,
            pointRadius: 0,
            pointHitRadius: 0,
          },
        ],
      },
      options: {
        responsive: true,
        plugins: {
          legend: { labels: { boxWidth: 12, font: { size: 11 } } },
          tooltip: {
            callbacks: {
              label: (c) => {
                if (c.datasetIndex === 1) return c.dataset.label;
                const x = byMonth[labels[c.dataIndex]];
                return `Spent ${c.parsed.y.toFixed(1)}% (${fmtMoney(x.expense)} of ${fmtMoney(x.income)})`;
              },
            },
          },
        },
        scales: {
          x: { grid: { display: false } },
          y: { beginAtZero: true, ticks: { callback: (v) => v + "%" } },
        },
      },
    });
  }

  // ---------- chart drill-down: double-click a slice / point to list its transactions ----------

  const drill = { category: [], time: { expenses: [], byDay: true } };
  const chartDetailModal = document.getElementById("chartDetailModal");

  function showChartDetail(title, rows) {
    const total = rows.reduce((s, e) => s + e.amount, 0);
    document.getElementById("chartDetailTitle").textContent = title;
    document.getElementById("chartDetailSummary").textContent =
      `${rows.length} transaction${rows.length === 1 ? "" : "s"} · ${fmtMoney(total)}`;
    document.getElementById("chartDetailList").innerHTML = rows
      .slice()
      .sort((a, b) => b.date.localeCompare(a.date))
      .map((e) => `
        <li class="recurring-item">
          <span class="recurring-main">
            <span>${escapeHtml(displayCategory(e))}${e.note ? " · " + escapeHtml(e.note) : ""}</span>
            <span class="recurring-sub">${e.date}${e.recurring ? " · ↻ monthly" : ""}</span>
          </span>
          <strong class="amount-${e.type}">${fmtMoney(e.amount)}</strong>
        </li>`)
      .join("");
    chartDetailModal.classList.remove("hidden");
  }

  document.getElementById("chartDetailCloseBtn").addEventListener("click", () => {
    chartDetailModal.classList.add("hidden");
  });

  document.getElementById("categoryChart").addEventListener("dblclick", (ev) => {
    if (!categoryChart) return;
    const hit = categoryChart.getElementsAtEventForMode(ev, "nearest", { intersect: true }, true)[0];
    if (!hit) return;
    const cat = categoryChart.data.labels[hit.index];
    showChartDetail(cat, drill.category.filter((e) => displayCategory(e) === cat));
  });

  document.getElementById("timeChart").addEventListener("dblclick", (ev) => {
    if (!timeChart) return;
    const hit = timeChart.getElementsAtEventForMode(ev, "index", { intersect: false }, true)[0];
    if (!hit) return;
    const key = timeChart.data.labels[hit.index];
    const { expenses, byDay } = drill.time;
    showChartDetail(key, expenses.filter((e) => (byDay ? e.date : e.date.slice(0, 7)) === key));
  });

  function renderCategoryChart(expenses) {
    const ctx = document.getElementById("categoryChart");
    const emptyNote = document.getElementById("categoryEmpty");

    const totals = {};
    expenses.forEach((e) => { const c = displayCategory(e); totals[c] = (totals[c] || 0) + e.amount; });
    const labels = Object.keys(totals).sort((a, b) => totals[b] - totals[a]);

    if (categoryChart) { categoryChart.destroy(); categoryChart = null; }

    if (labels.length === 0) {
      ctx.classList.add("hidden");
      emptyNote.classList.remove("hidden");
      return;
    }
    ctx.classList.remove("hidden");
    emptyNote.classList.add("hidden");

    drill.category = expenses;
    categoryChart = new Chart(ctx, {
      type: "pie",
      data: {
        labels,
        datasets: [{
          data: labels.map((l) => totals[l]),
          backgroundColor: labels.map((_, i) => paletteColor(i)),
          borderColor: "#ffffff",
          borderWidth: 2,
          hoverOffset: 6,
        }],
      },
      options: {
        responsive: true,
        plugins: {
          legend: { position: window.innerWidth < 600 ? "bottom" : "right", labels: { boxWidth: 12, font: { size: 11 } } },
          tooltip: { callbacks: { label: (ctx) => `${ctx.label}: ${fmtMoney(ctx.parsed)} (${(ctx.parsed / ctx.dataset.data.reduce((s, v) => s + v, 0) * 100).toFixed(1)}%)` } },
        },
      },
    });
  }

  function renderTimeChart(expenses) {
    const ctx = document.getElementById("timeChart");
    const emptyNote = document.getElementById("timeEmpty");

    if (timeChart) { timeChart.destroy(); timeChart = null; }

    if (expenses.length === 0) {
      ctx.classList.add("hidden");
      emptyNote.classList.remove("hidden");
      return;
    }
    ctx.classList.remove("hidden");
    emptyNote.classList.add("hidden");

    const dates = expenses.map((e) => e.date).sort();
    const spanDays = (new Date(dates[dates.length - 1]) - new Date(dates[0])) / 86400000;
    const byDay = spanDays <= 62;

    const totals = {};
    expenses.forEach((e) => {
      const key = byDay ? e.date : e.date.slice(0, 7);
      totals[key] = (totals[key] || 0) + e.amount;
    });
    const labels = Object.keys(totals).sort();

    drill.time = { expenses, byDay };
    timeChart = new Chart(ctx, {
      type: "line",
      data: {
        labels,
        datasets: [{
          label: "Spending",
          data: labels.map((l) => totals[l]),
          borderColor: "#364B59",
          backgroundColor: "rgba(54, 75, 89, 0.12)",
          fill: true,
          tension: 0.25,
          pointRadius: labels.length > 40 ? 0 : 3,
        }],
      },
      options: {
        responsive: true,
        plugins: {
          legend: { display: false },
          tooltip: { callbacks: { label: (ctx) => fmtMoney(ctx.parsed.y) } },
        },
        scales: {
          x: { grid: { display: false } },
          y: { ticks: { callback: (v) => fmtMoney(v) } },
        },
      },
    });
  }

  // ---------- table ----------

  const SHORT_MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  function shortDate(iso) {
    const [, m, d] = iso.split("-").map(Number);
    return d + " " + SHORT_MONTHS[m - 1];
  }

  // On a phone each transaction is one slim row: tap it to edit (Delete is in that window).
  document.getElementById("expenseTableBody").addEventListener("click", (ev) => {
    if (!window.matchMedia("(max-width: 600px)").matches || ev.target.closest("button")) return;
    const tr = ev.target.closest("tr[data-id]");
    if (!tr || isCurrentTrackClosed()) return;
    const rec = state.data.find((e) => e.id === tr.dataset.id);
    if (rec) enterEditMode(rec);
  });

  const tbody = document.getElementById("expenseTableBody");
  const tableEmpty = document.getElementById("tableEmpty");
  const searchInput = document.getElementById("searchInput");

  searchInput.addEventListener("input", () => {
    state.search = searchInput.value;
    renderTable();
  });

  const categoryFilter = document.getElementById("categoryFilter");
  const dashCategoryFilter = document.getElementById("dashCategoryFilter");

  // One category filter, two dropdowns (Dashboard and Transactions) kept in step.
  function setCategoryFilter(value) {
    state.categoryFilterValue = value;
    categoryFilter.value = value;
    dashCategoryFilter.value = value;
    document.getElementById("homeCategoryFilter").value = value;
    renderTable();
    renderDashboard();
    renderHome();
  }
  categoryFilter.addEventListener("change", () => setCategoryFilter(categoryFilter.value));
  dashCategoryFilter.addEventListener("change", () => setCategoryFilter(dashCategoryFilter.value));
  document.getElementById("homeCategoryFilter").addEventListener("change", (e) => setCategoryFilter(e.target.value));

  const typeFilter = document.getElementById("typeFilter");
  typeFilter.addEventListener("change", () => {
    state.typeFilterValue = typeFilter.value;
    renderTable();
    renderDashboard();
  });

  const sourceFilter = document.getElementById("sourceFilter");
  const dashSourceFilter = document.getElementById("dashSourceFilter");

  // Same pattern as the category filter above: one setting, two dropdowns.
  function setSourceFilter(value) {
    state.sourceFilterValue = value;
    sourceFilter.value = value;
    dashSourceFilter.value = value;
    document.getElementById("homeSourceFilter").value = value;
    renderTable();
    renderDashboard();
    renderHome();
  }
  sourceFilter.addEventListener("change", () => setSourceFilter(sourceFilter.value));
  dashSourceFilter.addEventListener("change", () => setSourceFilter(dashSourceFilter.value));
  document.getElementById("homeSourceFilter").addEventListener("change", (e) => setSourceFilter(e.target.value));

  // Shared by the Clear Filters button in both tabs — Range isn't part of
  // this (it's not something either tab's Clear Filters ever reset).
  function clearAllFilters() {
    state.search = "";
    state.categoryFilterValue = "";
    state.typeFilterValue = "";
    state.sourceFilterValue = "";
    state.txRange = "all";
    document.getElementById("txRangeSelect").value = "all";
    document.getElementById("txMonthSelect").classList.add("hidden");
    searchInput.value = "";
    categoryFilter.value = "";
    dashCategoryFilter.value = "";
    typeFilter.value = "";
    sourceFilter.value = "";
    dashSourceFilter.value = "";
    document.getElementById("homeCategoryFilter").value = "";
    document.getElementById("homeSourceFilter").value = "";
    renderTable();
    renderDashboard();
    renderHome();
  }
  document.getElementById("clearFiltersBtn").addEventListener("click", clearAllFilters);
  document.getElementById("dashClearFiltersBtn").addEventListener("click", clearAllFilters);
  document.getElementById("homeClearFiltersBtn").addEventListener("click", () => {
    state.homeRange = defaultRange();
    document.getElementById("homeRangeSelect").value = state.homeRange;
    document.getElementById("homeMonthSelect").classList.add("hidden");
    clearAllFilters();
  });
  document.getElementById("homeRangeSelect").addEventListener("change", (e) => {
    state.homeRange = e.target.value;
    document.getElementById("homeMonthSelect").classList.toggle("hidden", state.homeRange !== "pick");
    renderHome();
    updateFilterBadges();
  });

  document.getElementById("homeMonthSelect").addEventListener("change", (e) => {
    state.homeMonth = e.target.value;
    renderHome();
  });
  document.getElementById("txRangeSelect").addEventListener("change", (e) => {
    state.txRange = e.target.value;
    document.getElementById("txMonthSelect").classList.toggle("hidden", state.txRange !== "pick");
    renderTable();
  });
  document.getElementById("txMonthSelect").addEventListener("change", (e) => {
    state.txMonth = e.target.value;
    renderTable();
  });

  // The Type filter lives only in the Transactions tab but also shapes the
  // Dashboard; say so on the Dashboard so its numbers aren't a mystery.
  document.getElementById("dashFilterNoteClear").addEventListener("click", () => {
    state.typeFilterValue = "";
    typeFilter.value = "";
    renderTable();
    renderDashboard();
  });

  function updateDashFilterNote() {
    const parts = [];
    if (state.typeFilterValue) parts.push("Type: " + state.typeFilterValue);
    document.getElementById("dashFilterNote").classList.toggle("hidden", parts.length === 0);
    document.getElementById("dashFilterNoteText").textContent = parts.length ? "Also filtered from Transactions — " + parts.join(", ") : "";
  }

  document.querySelectorAll("#expenseTable thead th[data-sort]").forEach((th) => {
    th.addEventListener("click", () => {
      const key = th.dataset.sort;
      if (state.sort.key === key) {
        state.sort.dir = state.sort.dir === "asc" ? "desc" : "asc";
      } else {
        state.sort = { key, dir: "asc" };
      }
      renderTable();
    });
  });

  function renderTable() {
    updateFilterBadges();
    const q = normalize(state.search);
    const inTxPeriod = periodMatcher(state.txRange, state.txMonth);
    let rows = state.data.filter((e) =>
      inTxPeriod(e) &&
      (!q || normalize(e.note).includes(q) || normalize(displayCategory(e)).includes(q)) &&
      matchesFilters(e)
    );

    const { key, dir } = state.sort;
    document.querySelectorAll("#expenseTable thead th[data-sort]").forEach((th) => {
      th.setAttribute("aria-sort", th.dataset.sort === key ? (dir === "asc" ? "ascending" : "descending") : "none");
    });
    rows = rows.slice().sort((a, b) => {
      let av = key === "category" ? displayCategory(a) : a[key];
      let bv = key === "category" ? displayCategory(b) : b[key];
      if (key === "amount") { av = Number(av); bv = Number(bv); }
      else { av = (av || "").toString().toLowerCase(); bv = (bv || "").toString().toLowerCase(); }
      if (av < bv) return dir === "asc" ? -1 : 1;
      if (av > bv) return dir === "asc" ? 1 : -1;
      return 0;
    });

    if (rows.length === 0) {
      tbody.innerHTML = "";
      tableEmpty.classList.remove("hidden");
      return;
    }
    tableEmpty.classList.add("hidden");

    tbody.innerHTML = rows.map((e) => `
      <tr data-id="${e.id}"${e.recurring ? ' class="is-recurring"' : ""}>
        <td data-label="Date"><span class="d-full">${e.date}</span><span class="d-short">${shortDate(e.date)}</span></td>
        <td class="amount-${e.type}" data-label="Amount">${fmtMoney(e.amount)}</td>
        <td data-label="Category">${escapeHtml(displayCategory(e))}</td>
        <td data-label="Type">${e.recurring ? `<span class="recurring-badge" title="Created automatically by a monthly transaction">↻ monthly</span>` : ""}<span class="type-badge ${e.type}">${e.type}</span></td>
        <td data-label="Note">${escapeHtml(e.note || "")}</td>
        <td class="row-actions">
          <button class="btn btn-icon" data-edit="${e.id}">Edit</button>
          <button class="btn btn-danger" data-delete="${e.id}">Delete</button>
        </td>
      </tr>
    `).join("");

    tbody.querySelectorAll("[data-edit]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rec = state.data.find((e) => e.id === btn.dataset.edit);
        if (rec) enterEditMode(rec);
      });
    });
    tbody.querySelectorAll("[data-delete]").forEach((btn) => {
      btn.addEventListener("click", () => deleteExpense(btn.dataset.delete));
    });
  }

  // ---------- export / restore JSON ----------

  document.getElementById("exportBtn").addEventListener("click", () => {
    const trackName = currentTrack()?.name || "export";
    const blob = new Blob([JSON.stringify(state.data, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `expense-tracker-${slugify(trackName)}-${todayISO()}.json`;
    a.click();
    URL.revokeObjectURL(url);
    recordBackup();
  });

  const TYPE_LABELS_PT = { expense: "Despesa", income: "Rendimento", investment: "Investimento" };

  document.getElementById("exportExcelBtn").addEventListener("click", () => {
    if (state.data.length === 0) {
      toast("No transactions to export.");
      return;
    }
    const trackName = currentTrack()?.name || "export";
    const rows = state.data
      .slice()
      .sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : 0))
      .map((e) => ({
        Tipo: TYPE_LABELS_PT[e.type] || "Despesa",
        Data: new Date(e.date + "T00:00:00Z"),
        Valor: e.amount,
        "Descrição": e.note || "",
        Categoria: e.category,
        ...(trackUsesSubs() ? { Subcategoria: e.subcategory || "" } : {}),
      }));
    const ws = XLSX.utils.json_to_sheet(rows, { cellDates: true });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Finanças");
    XLSX.writeFile(wb, `expense-tracker-${slugify(trackName)}-${todayISO()}.xlsx`, { cellDates: true });
    recordBackup();
  });

  document.getElementById("restoreInput").addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = async () => {
      try {
        const parsed = JSON.parse(reader.result);
        if (!Array.isArray(parsed)) throw new Error("Invalid backup file");
        const trackName = currentTrack()?.name || "this track";
        if (!confirm(`Restore ${parsed.length} transaction(s) from this backup? This will REPLACE all entries in the "${trackName}" track (${state.data.length} transactions).`)) return;
        if (isCurrentTrackClosed()) {
          toast("This track is closed. Reopen it to make changes.");
          return;
        }

        const { error: delError } = await sb.from("expenses").delete().eq("track_id", state.currentTrackId);
        if (delError) throw delError;

        if (parsed.length > 0) {
          const uses = trackUsesSubs();
          const track = currentTrack();
          const rows = parsed.map((r) => ({
            amount: r.amount, category: uses ? track.main_category : r.category, date: r.date, note: r.note || "",
            type: r.type || "expense",
            ...(uses ? { subcategory: r.subcategory || null } : {}),
            track_id: state.currentTrackId, user_id: state.session.user.id,
          }));
          if (uses) await addMissingSubcategories(track, rows.map((r) => r.subcategory));
          const { data, error: insError } = await sb.from("expenses").insert(rows).select();
          if (insError) throw insError;
          state.data = data.map(fromDbRow);
        } else {
          state.data = [];
        }
        renderAll();
        toast("Backup restored.");
      } catch (err) {
        toast("Could not restore backup: " + err.message);
      }
    };
    reader.readAsText(file);
    e.target.value = "";
  });

  // ---------- Excel import ----------

  const importInput = document.getElementById("importInput");
  const importModal = document.getElementById("importModal");
  const importSheetSelect = document.getElementById("importSheetSelect");
  const importPreview = document.getElementById("importPreview");
  const importConfirmBtn = document.getElementById("importConfirmBtn");

  let importWorkbook = null;
  let importPendingRows = [];

  document.getElementById("importBtn").addEventListener("click", () => importInput.click());

  importInput.addEventListener("change", (e) => {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        importWorkbook = XLSX.read(evt.target.result, { type: "array", cellDates: true });
      } catch (err) {
        toast("Could not read Excel file: " + err.message);
        return;
      }
      const names = importWorkbook.SheetNames;
      importSheetSelect.innerHTML = names.map((n) => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join("");
      const preferred = names.find((n) => normalize(n).includes("financ")) || names[0];
      importSheetSelect.value = preferred;
      updateImportPreview();
      importModal.classList.remove("hidden");
    };
    reader.readAsArrayBuffer(file);
    e.target.value = "";
  });

  importSheetSelect.addEventListener("change", updateImportPreview);

  const COLUMN_SYNONYMS = {
    date: ["data", "date"],
    amount: ["valor", "amount", "value"],
    category: ["categoria", "category"],
    subcategory: ["subcategoria", "subcategory"],
    note: ["descricao", "description", "note", "notes"],
    type: ["tipo", "type"],
  };

  function detectColumns(headerKeys) {
    const map = {};
    const normalizedKeys = headerKeys.map((h) => ({ raw: h, norm: normalize(h) }));
    for (const [field, synonyms] of Object.entries(COLUMN_SYNONYMS)) {
      const match = normalizedKeys.find((h) => synonyms.includes(h.norm));
      if (match) map[field] = match.raw;
    }
    return map;
  }

  function updateImportPreview() {
    const ws = importWorkbook.Sheets[importSheetSelect.value];
    const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
    if (rows.length === 0) {
      importPreview.textContent = "This sheet has no data rows.";
      importPendingRows = [];
      importConfirmBtn.disabled = true;
      return;
    }
    const cols = detectColumns(Object.keys(rows[0]));
    if (!cols.date || !cols.amount) {
      importPreview.textContent = `Couldn't find recognizable "date" and "amount" columns in this sheet. Columns found: ${Object.keys(rows[0]).join(", ")}`;
      importPendingRows = [];
      importConfirmBtn.disabled = true;
      return;
    }

    const mapped = [];
    for (const row of rows) {
      const iso = excelValueToISO(row[cols.date]);
      const amount = typeof row[cols.amount] === "string" ? parseAmount(row[cols.amount]) : parseFloat(row[cols.amount]);
      if (!iso || isNaN(amount)) continue;
      mapped.push({
        date: iso,
        amount: Math.abs(amount),
        category: (cols.category ? row[cols.category] : "").toString().trim() || "Uncategorized",
        subcategory: (cols.subcategory ? row[cols.subcategory] : "").toString().trim(),
        note: (cols.note ? row[cols.note] : "").toString().trim(),
        type: cols.type ? typeFromRaw(row[cols.type]) : "expense",
      });
    }

    importPendingRows = mapped;
    const skipped = rows.length - mapped.length;
    importPreview.textContent = `Found ${mapped.length} valid transaction(s) using columns: ${Object.entries(cols).map(([k, v]) => `${k}=${v}`).join(", ")}.` +
      (skipped > 0 ? ` (${skipped} row(s) skipped: missing date/amount.)` : "");
    importConfirmBtn.disabled = mapped.length === 0;
  }

  function rowKey(e) {
    return [e.date, e.amount.toFixed(2), normalize(e.category), normalize(e.subcategory), normalize(e.note), e.type].join("|");
  }

  importConfirmBtn.addEventListener("click", async () => {
    if (isCurrentTrackClosed()) {
      toast("This track is closed. Reopen it to make changes.");
      importModal.classList.add("hidden");
      return;
    }
    const uses = trackUsesSubs();
    const track = currentTrack();
    const existingKeys = new Set(state.data.map(rowKey));
    const toInsert = [];
    let skipped = 0;
    for (const pending of importPendingRows) {
      // In a track with a main category every row gets that category; what the file
      // calls its category (or subcategory) becomes the row's subcategory.
      const row = uses
        ? { ...pending, category: track.main_category, subcategory: pending.subcategory || (pending.category !== "Uncategorized" && pending.category !== track.main_category ? pending.category : "") }
        : { ...pending, subcategory: "" };
      const key = rowKey(row);
      if (existingKeys.has(key)) { skipped++; continue; }
      existingKeys.add(key);
      const { subcategory, ...rest } = row;
      toInsert.push({ ...rest, ...(uses ? { subcategory: subcategory || null } : {}), track_id: state.currentTrackId, user_id: state.session.user.id });
    }
    importModal.classList.add("hidden");
    if (toInsert.length === 0) {
      toast(`No new transactions to import.` + (skipped > 0 ? ` Skipped ${skipped} duplicate(s).` : ""));
      return;
    }
    try {
      if (uses) await addMissingSubcategories(track, toInsert.map((r) => r.subcategory));
      const { data, error } = await sb.from("expenses").insert(toInsert).select();
      if (error) throw error;
      state.data.push(...data.map(fromDbRow));
      renderAll();
      toast(`Imported ${data.length} transaction(s).` + (skipped > 0 ? ` Skipped ${skipped} duplicate(s).` : ""));
    } catch (err) {
      toast("Import failed: " + err.message);
    }
  });

  document.getElementById("importCancelBtn").addEventListener("click", () => {
    importModal.classList.add("hidden");
  });

  // ---------- recurring transactions ----------

  const recurring = { rules: [], editId: null, generating: false };

  const recurringModal = document.getElementById("recurringModal");
  const recurringForm = document.getElementById("recurringForm");
  const recurringList = document.getElementById("recurringList");
  const recurringEmpty = document.getElementById("recurringEmpty");
  const recurringSaveBtn = document.getElementById("recurringSaveBtn");
  const recurringCancelEditBtn = document.getElementById("recurringCancelEditBtn");
  const recurringFormTitle = document.getElementById("recurringFormTitle");

  function shiftMonth(ym, delta) {
    const [y, m] = ym.split("-").map(Number);
    const d = new Date(y, m - 1 + delta, 1);
    return d.getFullYear() + "-" + String(d.getMonth() + 1).padStart(2, "0");
  }

  // Day N of month ym, clamped to the month's last day (31 -> 30/28/29).
  function occurrenceDate(ym, day) {
    const [y, m] = ym.split("-").map(Number);
    const lastDay = new Date(y, m, 0).getDate();
    return ym + "-" + String(Math.min(day, lastDay)).padStart(2, "0");
  }

  // Creates any due-but-missing transactions for every active rule, in the
  // General track. Safe to call repeatedly and from several devices: the
  // (recurring_id, recurring_month) unique constraint ignores duplicates.
  // Returns how many new transactions were created.
  async function generateRecurring() {
    if (recurring.generating || !state.session) return 0;
    recurring.generating = true;
    try {
      const { data: rules, error } = await sb.from("recurring").select("*").order("created_at");
      if (error) throw error;
      recurring.rules = rules || [];

      const general = state.tracks.find((t) => t.is_general);
      if (!general) return 0;
      const today = todayISO();
      const thisMonth = today.slice(0, 7);
      let created = 0;

      for (const rule of recurring.rules) {
        if (!rule.active) continue;
        let month = rule.last_generated_month ? shiftMonth(rule.last_generated_month, 1) : rule.start_month;
        if (month < rule.start_month) month = rule.start_month;
        let lastDone = null;

        while (month <= thisMonth && (!rule.end_month || month <= rule.end_month)) {
          const date = occurrenceDate(month, rule.day_of_month);
          if (date > today) break;
          const { data, error: insErr } = await sb.from("expenses")
            .upsert({
              amount: Number(rule.amount),
              category: rule.category,
              date,
              note: rule.note || "",
              type: rule.type,
              track_id: general.id,
              user_id: state.session.user.id,
              recurring_id: rule.id,
              recurring_month: month,
            }, { onConflict: "recurring_id,recurring_month", ignoreDuplicates: true })
            .select();
          if (insErr) throw insErr;
          if (data && data.length) created++;
          lastDone = month;
          month = shiftMonth(month, 1);
        }

        if (lastDone) {
          const { error: updErr } = await sb.from("recurring").update({ last_generated_month: lastDone }).eq("id", rule.id);
          if (updErr) throw updErr;
          rule.last_generated_month = lastDone;
        }
      }
      return created;
    } catch (err) {
      console.error("Recurring generation failed", err);
      return 0;
    } finally {
      recurring.generating = false;
    }
  }

  // Generate, then refresh what's on screen if anything new landed in the
  // track being viewed.
  async function applyRecurring() {
    const created = await generateRecurring();
    if (created) {
      const general = state.tracks.find((t) => t.is_general);
      if (general && state.currentTrackId === general.id) {
        await refreshCurrentTrackData();
        renderAll();
      }
      toast(`Added ${created} monthly transaction${created === 1 ? "" : "s"}.`);
    }
    renderRecurring();
    renderHome();
  }

  function renderRecurring() {
    recurringEmpty.classList.toggle("hidden", recurring.rules.length > 0);
    recurringList.innerHTML = recurring.rules.map((r) => {
      const range = r.start_month + (r.end_month ? " → " + r.end_month : " →");
      const sub = [`day ${r.day_of_month}`, range, r.active ? "" : "paused"].filter(Boolean).join(" · ");
      return `<li class="recurring-item${r.active ? "" : " paused"}">
        <div class="recurring-main">
          <span><strong>${fmtMoney(r.amount)}</strong> ${escapeHtml(r.type)} · ${escapeHtml(r.category)}${r.note ? " — " + escapeHtml(r.note) : ""}</span>
          <span class="recurring-sub">${escapeHtml(sub)}</span>
        </div>
        <div class="recurring-actions">
          <button type="button" class="btn btn-icon" data-act="toggle" data-id="${r.id}">${r.active ? "Pause" : "Resume"}</button>
          <button type="button" class="btn btn-icon" data-act="edit" data-id="${r.id}">Edit</button>
          <button type="button" class="btn btn-danger" data-act="delete" data-id="${r.id}">Delete</button>
        </div>
      </li>`;
    }).join("");
  }

  function resetRecurringForm() {
    recurring.editId = null;
    recurringForm.reset();
    document.getElementById("recStart").value = todayISO().slice(0, 7);
    recurringFormTitle.textContent = "Add Monthly Transaction";
    recurringSaveBtn.textContent = "Add";
    recurringCancelEditBtn.classList.add("hidden");
  }

  const recCategorySelect = document.getElementById("recCategory");

  // Same options and "+ Add new…" behaviour as the Add Expense form's dropdown.
  function fillRecurringSelects() {
    const cats = new Set(PRESET_CATEGORIES);
    recurring.rules.forEach((r) => { cats.add(r.category); });
    state.data.forEach((e) => { if (e.category) cats.add(e.category); });

    const fill = (select, values, placeholder, addLabel, defaultValue) => {
      const current = select.value && select.value !== "__new__" ? select.value : defaultValue;
      if (current) values.add(current);
      select.innerHTML =
        `<option value="" disabled${defaultValue ? "" : " selected"}>${placeholder}</option>` +
        [...values].sort().map((v) => `<option value="${escapeHtml(v)}"${v === defaultValue ? " selected" : ""}>${escapeHtml(v)}</option>`).join("") +
        `<option value="__new__">${addLabel}</option>`;
      select.value = current || "";
      select.dataset.last = select.value;
    };
    fill(recCategorySelect, cats, "Select a category", "+ Add new category…", "");
  }

  function setRecurringSelect(select, value) {
    if (value && !Array.from(select.options).some((o) => o.value === value)) {
      const opt = document.createElement("option");
      opt.value = value;
      opt.textContent = value;
      select.insertBefore(opt, select.querySelector('option[value="__new__"]'));
    }
    select.value = value || "";
    select.dataset.last = select.value;
  }

  [[recCategorySelect, "New category name:"]].forEach(([select, promptText]) => {
    select.addEventListener("change", () => {
      if (select.value === "__new__") {
        const name = (prompt(promptText) || "").trim();
        if (!name) {
          select.value = select.dataset.last || "";
          return;
        }
        setRecurringSelect(select, name);
      }
      select.dataset.last = select.value;
    });
  });

  document.getElementById("recurringBtn").addEventListener("click", async () => {
    recurringModal.classList.remove("hidden");
    resetRecurringForm();
    fillRecurringSelects();
    renderRecurring();
    try {
      const { data, error } = await sb.from("recurring").select("*").order("created_at");
      if (error) throw error;
      recurring.rules = data || [];
      fillRecurringSelects();
      renderRecurring();
    } catch (err) {
      toast("Could not load monthly transactions: " + err.message);
    }
  });

  document.getElementById("recurringCloseBtn").addEventListener("click", () => {
    recurringModal.classList.add("hidden");
    monthlyListModal.classList.add("hidden");
  });

  // The full list (pause / edit / delete) lives in its own window on top.
  const monthlyListModal = document.getElementById("monthlyListModal");

  document.getElementById("allMonthlyBtn").addEventListener("click", () => {
    renderRecurring();
    monthlyListModal.classList.remove("hidden");
  });

  document.getElementById("monthlyListCloseBtn").addEventListener("click", () => {
    monthlyListModal.classList.add("hidden");
  });

  recurringCancelEditBtn.addEventListener("click", resetRecurringForm);

  recurringForm.addEventListener("submit", async (e) => {
    e.preventDefault();
    const payload = {
      type: document.getElementById("recType").value,
      amount: parseAmount(document.getElementById("recAmount").value),
      category: document.getElementById("recCategory").value.trim(),
      note: document.getElementById("recNote").value.trim(),
      day_of_month: parseInt(document.getElementById("recDay").value, 10),
      start_month: document.getElementById("recStart").value,
      end_month: document.getElementById("recEnd").value || null,
    };
    if (!(payload.amount > 0) || !payload.category || !(payload.day_of_month >= 1 && payload.day_of_month <= 31) || !payload.start_month) {
      toast("Please fill in amount, category, day (1-31) and start month.");
      return;
    }
    if (payload.end_month && payload.end_month < payload.start_month) {
      toast("The end month can't be before the start month.");
      return;
    }

    recurringSaveBtn.disabled = true;
    try {
      if (recurring.editId) {
        const { error } = await sb.from("recurring").update(payload).eq("id", recurring.editId);
        if (error) throw error;
        toast("Monthly transaction updated.");
      } else {
        const { error } = await sb.from("recurring").insert({ ...payload, user_id: state.session.user.id });
        if (error) throw error;
        toast("Monthly transaction added.");
      }
      resetRecurringForm();
      await applyRecurring();
    } catch (err) {
      toast("Could not save: " + err.message);
    } finally {
      recurringSaveBtn.disabled = false;
    }
  });

  recurringList.addEventListener("click", async (e) => {
    const btn = e.target.closest("button[data-act]");
    if (!btn) return;
    const rule = recurring.rules.find((r) => r.id === btn.dataset.id);
    if (!rule) return;

    try {
      if (btn.dataset.act === "edit") {
        recurring.editId = rule.id;
        document.getElementById("recType").value = rule.type;
        document.getElementById("recAmount").value = rule.amount;
        setRecurringSelect(recCategorySelect, rule.category);
        document.getElementById("recNote").value = rule.note || "";
        document.getElementById("recDay").value = rule.day_of_month;
        document.getElementById("recStart").value = rule.start_month;
        document.getElementById("recEnd").value = rule.end_month || "";
        recurringFormTitle.textContent = "Edit Monthly Transaction";
        recurringSaveBtn.textContent = "Save changes";
        recurringCancelEditBtn.classList.remove("hidden");
        // Editing happens in the form of the main Monthly window, so close the list.
        monthlyListModal.classList.add("hidden");
        recurringForm.scrollIntoView({ behavior: "smooth", block: "nearest" });
      } else if (btn.dataset.act === "toggle") {
        const update = { active: !rule.active };
        if (update.active) {
          // Resuming skips the months that were paused instead of backfilling them.
          const prev = shiftMonth(todayISO().slice(0, 7), -1);
          if (!rule.last_generated_month || rule.last_generated_month < prev) update.last_generated_month = prev;
        }
        const { error } = await sb.from("recurring").update(update).eq("id", rule.id);
        if (error) throw error;
        await applyRecurring();
      } else if (btn.dataset.act === "delete") {
        if (!confirm("Delete this monthly transaction? Transactions it already created are kept.")) return;
        const { error } = await sb.from("recurring").delete().eq("id", rule.id);
        if (error) throw error;
        if (recurring.editId === rule.id) resetRecurringForm();
        recurring.rules = recurring.rules.filter((r) => r.id !== rule.id);
        renderRecurring();
        toast("Monthly transaction deleted.");
      }
    } catch (err) {
      toast("Could not update: " + err.message);
    }
  });

  // ---------- backup reminder ----------

  // The free Supabase plan has no restorable backups, so nudge the user to
  // export their General track now and then. The last-backup date lives in the
  // account's user_metadata (no table needed) so phone and desktop agree.
  const BACKUP_INTERVAL_DAYS = 30;
  const BACKUP_SNOOZE_DAYS = 7;
  const BACKUP_SNOOZE_KEY = "expenseTrackerBackupSnoozeUntil_v1";

  const backupBanner = document.getElementById("backupBanner");
  const backupBannerText = document.getElementById("backupBannerText");

  function isoToDay(iso) {
    const [y, m, d] = iso.split("-").map(Number);
    return Date.UTC(y, m - 1, d) / 86400000;
  }

  function addDaysISO(iso, days) {
    const d = new Date((isoToDay(iso) + days) * 86400000);
    return d.getUTCFullYear() + "-" + String(d.getUTCMonth() + 1).padStart(2, "0") + "-" + String(d.getUTCDate()).padStart(2, "0");
  }

  function updateBackupBanner() {
    if (!state.session) return;
    const today = todayISO();
    const last = state.session.user?.user_metadata?.last_backup || null;
    const age = last ? isoToDay(today) - isoToDay(last) : Infinity;

    let snoozeUntil = null;
    try { snoozeUntil = localStorage.getItem(BACKUP_SNOOZE_KEY); } catch (_) { /* storage blocked */ }

    document.getElementById("settingsBackup").textContent = last ? `Last backup: ${last}` : "Last backup: never";

    const show = age >= BACKUP_INTERVAL_DAYS && !(snoozeUntil && snoozeUntil > today);
    backupBanner.classList.toggle("hidden", !show);
    if (show) {
      backupBannerText.textContent = last ? `Last backup ${age} days ago.` : "No backup yet.";
    }
  }

  // The session cached on a device can hold a stale copy of user_metadata, so
  // ask the server for the current one before deciding whether to nag.
  async function refreshBackupBanner() {
    try {
      const { data, error } = await sb.auth.getUser();
      if (error) throw error;
      if (data?.user && state.session) state.session.user = data.user;
    } catch (err) {
      console.error("Could not refresh backup status", err);
    }
    updateBackupBanner();
  }

  // Called after a successful export. Only the General track counts, since
  // that's the roll-up ledger.
  async function recordBackup() {
    if (!currentTrack()?.is_general) return;
    const today = todayISO();
    try {
      const { data, error } = await sb.auth.updateUser({ data: { last_backup: today } });
      if (error) throw error;
      if (data?.user) state.session.user = data.user;
    } catch (err) {
      console.error("Could not record backup date", err);
      state.session.user.user_metadata = { ...(state.session.user.user_metadata || {}), last_backup: today };
    }
    updateBackupBanner();
  }

  document.getElementById("backupNowBtn").addEventListener("click", async () => {
    const general = state.tracks.find((t) => t.is_general);
    if (general && state.currentTrackId !== general.id) {
      await switchTrack(general.id);
      renderTrackSelect();
    }
    document.getElementById("exportBtn").click();
  });

  document.getElementById("backupLaterBtn").addEventListener("click", () => {
    try { localStorage.setItem(BACKUP_SNOOZE_KEY, addDaysISO(todayISO(), BACKUP_SNOOZE_DAYS)); } catch (_) { /* storage blocked */ }
    backupBanner.classList.add("hidden");
  });

  // ---------- close modals: Escape key / click outside ----------

  // Each modal's × button already has the right close handler, so reuse it.
  // Order matters: Escape closes the last open one, so windows that open on
  // top of another (the Monthly list) come after it.
  const MODAL_CLOSE_BUTTONS = {
    expenseModal: "expenseCloseBtn",
    importModal: "importCancelBtn",
    newTrackModal: "newTrackCloseBtn",
    trackCatsModal: "trackCatsCloseBtn",
    recurringModal: "recurringCloseBtn",
    monthlyListModal: "monthlyListCloseBtn",
    chartDetailModal: "chartDetailCloseBtn",
  };

  function closeModal(modalEl) {
    const btn = document.getElementById(MODAL_CLOSE_BUTTONS[modalEl.id]);
    if (btn) btn.click();
  }

  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || e.defaultPrevented) return;
    const open = Object.keys(MODAL_CLOSE_BUTTONS)
      .map((id) => document.getElementById(id))
      .filter((m) => m && !m.classList.contains("hidden"));
    if (open.length) closeModal(open[open.length - 1]);
  });

  // Only close when the press *and* release both land on the backdrop, so
  // selecting text inside a window and letting go outside doesn't close it.
  let backdropPressed = null;
  document.addEventListener("mousedown", (e) => {
    backdropPressed = e.target.classList.contains("modal") ? e.target : null;
  });
  document.addEventListener("click", (e) => {
    if (backdropPressed && e.target === backdropPressed) closeModal(backdropPressed);
    backdropPressed = null;
  });

  // ---------- background refresh ----------

  async function refreshOnFocus() {
    if (!state.session || !state.currentTrackId || state.editId) return;
    try {
      refreshBackupBanner();
      await applyRecurring();
      await refreshCurrentTrackData();
      renderAll();
    } catch (err) {
      console.error("Background refresh failed", err);
    }
  }

  document.addEventListener("visibilitychange", () => {
    if (!document.hidden) refreshOnFocus();
  });

  limitToNumberChars("amount");
  limitToNumberChars("recAmount");

  // ---------- no zoom ----------

  // The viewport tag and touch-action cover most browsers; iOS Safari still needs these.
  ["gesturestart", "gesturechange", "gestureend"].forEach((t) =>
    document.addEventListener(t, (e) => e.preventDefault(), { passive: false }));
  document.addEventListener("touchmove", (e) => { if (e.touches.length > 1) e.preventDefault(); }, { passive: false });

  // ---------- init ----------

  function renderAll() {
    refreshDatalists();
    renderDashboard();
    renderTable();
    renderHome();
  }

  // ---------- collapsible filters (phones) ----------

  function setupFiltersToggle(btnId, panelId) {
    const btn = document.getElementById(btnId);
    const panel = document.getElementById(panelId);
    btn.addEventListener("click", () => {
      const open = panel.classList.toggle("open");
      btn.setAttribute("aria-expanded", open ? "true" : "false");
      btn.classList.toggle("on", open);
    });
  }
  setupFiltersToggle("txFiltersBtn", "txFilters");
  setupFiltersToggle("dashFiltersBtn", "dashFilters");
  setupFiltersToggle("homeFiltersBtn", "homeFilters");

  // "Filters (2)": how many filters are active, so a closed panel still tells you.
  function updateFilterBadges() {
    const tx = [state.categoryFilterValue, state.typeFilterValue, state.sourceFilterValue].filter(Boolean).length + (state.txRange !== "all" ? 1 : 0);
    const dash = [state.categoryFilterValue, state.sourceFilterValue].filter(Boolean).length + (rangeSelect.value !== defaultRange() ? 1 : 0);
    document.getElementById("txFiltersBtn").innerHTML = "Filters" + (tx ? ` <span class="filters-count">${tx}</span>` : "");
    document.getElementById("dashFiltersBtn").innerHTML = "Filters" + (dash ? ` <span class="filters-count">${dash}</span>` : "");
    const home = [state.categoryFilterValue, state.sourceFilterValue].filter(Boolean).length + (state.homeRange !== defaultRange() ? 1 : 0);
    document.getElementById("homeFiltersBtn").innerHTML = "Filters" + (home ? ` <span class="filters-count">${home}</span>` : "");
  }

  // ---------- home ----------

  const homeFmtMonth = new Intl.DateTimeFormat("en-GB", { month: "long", year: "numeric" });

  // "Pick a month…": the months that have entries (newest first), plus the current one.
  function monthLabel(ym) {
    const [y, m] = ym.split("-").map(Number);
    return homeFmtMonth.format(new Date(y, m - 1, 1));
  }
  function refreshMonthPickers() {
    const months = new Set([todayISO().slice(0, 7)]);
    state.data.forEach((e) => months.add(e.date.slice(0, 7)));
    const sorted = [...months].sort().reverse();
    [["homeMonthSelect", "homeMonth"], ["txMonthSelect", "txMonth"]].forEach(([id, key]) => {
      const el = document.getElementById(id);
      el.innerHTML = sorted.map((ym) => `<option value="${ym}">${monthLabel(ym)}</option>`).join("");
      if (!sorted.includes(state[key])) state[key] = sorted[0];
      el.value = state[key];
    });
  }
  // Does an entry fall in the chosen period ("all", "month", "lastMonth", "year" or "pick")?
  function periodMatcher(range, pickedYm) {
    const now = new Date();
    const ym = todayISO().slice(0, 7);
    const lastM = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    const lastYm = lastM.getFullYear() + "-" + String(lastM.getMonth() + 1).padStart(2, "0");
    return (e) => range === "all" ||
      (range === "month" && e.date.slice(0, 7) === ym) ||
      (range === "lastMonth" && e.date.slice(0, 7) === lastYm) ||
      (range === "year" && e.date.slice(0, 4) === ym.slice(0, 4)) ||
      (range === "pick" && e.date.slice(0, 7) === pickedYm);
  }

  function renderHome() {
    // Period, category and entries (monthly / manual) filters; the type is never filtered here.
    const now = new Date();
    const ym = todayISO().slice(0, 7);
    const lastM = new Date(now.getFullYear(), now.getMonth() - 1, 1);
    const lastYm = lastM.getFullYear() + "-" + String(lastM.getMonth() + 1).padStart(2, "0");
    const range = state.homeRange;
    const inPeriod = periodMatcher(range, state.homeMonth);
    const hasFilter = !!(state.categoryFilterValue || state.sourceFilterValue);
    const month = state.data.filter((e) => inPeriod(e) &&
      (!state.categoryFilterValue || displayCategory(e) === state.categoryFilterValue) &&
      (!state.sourceFilterValue || e.recurring === (state.sourceFilterValue === "recurring")));

    const periodLabel = range === "all" ? "All time"
      : range === "year" ? String(now.getFullYear())
      : range === "pick" ? monthLabel(state.homeMonth)
      : homeFmtMonth.format(range === "lastMonth" ? lastM : now);
    document.getElementById("homeMonth").textContent = periodLabel + (currentTrack() && !currentTrack().is_general ? " · " + currentTrack().name : "");
    const spent = month.filter((e) => e.type === "expense").reduce((s, e) => s + e.amount, 0);
    const income = month.filter((e) => e.type === "income").reduce((s, e) => s + e.amount, 0);
    const invested = month.filter((e) => e.type === "investment").reduce((s, e) => s + e.amount, 0);
    const savings = income - spent;
    document.getElementById("homeSpent").textContent = fmtMoney(spent);
    document.getElementById("homeIncome").textContent = fmtMoney(income);
    const pctEl = document.getElementById("homePct");
    pctEl.textContent = income > 0 ? (spent / income * 100).toFixed(1) + "%" : "—";
    pctEl.classList.toggle("neg", income > 0 && spent / income * 100 > SPEND_TARGET_PCT);
    const sv = document.getElementById("homeSavings");
    sv.textContent = fmtMoney(savings);
    sv.classList.toggle("neg", savings < 0);
    sv.classList.toggle("pos", savings > 0);
    document.getElementById("homeInvested").textContent = fmtMoney(invested);
    renderHomePie(month);

    // Progress towards the part of income you can spend (SPEND_TARGET_PCT, 60%).
    // Until this month's salary shows up in the transactions, the monthly (recurring)
    // income rules stand in for it.
    // (Only for this month with nothing filtered, since it compares all spending with all income.)
    if (range === "month" && !hasFilter) renderHomeMeter(month, spent, income);
    else document.getElementById("homeMeterBlock").classList.add("hidden");

    const recent = month.slice()
      .sort((x, y) => (x.date < y.date ? 1 : x.date > y.date ? -1 : 0))
      .slice(0, 6);
    document.getElementById("homeEmpty").classList.toggle("hidden", recent.length > 0);
    document.getElementById("homeRecent").innerHTML = recent.map((e) => `
      <button type="button" class="recent-item" data-id="${e.id}">
        <span class="recent-main">
          <strong>${escapeHtml(displayCategory(e))}</strong>
          <span class="recent-sub">${e.date}${e.note ? " · " + escapeHtml(e.note) : ""}</span>
        </span>
        <span class="amount-${e.type}">${e.type === "income" ? "+" : ""}${fmtMoney(e.amount)}</span>
      </button>`).join("");
  }

  // Pie of this month's spending by category, with each category's share of the total.
  let homePie = null;
  function renderHomePie(month) {
    const wrap = document.getElementById("homePieWrap");
    const empty = document.getElementById("homePieEmpty");
    if (homePie) { homePie.destroy(); homePie = null; }

    const totals = {};
    month.forEach((e) => { if (e.type === "expense") { const c = displayCategory(e); totals[c] = (totals[c] || 0) + e.amount; } });
    let labels = Object.keys(totals).sort((a, b) => totals[b] - totals[a]);
    const total = labels.reduce((s, l) => s + totals[l], 0);
    if (!(total > 0)) { wrap.classList.add("hidden"); empty.classList.remove("hidden"); return; }
    wrap.classList.remove("hidden");
    empty.classList.add("hidden");

    // Many small categories get folded into one "Other" slice.
    let values = labels.map((l) => totals[l]);
    let folded = false;
    if (labels.length > 8) {
      folded = true;
      const rest = values.slice(7).reduce((s, v) => s + v, 0);
      labels = [...labels.slice(0, 7), "Other"];
      values = [...values.slice(0, 7), rest];
    }
    const pct = (v) => (v / total * 100).toFixed(1) + "%";
    const sliceColor = (i) => (folded && i === labels.length - 1 ? "#9aa0a6" : paletteColor(i));
    document.getElementById("homePieLegend").innerHTML = labels.map((l, i) =>
      `<li><span class="pie-dot" style="background:${sliceColor(i)}"></span><span class="pie-name">${escapeHtml(l)}</span><strong>${pct(values[i])}</strong></li>`).join("");

    homePie = new Chart(document.getElementById("homePie"), {
      type: "pie",
      data: { labels, datasets: [{ data: values, backgroundColor: labels.map((_, i) => sliceColor(i)), borderColor: "#ffffff", borderWidth: 2 }] },
      options: {
        responsive: true,
        maintainAspectRatio: false,
        plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => `${c.label}: ${fmtMoney(c.parsed)} (${pct(c.parsed)})` } } },
      },
    });
  }

  function renderHomeMeter(month, spent, income) {
    const block = document.getElementById("homeMeterBlock");
    const track = currentTrack();
    if (!track || !track.is_general) { block.classList.add("hidden"); return; }

    const ym = todayISO().slice(0, 7);
    const expectedRules = (recurring.rules || []).filter((r) =>
      r.active && r.type === "income" && r.start_month <= ym && (!r.end_month || r.end_month >= ym) &&
      !month.some((e) => e.type === "income" && e.category === r.category));
    const expected = expectedRules.reduce((s, r) => s + Number(r.amount), 0);
    const basis = income + expected;
    if (!(basis > 0)) { block.classList.add("hidden"); return; }

    const allowance = basis * SPEND_TARGET_PCT / 100;
    const used = spent / allowance * 100;
    const left = allowance - spent;
    block.classList.remove("hidden");
    document.getElementById("homeMeterText").textContent = `${fmtMoney(spent)} of ${fmtMoney(allowance)}`;
    document.getElementById("homeMeterRight").textContent = left >= 0 ? `${fmtMoney(left)} left` : `${fmtMoney(-left)} over`;
    document.getElementById("homeMeterRight").classList.toggle("over", left < 0);
    const fill = document.getElementById("homeMeterFill");
    fill.style.width = Math.min(used, 100) + "%";
    fill.classList.toggle("over", used > 100);
    fill.classList.toggle("warn", used > 85 && used <= 100);
    document.getElementById("homeMeter").setAttribute("aria-valuenow", String(Math.round(Math.min(used, 100))));
    document.getElementById("homeMeterNote").textContent = `${SPEND_TARGET_PCT}% of ${fmtMoney(basis)}${expected > 0 ? " expected income" : " income"}`;
  }

  document.getElementById("homeRecent").addEventListener("click", (ev) => {
    const row = ev.target.closest("[data-id]");
    if (!row || isCurrentTrackClosed()) return;
    const rec = state.data.find((e) => e.id === row.dataset.id);
    if (rec) enterEditMode(rec);
  });

  document.getElementById("homeSeeAllBtn").addEventListener("click", () => showTab("transactions"));

  if ("serviceWorker" in navigator && location.protocol !== "file:") {
    window.addEventListener("load", () => {
      navigator.serviceWorker.register("sw.js").catch((err) => console.error("SW registration failed", err));
    });
  }
})();
