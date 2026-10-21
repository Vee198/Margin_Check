/* SLC Margin Studio — Revones Master Package exporter (read-only).
   How to use (owner, when packages change):
     1. Chrome → log in to Revones → open https://clinic.revones.com/smartclinic/en/MasterPackage
     2. F12 → Console → paste this whole file → Enter. It reads every package (POST package_search) and, for the
        ACTIVE ones only (isvoid = 0, status "ใช้งาน"), their components (POST packageproduct_search).
        Gentle on purpose: 2 requests at a time + 0.4 s pause + back-off. Revones answers one component call in 1–6 s and
        returned HTTP 520 when hit with 4 parallel calls in office hours (2026-10-21) → full run (~3,300 active packages) takes
        roughly 1–2 h; run it after hours, leave the tab open. Set ONLY_TYPE below to e.g. 'SLCH Package' to fetch just one group.
     3. Chrome downloads  master_package_raw.json  → move it to  BOM_COGS\data\revones\  → run  .\RUN.bat
   It only reads (the same calls the page makes when you search / open a package). Nothing is added, edited or deleted. */
(async () => {
  const ONLY_TYPE = '';   // '' = all active packages · 'SLCH Package' / 'SLCC Package' / "S'rene Package" / 'Hair Package'
  const tok = $('meta[name="_token"]').attr('content');
  const post = (u, d) => $.ajax({ url: u, type: 'POST', data: d, headers: { 'X-CSRF-TOKEN': tok } })
    .then(r => (typeof r === 'string' ? JSON.parse(r) : r)).then(r => (Array.isArray(r) ? r : (r.data || [])));
  const all = await post('package_search', { p_CatID: '' });
  const act = all.filter(r => +r.isvoid === 0 && (!ONLY_TYPE || r.packagestypename === ONLY_TYPE));
  console.log(`packages: ${all.length} · active: ${act.length} — fetching components …`);
  const products = {}, failed = []; let i = 0, done = 0;
  const worker = async () => {
    while (i < act.length) {
      const p = act[i++];
      for (let t = 0; t < 3; t++) {
        try { products[p.packageid] = await post('packageproduct_search', { p_packageid: p.packageid }); break; }
        catch (e) { if (t === 2) failed.push(p.packageid); await new Promise(s => setTimeout(s, 3000 * (t + 1))); }
      }
      if (++done % 100 === 0) console.log(`${done} / ${act.length}`);
      await new Promise(s => setTimeout(s, 400));
    }
  };
  await Promise.all([worker(), worker()]);
  const out = { exported: new Date().toISOString(), src: location.href, packages: act, products, failed };
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob([JSON.stringify(out)], { type: 'application/json' }));
  a.download = 'master_package_raw.json'; document.body.appendChild(a); a.click(); a.remove();
  console.log(`done · ${Object.keys(products).length} packages with components · failed ${failed.length}`);
})();
