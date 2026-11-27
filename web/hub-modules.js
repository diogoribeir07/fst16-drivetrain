/**
 * hub-modules.js
 * Post-design modules for FST 16 Drivetrain Hub:
 * 1. AES-256-GCM Security Vault Lock Screen & Remote Encryption Manager
 * 2. Version Timeline Organization Workbench (SVG evolution chart, 4-block editor, duplicate cleanup)
 * 3. Native File Hub (.md Obsidian Vault, .xlsx SheetJS Grid, .pptx Slide/Table Browser, .pdf Blob Viewer, Ctrl+K Search)
 * 4. 2D Technical Drawings & GD&T Center (ISO 286 tolerances, FST presets, Pre-CNC audit checklist)
 */
(function (root) {
  "use strict";

  const blobUrlCache = new Map();

  function esc(str) {
    if (str === null || str === undefined) return "";
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  // =========================================================================
  // 1. SECURITY VAULT LOCK SCREEN & REMOTE ENCRYPTION MANAGER
  // =========================================================================
  function renderVaultLockScreen(elSidebarNav, elContentArea, isInvalid, onUnlockSuccess) {
    if (elSidebarNav) {
      elSidebarNav.innerHTML = `
        <div class="sidebar-section">
          <div class="section-label">Security</div>
          <div style="padding: 0.75rem; font-size: 0.82rem; color: var(--text-muted); background: rgba(239, 68, 68, 0.08); border: 1px solid rgba(239, 68, 68, 0.3); border-radius: var(--radius-sm);">
            <strong style="color: #fca5a5;">Vault Locked</strong><br>
            <span>Enter team password to decrypt drivetrain data.</span>
          </div>
        </div>
      `;
    }
    if (!elContentArea) return;

    elContentArea.innerHTML = `
      <div class="vault-lock-screen">
        <div class="vault-lock-card">
          <div style="margin-bottom: 1rem;">
            <span class="vault-badge locked">AES-256-GCM Encrypted Vault</span>
          </div>
          <h2 style="font-size: 1.4rem; margin-bottom: 0.35rem;">FST 16 Drivetrain Portal</h2>
          <p style="font-size: 0.86rem; color: var(--text-muted); margin-bottom: 1.25rem;">
            Repository data is encrypted client-side. Enter the team vault password to decrypt all parts, FEA telemetry, and engineering docs in memory (&lt; 2 ms).
          </p>
          ${isInvalid ? `
            <div style="margin-bottom: 1rem; padding: 0.6rem 0.85rem; background: rgba(239, 68, 68, 0.14); border: 1px solid rgba(239, 68, 68, 0.4); border-radius: var(--radius-sm); color: #fca5a5; font-size: 0.84rem;">
              Incorrect vault password. Please verify and try again.
            </div>
          ` : ""}
          <div class="form-group">
            <label for="vaultPassInput">Team Vault Password</label>
            <input type="password" id="vaultPassInput" class="form-input" placeholder="Enter vault password..." autofocus>
          </div>
          <label class="checkbox-label" style="margin-bottom: 1.25rem;">
            <input type="checkbox" id="vaultRememberCb" checked>
            Remember password on this device
          </label>
          <button class="btn-primary" id="btnUnlockVault" style="width: 100%; padding: 0.65rem;">Unlock Portal</button>
        </div>
      </div>
    `;

    const passInp = document.getElementById("vaultPassInput");
    const btnUnlock = document.getElementById("btnUnlockVault");
    const submitUnlock = () => {
      const pw = passInp ? passInp.value.trim() : "";
      if (!pw) return;
      const remember = document.getElementById("vaultRememberCb")?.checked !== false;
      root.DTCloud.setVaultPassword(pw, remember);
      if (onUnlockSuccess) onUnlockSuccess();
    };
    if (btnUnlock) btnUnlock.onclick = submitUnlock;
    if (passInp) {
      passInp.addEventListener("keydown", (e) => {
        if (e.key === "Enter") submitUnlock();
      });
      setTimeout(() => passInp.focus(), 50);
    }
  }

  function renderVaultSettingsSection(isEncryptedRemote) {
    const hasPw = root.DTCloud && root.DTCloud.hasVaultPassword();
    const curPw = root.DTCloud ? root.DTCloud.getVaultPassword() : "";
    const statusLabel = isEncryptedRemote
      ? "AES-256 Protected"
      : (hasPw ? "Password Set (Pending Encrypt Commit)" : "Unencrypted Plain JSON");
    const badgeCls = isEncryptedRemote ? "vault-badge" : "vault-badge locked";

    return `
      <hr style="border: none; border-top: 1px solid var(--border-color); margin: 1.25rem 0;">
      <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.6rem; flex-wrap: wrap; gap: 0.5rem;">
        <h3 style="font-size: 0.98rem; margin: 0;">Security Vault (AES-256-GCM)</h3>
        <span class="${badgeCls}">${statusLabel}</span>
      </div>
      <p style="color: var(--text-muted); font-size: 0.8rem; margin-bottom: 0.85rem;">
        Encrypts all JSON records and uploaded document blobs with AES-256-GCM before committing to GitHub. Unreadable without password.
      </p>
      <div class="form-group">
        <label for="inputVaultPass">Team Vault Password</label>
        <input type="password" id="inputVaultPass" class="form-input" placeholder="Set or change team vault password" value="${esc(curPw)}">
      </div>
      <label class="checkbox-label" style="margin-bottom: 0.9rem;">
        <input type="checkbox" id="cbRememberVaultPass" checked>
        Remember vault password on this browser
      </label>
      <div style="display: flex; gap: 0.5rem; flex-wrap: wrap;">
        <button type="button" class="btn-action" id="btnEncryptRemoteVault">Encrypt &amp; Lock Remote Database</button>
        ${hasPw ? `<button type="button" class="btn-secondary" id="btnLockVaultSession">Lock Session</button>` : ""}
      </div>
      <div id="vaultActionStatus" style="margin-top: 0.5rem; font-size: 0.8rem; color: var(--text-muted);"></div>
    `;
  }

  async function encryptAllRemoteData(ctx, newPass, remember, statusEl) {
    if (!root.DTCloud || !root.DTCloud.isConfigured()) {
      throw new Error("Save a GitHub Access Token first to commit encrypted files.");
    }
    const cleanPass = (newPass || "").trim();
    if (!cleanPass || cleanPass.length < 4) {
      throw new Error("Enter a vault password with at least 4 characters.");
    }

    if (statusEl) statusEl.textContent = "Generating fresh AES-256 key & encrypting datasets...";
    root.DTCloud.setVaultPassword(cleanPass, remember);
    root.DTCloud.getOrCreateVaultSaltB64(true);

    const batchFiles = [
      { path: "data/parts.json", json: ctx.getPartsData() },
      { path: "data/assemblies.json", json: ctx.getAssembliesData() },
      { path: "data/requirements.json", json: ctx.getRequirementsData() },
      { path: "data/trash.json", json: ctx.getTrashData() },
      { path: "data/docs_manifest.json", json: ctx.getDocsManifest() }
    ];

    // Also include any referenced document binary blobs so they are re-encrypted with the new key
    const docs = ctx.getDocsManifest() || [];
    for (const d of docs) {
      if (d.blob_path) {
        try {
          if (statusEl) statusEl.textContent = `Encrypting ${d.filename || d.blob_path}...`;
          const res = await root.DTCloud.fetchFile(d.blob_path);
          if (res && res.data) {
            batchFiles.push({ path: d.blob_path, json: res.data });
          }
        } catch (e) {
          console.warn("Skipped blob during vault rotation:", d.blob_path, e);
        }
      }
    }

    await root.DTCloud.commitBatch(batchFiles, "Enable/rotate AES-256-GCM Security Vault across data files", (msg) => {
      if (statusEl) statusEl.textContent = msg;
    });
  }

  // =========================================================================
  // 2. VERSION TIMELINE ORGANIZATION WORKBENCH
  // =========================================================================
  function inferDefaultTag(verStr) {
    const lower = String(verStr || "").toLowerCase();
    if (lower.includes("without") || lower.includes("1 body")) return "Aux Study";
    if (lower.includes("fst15")) return "Baseline (FST15)";
    return "Iteration";
  }

  function parseStructuredIterDesc(rawDesc, verStr) {
    const raw = String(rawDesc || "").trim();
    const hasStruct = /\[(HYPOTHESIS|GEOMETRY|VERDICT|EPOCH)\b/i.test(raw);
    if (!hasStruct) {
      return {
        epoch: "Unassigned",
        tag: inferDefaultTag(verStr),
        hypothesis: "",
        geometry: raw,
        verdict: "",
        isStructured: false
      };
    }

    let epoch = "Unassigned";
    let tag = inferDefaultTag(verStr);
    const epMatch = raw.match(/\[EPOCH:\s*([^\]]+)\]/i);
    if (epMatch) epoch = epMatch[1].trim();
    const tagMatch = raw.match(/\[TAG:\s*([^\]]+)\]/i);
    if (tagMatch) tag = tagMatch[1].trim();

    const extractSection = (label) => {
      const re = new RegExp(`\\[${label}\\]\\s*([\\s\\S]*?)(?=\\n\\[(?:HYPOTHESIS|GEOMETRY|VERDICT|EPOCH)\\]|$)`, "i");
      const m = raw.match(re);
      return m ? m[1].trim() : "";
    };

    return {
      epoch,
      tag,
      hypothesis: extractSection("HYPOTHESIS"),
      geometry: extractSection("GEOMETRY"),
      verdict: extractSection("VERDICT"),
      isStructured: true
    };
  }

  function formatStructuredIterDesc(obj) {
    const ep = (obj.epoch || "Unassigned").trim();
    const tg = (obj.tag || "Iteration").trim();
    const hyp = (obj.hypothesis || "").trim();
    const geo = (obj.geometry || "").trim();
    const ver = (obj.verdict || "").trim();
    return [
      `[EPOCH: ${ep}] [TAG: ${tg}]`,
      `[HYPOTHESIS] ${hyp}`,
      `[GEOMETRY] ${geo}`,
      `[VERDICT] ${ver}`
    ].join("\n");
  }

  function renderStructuredDescriptionHtml(rawDesc, verStr) {
    const parsed = parseStructuredIterDesc(rawDesc, verStr);
    if (!parsed.isStructured) {
      return rawDesc ? esc(rawDesc).replace(/\n/g, "<br>") : '<span class="text-dim">No description provided.</span>';
    }
    const tagCls = parsed.tag === "Final Freeze" ? "freeze" : (parsed.tag === "Key Version" ? "key" : (parsed.tag === "Aux Study" ? "aux" : ""));
    return `
      <div style="display: flex; gap: 0.4rem; flex-wrap: wrap; margin-bottom: 0.45rem;">
        <span class="epoch-badge">${esc(parsed.epoch)}</span>
        <span class="tag-pill ${tagCls}">${esc(parsed.tag)}</span>
      </div>
      <div class="structured-block-preview">
        ${parsed.hypothesis ? `<div class="structured-block-row"><strong>Hypothesis:</strong> ${esc(parsed.hypothesis)}</div>` : ""}
        ${parsed.geometry ? `<div class="structured-block-row"><strong>Geometry:</strong> ${esc(parsed.geometry)}</div>` : ""}
        ${parsed.verdict ? `<div class="structured-block-row"><strong>Verdict:</strong> ${esc(parsed.verdict)}</div>` : ""}
      </div>
    `;
  }

  function parseStiffSafe(row) {
    if (!row || !row["Stiffness Data"]) return {};
    try {
      if (typeof row["Stiffness Data"] === "object") return row["Stiffness Data"];
      return JSON.parse(row["Stiffness Data"]) || {};
    } catch (e) {
      return {};
    }
  }

  function getPeakDisp(stiffObj, lcs) {
    if (!stiffObj || !lcs || !lcs.length) return null;
    let maxV = null;
    for (const lc of lcs) {
      const val = typeof stiffObj[lc] === "object" ? parseFloat(stiffObj[lc].disp) : parseFloat(stiffObj[lc]);
      if (!isNaN(val) && val > 0) {
        if (maxV === null || val > maxV) maxV = val;
      }
    }
    return maxV;
  }

  function computeIterTelemetry(partName, evalRow, prevRow, baseRow, feaCfg) {
    const lcs = feaCfg ? feaCfg.lcs : [];
    const dec = feaCfg ? feaCfg.decimals : 4;
    const wEval = parseFloat(evalRow["Weight (g)"]) || 0;
    const wPrev = prevRow ? (parseFloat(prevRow["Weight (g)"]) || 0) : null;
    const wBase = baseRow ? (parseFloat(baseRow["Weight (g)"]) || 0) : null;

    const dWPrev = wPrev !== null ? (wEval - wPrev) : null;
    const pWPrev = (wPrev !== null && wPrev > 0) ? ((wEval - wPrev) / wPrev) * 100 : null;
    const dWBase = wBase !== null ? (wEval - wBase) : null;
    const pWBase = (wBase !== null && wBase > 0) ? ((wEval - wBase) / wBase) * 100 : null;

    const stEval = parseStiffSafe(evalRow);
    const stPrev = parseStiffSafe(prevRow);
    const stBase = parseStiffSafe(baseRow);

    const calcFeaDelta = (stRef) => {
      if (!lcs.length || !stRef) return { meanPct: null, bestLc: null, worstLc: null };
      const pcts = [];
      let best = null;
      let worst = null;
      for (const lc of lcs) {
        const ve = typeof stEval[lc] === "object" ? parseFloat(stEval[lc].disp) : parseFloat(stEval[lc]);
        const vr = typeof stRef[lc] === "object" ? parseFloat(stRef[lc].disp) : parseFloat(stRef[lc]);
        if (!isNaN(ve) && !isNaN(vr) && ve > 0 && vr > 0) {
          const pct = ((ve - vr) / vr) * 100;
          pcts.push(pct);
          if (!best || pct < best.pct) best = { lc, pct, diff: ve - vr };
          if (!worst || pct > worst.pct) worst = { lc, pct, diff: ve - vr };
        }
      }
      if (!pcts.length) return { meanPct: null, bestLc: null, worstLc: null };
      const meanPct = pcts.reduce((a, b) => a + b, 0) / pcts.length;
      return { meanPct, bestLc: best, worstLc: worst };
    };

    return {
      dec,
      wEval,
      dWPrev,
      pWPrev,
      dWBase,
      pWBase,
      feaVsPrev: calcFeaDelta(stPrev),
      feaVsBase: calcFeaDelta(stBase)
    };
  }

  function renderSvgEvolutionChart(partName, iters, feaCfg, selectedVer) {
    const lcs = feaCfg ? feaCfg.lcs : [];
    const mainIters = iters.filter((p) => parseStructuredIterDesc(p.Description, p.Version).tag !== "Aux Study");
    const pts = (mainIters.length >= 2 ? mainIters : iters).filter((p) => (parseFloat(p["Weight (g)"]) || 0) > 0);
    if (pts.length < 2) {
      return `<div style="font-size: 0.82rem; color: var(--text-dim);">At least 2 iterations with non-zero weight are required for the evolution chart.</div>`;
    }

    const W = 860, H = 210, padL = 54, padR = 54, padT = 22, padB = 34;
    const plotW = W - padL - padR;
    const plotH = H - padT - padB;

    const weights = pts.map((p) => parseFloat(p["Weight (g)"]) || 0);
    const minW = Math.min(...weights) * 0.96;
    const maxW = Math.max(...weights) * 1.04;
    const spanW = Math.max(1, maxW - minW);

    const disps = pts.map((p) => getPeakDisp(parseStiffSafe(p), lcs));
    const validDisps = disps.filter((d) => d !== null);
    const hasFea = validDisps.length >= 2;
    const minD = hasFea ? Math.min(...validDisps) * 0.92 : 0;
    const maxD = hasFea ? Math.max(...validDisps) * 1.08 : 1;
    const spanD = Math.max(1e-5, maxD - minD);

    const xOf = (i) => padL + (i / (pts.length - 1)) * plotW;
    const yW = (w) => padT + plotH - ((w - minW) / spanW) * plotH;
    const yD = (d) => padT + plotH - ((d - minD) / spanD) * plotH;

    const wPath = pts.map((p, i) => `${i === 0 ? "M" : "L"}${xOf(i).toFixed(1)},${yW(weights[i]).toFixed(1)}`).join(" ");
    let dPath = "";
    pts.forEach((p, i) => {
      if (disps[i] !== null) {
        dPath += `${dPath ? " L" : "M"}${xOf(i).toFixed(1)},${yD(disps[i]).toFixed(1)}`;
      }
    });

    return `
      <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.5rem; flex-wrap: wrap; gap: 0.5rem;">
        <strong style="font-size: 0.9rem;">Mass &amp; Peak FEA Evolution (${pts.length} Versions)</strong>
        <div style="display: flex; gap: 1rem; font-size: 0.76rem; color: var(--text-muted);">
          <span><span style="color: #22c55e;">&#9679;</span> Weight (g)</span>
          ${hasFea ? `<span><span style="color: #f59e0b;">&#9679;</span> Peak Disp (mm)</span>` : ""}
        </div>
      </div>
      <div style="overflow-x: auto;">
        <svg viewBox="0 0 ${W} ${H}" style="width: 100%; min-width: 520px; height: auto; display: block;">
          <line x1="${padL}" y1="${padT}" x2="${padL}" y2="${padT + plotH}" stroke="#2f3340" stroke-width="1"/>
          <line x1="${padL}" y1="${padT + plotH}" x2="${W - padR}" y2="${padT + plotH}" stroke="#2f3340" stroke-width="1"/>
          <text x="${padL - 6}" y="${padT + 8}" fill="#86efac" font-size="10" text-anchor="end">${maxW.toFixed(0)}g</text>
          <text x="${padL - 6}" y="${padT + plotH}" fill="#86efac" font-size="10" text-anchor="end">${minW.toFixed(0)}g</text>
          ${hasFea ? `
            <text x="${W - padR + 6}" y="${padT + 8}" fill="#fcd34d" font-size="10">${maxD.toFixed(3)}</text>
            <text x="${W - padR + 6}" y="${padT + plotH}" fill="#fcd34d" font-size="10">${minD.toFixed(3)}</text>
          ` : ""}
          <path d="${wPath}" fill="none" stroke="#22c55e" stroke-width="2.2"/>
          ${hasFea ? `<path d="${dPath}" fill="none" stroke="#f59e0b" stroke-width="1.8" stroke-dasharray="5,3"/>` : ""}
          ${pts.map((p, i) => {
            const cx = xOf(i);
            const cyW = yW(weights[i]);
            const isSel = String(p.Version) === String(selectedVer);
            const showLbl = i === 0 || i === pts.length - 1 || pts.length <= 12 || i % Math.ceil(pts.length / 10) === 0 || isSel;
            const dStr = disps[i] !== null ? ` | Peak FEA: ${disps[i].toFixed(4)} mm` : "";
            return `
              <g style="cursor: pointer;" onclick="window.selectTimelineVersion('${esc(partName)}', '${esc(p.Version)}')">
                <title>v${esc(p.Version)}: ${weights[i].toFixed(1)} g${dStr}</title>
                <circle cx="${cx.toFixed(1)}" cy="${cyW.toFixed(1)}" r="${isSel ? 5.5 : 3.5}" fill="${isSel ? "#ffffff" : "#22c55e"}" stroke="#0c0d10" stroke-width="1.5"/>
                ${disps[i] !== null ? `<circle cx="${cx.toFixed(1)}" cy="${yD(disps[i]).toFixed(1)}" r="${isSel ? 4.5 : 2.8}" fill="#f59e0b"/>` : ""}
                ${showLbl ? `<text x="${cx.toFixed(1)}" y="${H - 10}" fill="${isSel ? "#ffffff" : "#9ca3af"}" font-size="9" text-anchor="middle">${esc(String(p.Version).slice(0, 10))}</text>` : ""}
              </g>
            `;
          }).join("")}
        </svg>
      </div>
    `;
  }

  function findDuplicateVersions(iters) {
    const counts = new Map();
    iters.forEach((p, idx) => {
      const k = String(p.Version || "").trim();
      if (!counts.has(k)) counts.set(k, []);
      counts.get(k).push(idx);
    });
    const dups = [];
    counts.forEach((indices, ver) => {
      if (indices.length > 1) dups.push({ ver, count: indices.length });
    });
    return dups;
  }

  function renderTimelineWorkbench(ctx) {
    const { partName, iters, feaCfg, formatVersion, formatImageSrc, parseImagePaths, selectedVer, compareVer, filterMode, pendingSaves, isEditor } = ctx;
    if (!iters.length) return `<div class="inline-tab-card">No iterations found.</div>`;

    const curVer = selectedVer && iters.some((p) => String(p.Version) === String(selectedVer))
      ? selectedVer
      : iters[iters.length - 1].Version;

    const evalIdx = iters.findIndex((p) => String(p.Version) === String(curVer));
    const evalRow = iters[evalIdx] || iters[iters.length - 1];
    const autoPrevRow = evalIdx > 0 ? iters[evalIdx - 1] : null;
    const prevRow = (compareVer && compareVer !== "__AUTO__")
      ? (iters.find((p) => String(p.Version) === String(compareVer)) || autoPrevRow)
      : autoPrevRow;
    const baseRow = iters.find((p) => String(p.Version) === "FST15") || iters[0];

    const parsed = parseStructuredIterDesc(evalRow.Description, evalRow.Version);
    const tel = computeIterTelemetry(partName, evalRow, prevRow, baseRow, feaCfg);

    const epochsSet = new Set(["Phase 1: Concept & Interface", "Phase 2: Mass & Rib Optimization", "Phase 3: Final Freeze"]);
    iters.forEach((p) => {
      const pr = parseStructuredIterDesc(p.Description, p.Version);
      if (pr.epoch && pr.epoch !== "Unassigned") epochsSet.add(pr.epoch);
    });

    const filteredIters = iters.filter((p) => {
      const tg = parseStructuredIterDesc(p.Description, p.Version).tag;
      if (filterMode === "key") return tg === "Key Version" || tg === "Final Freeze" || tg === "Baseline (FST15)";
      if (filterMode === "aux") return tg === "Aux Study";
      return true;
    });

    const dups = findDuplicateVersions(iters);
    const lcs = feaCfg ? feaCfg.lcs : [];
    const evalStiff = parseStiffSafe(evalRow);
    const prevStiff = parseStiffSafe(prevRow);

    const fmtDelta = (val, unit, pct) => {
      if (val === null) return "—";
      const s = val <= 0 ? val.toFixed(1) : `+${val.toFixed(1)}`;
      const ps = pct !== null ? ` (${pct <= 0 ? "" : "+"}${pct.toFixed(1)}%)` : "";
      return `${s} ${unit}${ps}`;
    };

    return `
      <div class="workbench-chart-card">
        ${renderSvgEvolutionChart(partName, iters, feaCfg, evalRow.Version)}
      </div>

      ${dups.length ? `
        <div style="display: flex; justify-content: space-between; align-items: center; padding: 0.65rem 0.9rem; margin-bottom: 1rem; background: rgba(245, 158, 11, 0.12); border: 1px solid rgba(245, 158, 11, 0.35); border-radius: var(--radius-sm); flex-wrap: wrap; gap: 0.5rem;">
          <div style="font-size: 0.84rem; color: #fcd34d;">
            <strong>Duplicate Versions Detected:</strong> ${dups.map((d) => `v${esc(d.ver)} (${d.count}x)`).join(", ")}
          </div>
          ${isEditor ? `<button type="button" class="btn-action" id="btnCleanDups">Merge &amp; Clean Duplicates</button>` : ""}
        </div>
      ` : ""}

      <div class="workbench-grid">
        <!-- Col 1: Version List -->
        <div class="workbench-panel">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.65rem;">
            <strong style="font-size: 0.92rem;">Iterations (${filteredIters.length})</strong>
            ${isEditor ? `<button type="button" class="btn-primary btn-sm ${pendingSaves ? "unsaved-pulse" : ""}" id="btnCommitTimelineTop">Commit Cloud</button>` : ""}
          </div>
          <div style="display: flex; gap: 0.3rem; margin-bottom: 0.7rem; flex-wrap: wrap;">
            <button type="button" class="changelog-pill ${filterMode === "all" ? "active" : ""}" onclick="window.setTimelineFilter('all')">All</button>
            <button type="button" class="changelog-pill ${filterMode === "key" ? "active" : ""}" onclick="window.setTimelineFilter('key')">Key</button>
            <button type="button" class="changelog-pill ${filterMode === "aux" ? "active" : ""}" onclick="window.setTimelineFilter('aux')">Aux</button>
          </div>
          <div class="workbench-ver-list">
            ${filteredIters.map((p) => {
              const pInfo = parseStructuredIterDesc(p.Description, p.Version);
              const isAct = String(p.Version) === String(evalRow.Version);
              const tCls = pInfo.tag === "Final Freeze" ? "freeze" : (pInfo.tag === "Key Version" ? "key" : (pInfo.tag === "Aux Study" ? "aux" : ""));
              return `
                <div class="workbench-ver-item ${isAct ? "active" : ""}" onclick="window.selectTimelineVersion('${esc(partName)}', '${esc(p.Version)}')">
                  <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.25rem;">
                    <strong style="font-size: 0.85rem;">${formatVersion(p.Version)}</strong>
                    <span class="mono" style="font-size: 0.78rem; color: var(--text-muted);">${(parseFloat(p["Weight (g)"]) || 0).toFixed(1)} g</span>
                  </div>
                  <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.25rem; flex-wrap: wrap;">
                    <span class="tag-pill ${tCls}">${esc(pInfo.tag)}</span>
                    ${pInfo.isStructured ? `<span style="color: #86efac; font-size: 0.72rem;">&#10003; Structured</span>` : `<span style="color: var(--text-dim); font-size: 0.72rem;">Legacy</span>`}
                  </div>
                </div>
              `;
            }).join("")}
          </div>
        </div>

        <!-- Col 2: Visual Inspector v_{N-1} vs v_N -->
        <div class="workbench-panel">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.6rem; flex-wrap: wrap; gap: 0.4rem;">
            <strong style="font-size: 0.9rem;">Side Inspector: ${prevRow ? formatVersion(prevRow.Version) : "Start"} &rarr; ${formatVersion(evalRow.Version)}</strong>
            <div style="display: flex; gap: 0.3rem; align-items: center;">
              <select class="form-input" style="width: auto; max-width: 145px; padding: 2px 6px; font-size: 0.74rem;" onchange="window.setTimelineCompareVer('${esc(partName)}', this.value)" title="Compare Reference">
                <option value="__AUTO__" ${!compareVer || compareVer === "__AUTO__" ? "selected" : ""}>Auto (Prev)</option>
                ${iters.map((it) => `<option value="${esc(it.Version)}" ${String(compareVer) === String(it.Version) ? "selected" : ""}>vs ${formatVersion(it.Version)}</option>`).join("")}
              </select>
              ${isEditor ? `
                <button type="button" class="btn-action" style="padding: 2px 7px; font-size: 0.75rem;" onclick="window.moveTimelineIter('${esc(partName)}', ${evalIdx}, -1)" title="Move Earlier">&uarr;</button>
                <button type="button" class="btn-action" style="padding: 2px 7px; font-size: 0.75rem;" onclick="window.moveTimelineIter('${esc(partName)}', ${evalIdx}, 1)" title="Move Later">&darr;</button>
              ` : ""}
            </div>
          </div>
          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 0.65rem; margin-bottom: 0.85rem;">
            ${[
              { label: prevRow ? `Previous (${formatVersion(prevRow.Version)})` : "No Previous", row: prevRow },
              { label: `Selected (${formatVersion(evalRow.Version)})`, row: evalRow }
            ].map((slot) => {
              const imgs = slot.row ? parseImagePaths(slot.row["Image Path"]) : [];
              const wVal = slot.row ? (parseFloat(slot.row["Weight (g)"]) || 0).toFixed(1) + " g" : "—";
              return `
                <div style="background: var(--input-bg); border: 1px solid var(--border-color); border-radius: var(--radius-sm); padding: 0.55rem;">
                  <div style="font-size: 0.74rem; font-weight: 700; color: var(--text-muted); margin-bottom: 0.35rem;">${slot.label} (${wVal})</div>
                  ${imgs.length ? `
                    <img src="${formatImageSrc(imgs[0])}" style="width: 100%; max-height: 145px; object-fit: contain; border-radius: 4px; cursor: pointer;" onclick="window.openLightbox(this.src)" onerror="window.handleImageFallback(this, '${esc(imgs[0])}')">
                  ` : `<div style="height: 110px; display: flex; align-items: center; justify-content: center; font-size: 0.76rem; color: var(--text-dim);">No CAD image</div>`}
                </div>
              `;
            }).join("")}
          </div>

          <div class="card-table-wrapper">
            <table class="styled-table">
              <thead>
                <tr>
                  <th>Metric</th>
                  <th>${prevRow ? formatVersion(prevRow.Version) : "—"}</th>
                  <th>${formatVersion(evalRow.Version)}</th>
                  <th>Delta</th>
                </tr>
              </thead>
              <tbody>
                <tr>
                  <td><strong>Weight</strong></td>
                  <td class="mono">${prevRow ? (parseFloat(prevRow["Weight (g)"]) || 0).toFixed(1) + " g" : "—"}</td>
                  <td class="mono">${tel.wEval.toFixed(1)} g</td>
                  <td class="mono ${tel.dWPrev !== null ? (tel.dWPrev <= 0 ? "delta-good" : "delta-bad") : ""}">${fmtDelta(tel.dWPrev, "g", tel.pWPrev)}</td>
                </tr>
                ${lcs.map((lc) => {
                  const ve = typeof evalStiff[lc] === "object" ? parseFloat(evalStiff[lc].disp) : parseFloat(evalStiff[lc]);
                  const vp = typeof prevStiff[lc] === "object" ? parseFloat(prevStiff[lc].disp) : parseFloat(prevStiff[lc]);
                  const hasE = !isNaN(ve) && ve > 0;
                  const hasP = !isNaN(vp) && vp > 0;
                  const pct = (hasE && hasP) ? ((ve - vp) / vp) * 100 : null;
                  return `
                    <tr>
                      <td>${lc}</td>
                      <td class="mono">${hasP ? vp.toFixed(tel.dec) : "—"}</td>
                      <td class="mono">${hasE ? ve.toFixed(tel.dec) : "—"}</td>
                      <td class="mono ${pct !== null ? (pct <= 0 ? "delta-good" : "delta-bad") : ""}">${pct !== null ? (pct <= 0 ? "" : "+") + pct.toFixed(1) + "%" : "—"}</td>
                    </tr>
                  `;
                }).join("")}
              </tbody>
            </table>
          </div>
        </div>

        <!-- Col 3: 4-Block Guided Curation Editor -->
        <div class="workbench-panel">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.75rem;">
            <strong style="font-size: 0.92rem;">4-Block Storyboard Editor</strong>
            <span style="font-size: 0.76rem; color: var(--text-dim);">${evalIdx + 1} / ${iters.length}</span>
          </div>

          <div class="form-row" style="margin-bottom: 0.65rem;">
            <div class="form-group" style="margin-bottom: 0;">
              <label for="wbEpochInput">Design Epoch</label>
              <input type="text" id="wbEpochInput" list="wbEpochDatalist" class="form-input" value="${esc(parsed.epoch)}" ${isEditor ? "" : "disabled"}>
              <datalist id="wbEpochDatalist">
                ${Array.from(epochsSet).map((ep) => `<option value="${esc(ep)}">`).join("")}
              </datalist>
            </div>
            <div class="form-group" style="margin-bottom: 0;">
              <label for="wbTagSelect">Status Tag</label>
              <select id="wbTagSelect" class="form-input" ${isEditor ? "" : "disabled"}>
                ${["Baseline (FST15)", "Key Version", "Iteration", "Aux Study", "Final Freeze"].map((tg) => `<option value="${tg}" ${parsed.tag === tg ? "selected" : ""}>${tg}</option>`).join("")}
              </select>
            </div>
          </div>

          <div class="form-group" style="margin-bottom: 0.65rem;">
            <label for="wbHypInput">1. Hypothesis / Trigger</label>
            <textarea id="wbHypInput" class="form-textarea" rows="2" placeholder="Problem or goal motivating this change..." ${isEditor ? "" : "disabled"}>${esc(parsed.hypothesis)}</textarea>
          </div>

          <div class="form-group" style="margin-bottom: 0.65rem;">
            <label for="wbGeoInput">2. Geometric Changes (CAD)</label>
            <textarea id="wbGeoInput" class="form-textarea" rows="3" placeholder="Rib thickness, fillet radius, pocket size, support changes..." ${isEditor ? "" : "disabled"}>${esc(parsed.geometry)}</textarea>
          </div>

          <div style="padding: 0.6rem 0.75rem; margin-bottom: 0.65rem; background: rgba(255, 255, 255, 0.03); border: 1px solid var(--border-color); border-radius: var(--radius-sm); font-size: 0.8rem;">
            <div style="font-weight: 700; color: var(--text-main); margin-bottom: 0.25rem;">3. Quantitative Impact (Auto-Calculated)</div>
            <div>vs. Prev (${prevRow ? formatVersion(prevRow.Version) : "—"}): <strong>${fmtDelta(tel.dWPrev, "g", tel.pWPrev)}</strong>${tel.feaVsPrev.meanPct !== null ? ` | Mean FEA: <strong>${tel.feaVsPrev.meanPct.toFixed(1)}%</strong>` : ""}</div>
            <div>vs. FST15: <strong>${fmtDelta(tel.dWBase, "g", tel.pWBase)}</strong>${tel.feaVsBase.meanPct !== null ? ` | Mean FEA: <strong>${tel.feaVsBase.meanPct.toFixed(1)}%</strong>` : ""}</div>
          </div>

          <div class="form-group" style="margin-bottom: 0.85rem;">
            <label for="wbVerdictInput">4. Verdict / Conclusion</label>
            <textarea id="wbVerdictInput" class="form-textarea" rows="2" placeholder="Approved, discarded, or next refinement..." ${isEditor ? "" : "disabled"}>${esc(parsed.verdict)}</textarea>
          </div>

          ${isEditor ? `
            <div style="display: flex; gap: 0.5rem; justify-content: space-between; flex-wrap: wrap;">
              <button type="button" class="btn-secondary" id="btnWbSaveNext">Save &amp; Next Version &rarr;</button>
              <button type="button" class="btn-primary ${pendingSaves ? "unsaved-pulse" : ""}" id="btnCommitTimelineBottom">Commit Timeline to Cloud</button>
            </div>
          ` : ""}
        </div>
      </div>
    `;
  }

  function attachTimelineListeners(ctx) {
    const { partName, iters, selectedVer, getPartsData, onStageChange, onCommitCloud, onSelectVer } = ctx;
    const curVer = selectedVer && iters.some((p) => String(p.Version) === String(selectedVer))
      ? selectedVer
      : (iters[iters.length - 1] ? iters[iters.length - 1].Version : null);
    const evalIdx = iters.findIndex((p) => String(p.Version) === String(curVer));

    const saveStage = () => {
      if (evalIdx < 0) return false;
      const ep = document.getElementById("wbEpochInput")?.value || "Unassigned";
      const tg = document.getElementById("wbTagSelect")?.value || "Iteration";
      const hyp = document.getElementById("wbHypInput")?.value || "";
      const geo = document.getElementById("wbGeoInput")?.value || "";
      const ver = document.getElementById("wbVerdictInput")?.value || "";
      iters[evalIdx].Description = formatStructuredIterDesc({ epoch: ep, tag: tg, hypothesis: hyp, geometry: geo, verdict: ver });
      onStageChange();
      return true;
    };

    const btnNext = document.getElementById("btnWbSaveNext");
    if (btnNext) {
      btnNext.onclick = () => {
        saveStage();
        const nextIdx = evalIdx + 1 < iters.length ? evalIdx + 1 : 0;
        onSelectVer(iters[nextIdx].Version);
      };
    }

    const doCommit = async (btnEl) => {
      saveStage();
      if (btnEl) {
        btnEl.disabled = true;
        btnEl.textContent = "Committing...";
      }
      try {
        await onCommitCloud(`Curate structured timeline for ${partName}`);
      } catch (e) {
        alert("Error committing timeline: " + e.message);
      } finally {
        if (btnEl) {
          btnEl.disabled = false;
          btnEl.textContent = "Commit Cloud";
        }
      }
    };

    const btnTop = document.getElementById("btnCommitTimelineTop");
    const btnBot = document.getElementById("btnCommitTimelineBottom");
    if (btnTop) btnTop.onclick = () => doCommit(btnTop);
    if (btnBot) btnBot.onclick = () => doCommit(btnBot);

    const btnCleanDups = document.getElementById("btnCleanDups");
    if (btnCleanDups) {
      btnCleanDups.onclick = () => {
        const allParts = getPartsData();
        const seen = new Map();
        const toRemoveIndices = new Set();
        allParts.forEach((p, globalIdx) => {
          if (p["Part Name"] !== partName) return;
          const vKey = String(p.Version || "").trim();
          if (!seen.has(vKey)) {
            seen.set(vKey, globalIdx);
          } else {
            const keepIdx = seen.get(vKey);
            const keepRow = allParts[keepIdx];
            // Merge non-null fields from duplicate into kept row
            ["Image Path", "Stiffness Data", "LC Images", "Tolerancing Data", "Justification"].forEach((col) => {
              if (!keepRow[col] && p[col]) keepRow[col] = p[col];
            });
            if ((p.Description || "").length > (keepRow.Description || "").length) {
              keepRow.Description = p.Description;
            }
            toRemoveIndices.add(globalIdx);
          }
        });
        if (toRemoveIndices.size > 0) {
          const sortedRem = Array.from(toRemoveIndices).sort((a, b) => b - a);
          sortedRem.forEach((idx) => allParts.splice(idx, 1));
          onStageChange();
          onSelectVer(iters[0].Version);
          ctx.showToast(`Merged & removed ${toRemoveIndices.size} duplicate row(s). Click Commit Cloud to save.`);
        }
      };
    }
  }

  // =========================================================================
  // 3. NATIVE FILE HUB + OBSIDIAN VAULT + CTRL+K GLOBAL SEARCH
  // =========================================================================
  async function parsePptxBuffer(arrayBuffer) {
    // Minimal pure-JS ZIP reader supporting Stored (0) and Deflate-raw (8) via DecompressionStream
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(arrayBuffer);
    const entries = [];
    let offset = 0;

    while (offset + 30 < bytes.length) {
      if (view.getUint32(offset, true) !== 0x04034b50) break;
      const flags = view.getUint16(offset + 6, true);
      const method = view.getUint16(offset + 8, true);
      let compSize = view.getUint32(offset + 18, true);
      const nameLen = view.getUint16(offset + 26, true);
      const extraLen = view.getUint16(offset + 28, true);
      const name = new TextDecoder().decode(bytes.subarray(offset + 30, offset + 30 + nameLen));
      const dataStart = offset + 30 + nameLen + extraLen;

      if ((flags & 0x08) && compSize === 0) {
        // Fallback scan for next local header if data descriptor used
        let nextSig = dataStart;
        while (nextSig + 4 < bytes.length) {
          if (view.getUint32(nextSig, true) === 0x04034b50 || view.getUint32(nextSig, true) === 0x02014b50 || view.getUint32(nextSig, true) === 0x08074b50) {
            break;
          }
          nextSig++;
        }
        compSize = nextSig - dataStart;
      }

      const compData = bytes.subarray(dataStart, dataStart + compSize);
      if (name.startsWith("ppt/slides/slide") && name.endsWith(".xml")) {
        try {
          let xmlBytes = compData;
          if (method === 8 && typeof DecompressionStream !== "undefined") {
            const ds = new DecompressionStream("deflate-raw");
            const writer = ds.writable.getWriter();
            writer.write(compData);
            writer.close();
            xmlBytes = new Uint8Array(await new Response(ds.readable).arrayBuffer());
          }
          entries.push({ name, xml: new TextDecoder().decode(xmlBytes) });
        } catch (e) {
          console.warn("Could not decompress slide:", name, e);
        }
      }
      offset = dataStart + compSize;
      if (offset + 4 <= bytes.length && view.getUint32(offset, true) === 0x08074b50) {
        offset += 16;
      }
    }

    entries.sort((a, b) => {
      const na = parseInt((a.name.match(/\d+/) || [0])[0], 10);
      const nb = parseInt((b.name.match(/\d+/) || [0])[0], 10);
      return na - nb;
    });

    const parser = new DOMParser();
    return entries.map((ent, idx) => {
      const xmlDoc = parser.parseFromString(ent.xml, "application/xml");
      const paragraphs = [];
      const pNodes = xmlDoc.getElementsByTagName("a:p");
      for (let i = 0; i < pNodes.length; i++) {
        const tNodes = pNodes[i].getElementsByTagName("a:t");
        let line = "";
        for (let j = 0; j < tNodes.length; j++) line += tNodes[j].textContent || "";
        if (line.trim()) paragraphs.push(line.trim());
      }
      const tables = [];
      const tblNodes = xmlDoc.getElementsByTagName("a:tbl");
      for (let t = 0; t < tblNodes.length; t++) {
        const rowsData = [];
        const trNodes = tblNodes[t].getElementsByTagName("a:tr");
        for (let r = 0; r < trNodes.length && r < 30; r++) {
          const cells = [];
          const tcNodes = trNodes[r].getElementsByTagName("a:tc");
          for (let c = 0; c < tcNodes.length; c++) {
            const ts = tcNodes[c].getElementsByTagName("a:t");
            let txt = "";
            for (let k = 0; k < ts.length; k++) txt += (ts[k].textContent || "") + " ";
            cells.push(txt.trim());
          }
          if (cells.some(Boolean)) rowsData.push(cells);
        }
        if (rowsData.length) tables.push(rowsData);
      }
      return {
        slide: idx + 1,
        title: (paragraphs[0] || `Slide ${idx + 1}`).slice(0, 140),
        bullets: paragraphs.slice(1, 25),
        tables: tables.slice(0, 4)
      };
    });
  }

  async function ensureDocBlobUrl(doc) {
    if (!doc) return null;
    if (blobUrlCache.has(doc.id)) return blobUrlCache.get(doc.id);
    if (doc.blob_path) {
      const res = await root.DTCloud.fetchFile(doc.blob_path);
      if (res && res.data && res.data.b64) {
        const bin = atob(res.data.b64);
        const arr = new Uint8Array(bin.length);
        for (let i = 0; i < bin.length; i++) arr[i] = bin.charCodeAt(i);
        const blob = new Blob([arr], { type: res.data.mime || "application/octet-stream" });
        const url = URL.createObjectURL(blob);
        blobUrlCache.set(doc.id, { url, blob, filename: res.data.filename || doc.filename });
        return blobUrlCache.get(doc.id);
      }
    }
    return null;
  }

  function renderObsidianMarkdown(mdStr, docsManifest, renderMarkdownFn) {
    if (!mdStr) return "";
    // Convert Obsidian [[target|label]] or [[target]] into clickable tokens
    const linkTokens = [];
    const pre = String(mdStr).replace(/\[\[([^\]|]+)(?:\|([^\]]+))?\]\]/g, (m, target, label) => {
      const cleanLabel = (label || target.split("/").pop()).trim();
      const idx = linkTokens.length;
      linkTokens.push({ target: target.trim(), label: cleanLabel });
      return `@@OBSWIKI_${idx}@@`;
    });
    let html = renderMarkdownFn(pre);
    linkTokens.forEach((tk, i) => {
      const anchor = `<span class="obsidian-wikilink" onclick="window.openObsidianWikiLink('${esc(tk.target)}')">${esc(tk.label)}</span>`;
      html = html.replace(new RegExp(`@@OBSWIKI_${i}@@`, "g"), anchor);
    });
    return html;
  }

  function colIdxToLetter(idx) {
    let s = "";
    let n = idx + 1;
    while (n > 0) {
      const mod = (n - 1) % 26;
      s = String.fromCharCode(65 + mod) + s;
      n = Math.floor((n - mod) / 26);
    }
    return s;
  }

  function renderActiveDocViewer(doc, ctx) {
    if (!doc) {
      return `
        <div style="padding: 3rem; text-align: center; color: var(--text-dim);">
          Select a document on the left to preview, edit Obsidian <code>.md</code> notes, inspect Excel/PowerPoint tables, or open 2D PDF drawings.
        </div>
      `;
    }

    const headerHtml = `
      <div style="display: flex; justify-content: space-between; align-items: flex-start; flex-wrap: wrap; gap: 0.75rem; padding-bottom: 0.85rem; border-bottom: 1px solid var(--border-color); margin-bottom: 1rem;">
        <div>
          <div style="display: flex; align-items: center; gap: 0.5rem; margin-bottom: 0.25rem; flex-wrap: wrap;">
            <span class="doc-ext-badge ${esc(doc.ext)}">${esc(doc.ext)}</span>
            <h3 style="margin: 0; font-size: 1.15rem;">${esc(doc.title)}</h3>
            <span class="badge badge-outline">${esc(doc.part)}</span>
          </div>
          <div style="font-size: 0.78rem; color: var(--text-dim);">
            Path: <code>${esc(doc.rel_path)}</code> &bull; Size: ${doc.size_kb || 0} KB &bull; Updated: ${esc(doc.updated_at || "—")}
          </div>
        </div>
        <div style="display: flex; gap: 0.45rem; flex-wrap: wrap;">
          ${doc.ext === "md" && ctx.isEditor ? `<button type="button" class="btn-action" id="btnToggleEditMd">Edit Note</button>` : ""}
          <button type="button" class="btn-action" id="btnDownloadDocOriginal">Download .${esc(doc.ext)}</button>
          ${ctx.isEditor ? `<button type="button" class="btn-action danger" id="btnDeleteHubDoc">Remove</button>` : ""}
        </div>
      </div>
    `;

    if (doc.ext === "md") {
      return `
        ${headerHtml}
        <div id="mdViewContainer" class="markdown-body" style="font-size: 0.92rem; line-height: 1.65;">
          ${renderObsidianMarkdown(doc.md_content || "", ctx.docsManifest, ctx.renderMarkdown)}
        </div>
        <div id="mdEditContainer" style="display: none;">
          <div class="form-group">
            <label for="mdEditTextarea">Obsidian Markdown (.md)</label>
            <textarea id="mdEditTextarea" class="form-textarea" style="min-height: 380px; font-family: monospace;">${esc(doc.md_content || "")}</textarea>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 0.5rem;">
            <button type="button" class="btn-secondary" id="btnCancelEditMd">Cancel</button>
            <button type="button" class="btn-primary" id="btnSaveEditMd">Save &amp; Commit Note</button>
          </div>
        </div>
      `;
    }

    if (doc.ext === "xlsx") {
      const preview = doc.xlsx_preview || {};
      const sheetNames = Object.keys(preview);
      const activeSheet = (ctx.activeXlsxSheet[doc.id] && preview[ctx.activeXlsxSheet[doc.id]])
        ? ctx.activeXlsxSheet[doc.id]
        : (sheetNames[0] || null);
      const rows = activeSheet ? (preview[activeSheet] || []) : [];
      const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);

      return `
        ${headerHtml}
        ${sheetNames.length ? `
          <div class="xlsx-sheet-tabs">
            ${sheetNames.map((sn) => `
              <button type="button" class="changelog-pill ${sn === activeSheet ? "active" : ""}" onclick="window.selectXlsxSheet('${esc(doc.id)}', '${esc(sn)}')">${esc(sn)}</button>
            `).join("")}
          </div>
          <div class="xlsx-grid-wrap">
            <table class="xlsx-grid-table">
              <thead>
                <tr>
                  <th>#</th>
                  ${Array.from({ length: maxCols }, (_, ci) => `<th>${colIdxToLetter(ci)}</th>`).join("")}
                </tr>
              </thead>
              <tbody>
                ${rows.map((r, ri) => `
                  <tr>
                    <td style="color: var(--text-dim); font-family: monospace;">${ri + 1}</td>
                    ${Array.from({ length: maxCols }, (_, ci) => `<td title="${esc(r[ci] !== undefined ? r[ci] : "")}">${esc(r[ci] !== undefined ? r[ci] : "")}</td>`).join("")}
                  </tr>
                `).join("")}
              </tbody>
            </table>
          </div>
        ` : `<p style="color: var(--text-dim);">No sheet preview cached. Click Download .xlsx to open the original workbook.</p>`}
      `;
    }

    if (doc.ext === "pptx") {
      const slides = doc.pptx_slides || [];
      if (!slides.length) {
        return `${headerHtml}<p style="color: var(--text-dim);">No slide data indexed for this PowerPoint file.</p>`;
      }
      let curIdx = ctx.activePptxSlide[doc.id] || 0;
      if (curIdx < 0 || curIdx >= slides.length) curIdx = 0;
      const sl = slides[curIdx];

      return `
        ${headerHtml}
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.85rem; flex-wrap: wrap; gap: 0.5rem;">
          <div style="display: flex; gap: 0.4rem; align-items: center;">
            <button type="button" class="btn-action" onclick="window.selectPptxSlide('${esc(doc.id)}', ${Math.max(0, curIdx - 1)})" ${curIdx === 0 ? "disabled" : ""}>&larr; Prev</button>
            <span class="mono" style="font-size: 0.84rem;">Slide ${curIdx + 1} / ${slides.length}</span>
            <button type="button" class="btn-action" onclick="window.selectPptxSlide('${esc(doc.id)}', ${Math.min(slides.length - 1, curIdx + 1)})" ${curIdx >= slides.length - 1 ? "disabled" : ""}>Next &rarr;</button>
          </div>
          <select class="form-input" style="width: auto; max-width: 280px; font-size: 0.8rem;" onchange="window.selectPptxSlide('${esc(doc.id)}', parseInt(this.value, 10))">
            ${slides.map((s, idx) => `<option value="${idx}" ${idx === curIdx ? "selected" : ""}>Slide ${s.slide}: ${esc(s.title).slice(0, 55)}</option>`).join("")}
          </select>
        </div>
        <div class="pptx-slide-card">
          <h4 style="font-size: 1.05rem; margin-bottom: 0.75rem; color: #ffffff;">${esc(sl.title)}</h4>
          ${sl.bullets && sl.bullets.length ? `
            <ul style="margin-left: 1.25rem; margin-bottom: 1rem; font-size: 0.88rem; color: var(--text-muted); line-height: 1.55;">
              ${sl.bullets.map((b) => `<li>${esc(b)}</li>`).join("")}
            </ul>
          ` : ""}
          ${sl.tables && sl.tables.length ? sl.tables.map((tbl) => `
            <div class="card-table-wrapper" style="margin-top: 0.75rem;">
              <table class="styled-table">
                <thead>
                  <tr>${(tbl[0] || []).map((h) => `<th>${esc(h)}</th>`).join("")}</tr>
                </thead>
                <tbody>
                  ${tbl.slice(1).map((row) => `<tr>${row.map((c) => `<td>${esc(c)}</td>`).join("")}</tr>`).join("")}
                </tbody>
              </table>
            </div>
          `).join("") : ""}
        </div>
      `;
    }

    if (doc.ext === "pdf") {
      return `
        ${headerHtml}
        <div style="display: flex; align-items: center; gap: 0.6rem; margin-bottom: 0.75rem; flex-wrap: wrap;">
          <span style="font-size: 0.82rem; color: var(--text-muted);">Pages: ${doc.pdf_pages || "—"}</span>
          <label style="font-size: 0.82rem; color: var(--text-muted);">
            Jump to Page:
            <input type="number" min="1" id="pdfJumpPageInput" class="form-input" style="width: 75px; display: inline-block; padding: 0.2rem 0.45rem; margin-left: 0.3rem;" value="1">
          </label>
          <button type="button" class="btn-action" id="btnJumpPdfPage">Go</button>
        </div>
        <div id="pdfViewerContainer">
          <div style="padding: 2rem; text-align: center; color: var(--text-muted);">Decrypting PDF into browser memory...</div>
        </div>
      `;
    }

    return `${headerHtml}<p style="color: var(--text-dim);">Unsupported preview format.</p>`;
  }

  function renderPartDocsPanel(partName, ctx) {
    const isOemPart = Boolean(ctx.isOemPart || partName === "OEM");
    const partDocs = (ctx.docsManifest || []).filter((d) => d.part === partName || (isOemPart && d.part === "OEM"));
    const selectedDoc = partDocs.find((d) => d.id === ctx.activeDocId) || partDocs[0] || null;
    if (selectedDoc) ctx.setActiveDocId(selectedDoc.id);

    return `
      <div class="inline-tab-card" style="margin-bottom: 1rem;">
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.75rem;">
          <div>
            <h3 style="font-size: 1.05rem; margin-bottom: 0.15rem;">${esc(partName)} Native Documents &amp; Obsidian Notes</h3>
            <p style="font-size: 0.8rem; color: var(--text-muted);">Native <code>.md</code>, <code>.xlsx</code>, <code>.pptx</code>, and <code>.pdf</code> files synced with your local vault.</p>
          </div>
          ${ctx.isEditor ? `
            <div style="display: flex; gap: 0.5rem; flex-wrap: wrap;">
              <button type="button" class="btn-action" onclick="window.openNewMdModal('${esc(partName)}')">+ New Obsidian Note (.md)</button>
              <button type="button" class="btn-browse-file" onclick="document.getElementById('fileInpDocDrop_${esc(partName)}').click()">Upload .md / .xlsx / .pptx / .pdf</button>
              <input type="file" id="fileInpDocDrop_${esc(partName)}" accept=".md,.xlsx,.pptx,.pdf" multiple style="display: none;">
            </div>
          ` : ""}
        </div>
      </div>

      <div class="docs-hub-layout">
        <div class="docs-list-panel">
          ${partDocs.length ? partDocs.map((d) => `
            <div class="doc-item-card ${selectedDoc && d.id === selectedDoc.id ? "active" : ""}" onclick="window.selectHubDoc('${esc(d.id)}')">
              <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.4rem; margin-bottom: 0.25rem;">
                <span class="doc-ext-badge ${esc(d.ext)}">${esc(d.ext)}</span>
                <span style="font-size: 0.72rem; color: var(--text-dim);">${d.size_kb || 0} KB</span>
              </div>
              <div style="font-size: 0.84rem; font-weight: 600; color: var(--text-main);">${esc(d.title)}</div>
            </div>
          `).join("") : `<div style="padding: 1.5rem; text-align: center; font-size: 0.82rem; color: var(--text-dim);">No native documents attached to ${esc(partName)} yet.</div>`}
        </div>
        <div class="doc-viewer-panel">
          ${renderActiveDocViewer(selectedDoc, ctx)}
        </div>
      </div>
    `;
  }

  function renderDocsHubView(ctx) {
    const docs = ctx.docsManifest || [];
    const partNames = ["ALL", ...Array.from(new Set(docs.map((d) => d.part))).sort()];
    const catNames = [
      { id: "ALL", label: "All Formats" },
      { id: "md", label: "Obsidian Notes (.md)" },
      { id: "xlsx", label: "Calculation Sheets (.xlsx)" },
      { id: "pptx", label: "FEM Presentations (.pptx)" },
      { id: "pdf", label: "2D Drawings & PDFs (.pdf)" }
    ];

    const filtered = docs.filter((d) => {
      if (ctx.partFilter !== "ALL" && d.part !== ctx.partFilter) return false;
      if (ctx.catFilter !== "ALL" && d.ext !== ctx.catFilter) return false;
      if (ctx.searchQuery) {
        const q = ctx.searchQuery.toLowerCase();
        const hay = `${d.title} ${d.filename} ${d.part} ${d.md_content || ""}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });

    const selectedDoc = filtered.find((d) => d.id === ctx.activeDocId) || filtered[0] || null;
    if (selectedDoc) ctx.setActiveDocId(selectedDoc.id);

    return `
      <div class="page-header">
        <div>
          <h1 class="page-title">Documentation Hub</h1>
          <p class="page-subtitle">Native File Vault (.md Obsidian, .xlsx Excel, .pptx Slides, .pdf 2D Drawings) &bull; ${docs.length} Files</p>
        </div>
        <div class="header-actions">
          ${ctx.isEditor ? `
            <button type="button" class="btn-action" onclick="window.openNewMdModal('UP_01')">+ New Obsidian Note (.md)</button>
            <button type="button" class="btn-primary" onclick="document.getElementById('fileInpHubDropGlobal').click()">Upload Files</button>
            <input type="file" id="fileInpHubDropGlobal" accept=".md,.xlsx,.pptx,.pdf" multiple style="display: none;">
          ` : ""}
        </div>
      </div>

      ${ctx.isEditor ? `
        <div id="docsGlobalDropzone" class="paste-action-bar paste-zone-box" style="margin-bottom: 1rem;">
          <span class="paste-ready-badge">Drag &amp; Drop Native Files</span>
          <span class="paste-hint-text">Drop <code>.md</code>, <code>.xlsx</code>, <code>.pptx</code>, or <code>.pdf</code> files to add them directly to your encrypted Hub &amp; Obsidian Vault</span>
        </div>
      ` : ""}

      <div class="changelog-controls" style="margin-bottom: 1rem; display: flex; flex-wrap: wrap; gap: 0.75rem; align-items: center;">
        <div class="changelog-filter-group">
          ${catNames.map((c) => `
            <button type="button" class="changelog-pill ${ctx.catFilter === c.id ? "active" : ""}" onclick="window.setDocsCatFilter('${c.id}')">${c.label}</button>
          `).join("")}
        </div>
        <div style="display: flex; gap: 0.5rem; margin-left: auto; align-items: center;">
          <select class="form-input" style="width: auto; font-size: 0.82rem;" onchange="window.setDocsPartFilter(this.value)">
            ${partNames.map((pn) => `<option value="${esc(pn)}" ${ctx.partFilter === pn ? "selected" : ""}>${pn === "ALL" ? "All Parts" : esc(pn)}</option>`).join("")}
          </select>
          <input type="text" id="docsHubSearchInput" class="form-input" style="width: 210px; font-size: 0.82rem;" placeholder="Filter docs..." value="${esc(ctx.searchQuery || "")}">
        </div>
      </div>

      <div class="docs-hub-layout">
        <div class="docs-list-panel">
          ${filtered.length ? filtered.map((d) => `
            <div class="doc-item-card ${selectedDoc && d.id === selectedDoc.id ? "active" : ""}" onclick="window.selectHubDoc('${esc(d.id)}')">
              <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.4rem; margin-bottom: 0.25rem;">
                <span class="doc-ext-badge ${esc(d.ext)}">${esc(d.ext)}</span>
                <span class="tag">${esc(d.part)}</span>
              </div>
              <div style="font-size: 0.85rem; font-weight: 600; color: var(--text-main);">${esc(d.title)}</div>
              <div style="font-size: 0.72rem; color: var(--text-dim); margin-top: 2px;">${d.size_kb || 0} KB &bull; ${esc(d.updated_at || "")}</div>
            </div>
          `).join("") : `<div style="padding: 2rem; text-align: center; color: var(--text-dim);">No documents match your filter.</div>`}
        </div>
        <div class="doc-viewer-panel">
          ${renderActiveDocViewer(selectedDoc, ctx)}
        </div>
      </div>
    `;
  }

  function attachActiveDocViewerListeners(doc, ctx) {
    if (!doc) return;

    if (doc.ext === "pdf") {
      const container = document.getElementById("pdfViewerContainer");
      const loadPdfIntoFrame = async (pageNum = 1) => {
        if (!container) return;
        try {
          const blobInfo = await ensureDocBlobUrl(doc);
          const srcUrl = blobInfo ? `${blobInfo.url}#page=${pageNum}&view=FitH` : `../${doc.rel_path}#page=${pageNum}&view=FitH`;
          container.innerHTML = `<iframe src="${srcUrl}" class="pdf-viewer-frame" title="${esc(doc.title)}"></iframe>`;
        } catch (err) {
          container.innerHTML = `<div style="padding: 2rem; color: var(--delta-red);">Could not load PDF: ${esc(err.message)}</div>`;
        }
      };
      loadPdfIntoFrame(1);
      const btnJump = document.getElementById("btnJumpPdfPage");
      if (btnJump) {
        btnJump.onclick = () => {
          const pVal = parseInt(document.getElementById("pdfJumpPageInput")?.value || "1", 10) || 1;
          loadPdfIntoFrame(pVal);
        };
      }
    }

    const btnDl = document.getElementById("btnDownloadDocOriginal");
    if (btnDl) {
      btnDl.onclick = async () => {
        if (doc.ext === "md") {
          const blob = new Blob([doc.md_content || ""], { type: "text/markdown;charset=utf-8" });
          const a = document.createElement("a");
          a.href = URL.createObjectURL(blob);
          a.download = doc.filename || `${doc.title}.md`;
          a.click();
          return;
        }
        try {
          const blobInfo = await ensureDocBlobUrl(doc);
          if (blobInfo) {
            const a = document.createElement("a");
            a.href = blobInfo.url;
            a.download = blobInfo.filename;
            a.click();
            return;
          }
          if (doc.ext === "xlsx" && doc.xlsx_preview && typeof root.XLSX !== "undefined") {
            const wb = root.XLSX.utils.book_new();
            Object.entries(doc.xlsx_preview).forEach(([sname, rows]) => {
              const ws = root.XLSX.utils.aoa_to_sheet(rows);
              root.XLSX.utils.book_append_sheet(wb, ws, sname.slice(0, 31));
            });
            root.XLSX.writeFile(wb, doc.filename || `${doc.title}.xlsx`);
            return;
          }
          // Fallback to relative local path (for >8 MB local PPTX files)
          const a = document.createElement("a");
          a.href = `../${doc.rel_path}`;
          a.download = doc.filename || doc.title;
          a.click();
        } catch (err) {
          alert("Download error: " + err.message);
        }
      };
    }

    const btnToggleEdit = document.getElementById("btnToggleEditMd");
    const btnCancelEdit = document.getElementById("btnCancelEditMd");
    const btnSaveMd = document.getElementById("btnSaveEditMd");
    if (btnToggleEdit) {
      btnToggleEdit.onclick = () => {
        document.getElementById("mdViewContainer").style.display = "none";
        document.getElementById("mdEditContainer").style.display = "block";
      };
    }
    if (btnCancelEdit) {
      btnCancelEdit.onclick = () => {
        document.getElementById("mdEditContainer").style.display = "none";
        document.getElementById("mdViewContainer").style.display = "block";
      };
    }
    if (btnSaveMd) {
      btnSaveMd.onclick = async () => {
        const nextText = document.getElementById("mdEditTextarea").value;
        doc.md_content = nextText;
        doc.updated_at = new Date().toISOString().replace("T", " ").slice(0, 19);
        doc.size_kb = Number((new Blob([nextText]).size / 1024).toFixed(2));
        btnSaveMd.disabled = true;
        btnSaveMd.textContent = "Saving...";
        try {
          await root.DTCloud.commitFile("data/docs_manifest.json", ctx.docsManifest, `Update note ${doc.filename}`);
          ctx.showToast(`Saved ${doc.filename}`);
          ctx.refresh();
        } catch (e) {
          btnSaveMd.disabled = false;
          btnSaveMd.textContent = "Save & Commit Note";
          alert("Error saving note: " + e.message);
        }
      };
    }

    const btnDel = document.getElementById("btnDeleteHubDoc");
    if (btnDel) {
      btnDel.onclick = async () => {
        if (!confirm(`Remove '${doc.filename}' from Hub manifest?`)) return;
        const idx = ctx.docsManifest.findIndex((d) => d.id === doc.id);
        if (idx >= 0) {
          ctx.docsManifest.splice(idx, 1);
          try {
            await root.DTCloud.commitFile("data/docs_manifest.json", ctx.docsManifest, `Remove doc ${doc.filename}`);
            ctx.setActiveDocId(null);
            ctx.refresh();
          } catch (e) {
            alert("Error removing doc: " + e.message);
          }
        }
      };
    }
  }

  async function ingestUploadedDocFiles(files, targetPart, ctx) {
    if (!files || !files.length) return;
    const part = targetPart && targetPart !== "ALL" ? targetPart : "ALL";
    const sub = part.startsWith("UP_") ? "UP" : (part.startsWith("HB_") ? "HB" : (part === "TD" ? "GB" : (part === "OEM" ? "Other" : "General")));
    const folder = sub === "UP" ? `01_Upright_Assembly/${part}` : (sub === "HB" ? `02_Hub_Assembly/${part}` : (sub === "Other" ? "03_OEM_Bearings_Seals_Fasteners" : "00_General"));

    const batchFiles = [];
    const catMap = {
      md: "Obsidian Notes (.md)",
      xlsx: "Calculation Sheets (.xlsx)",
      pptx: "FEM Presentations (.pptx)",
      pdf: "2D Drawings & PDFs (.pdf)"
    };

    for (const file of Array.from(files)) {
      const fname = file.name;
      const ext = (fname.split(".").pop() || "").toLowerCase();
      if (!catMap[ext]) {
        ctx.showToast(`Unsupported format: ${fname}`);
        continue;
      }
      const docId = `${part}__${fname}`.replace(/[^a-zA-Z0-9._-]+/g, "_");
      const entry = {
        id: docId,
        title: fname.replace(/\.[^.]+$/, "").replace(/_/g, " "),
        filename: fname,
        part,
        subassembly: sub,
        category: catMap[ext],
        ext,
        rel_path: `docs/${folder}/${fname}`,
        updated_at: new Date().toISOString().replace("T", " ").slice(0, 19),
        size_kb: Number((file.size / 1024).toFixed(2)),
        md_content: null,
        pptx_slides: null,
        xlsx_preview: null,
        pdf_pages: null,
        blob_path: null
      };

      const buf = await file.arrayBuffer();
      if (ext === "md") {
        entry.md_content = new TextDecoder().decode(new Uint8Array(buf));
      } else if (ext === "xlsx") {
        if (typeof root.XLSX !== "undefined") {
          const wb = root.XLSX.read(buf, { type: "array" });
          const preview = {};
          wb.SheetNames.slice(0, 10).forEach((sn) => {
            const aoa = root.XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, defval: "" });
            preview[sn] = aoa.slice(0, 120).map((r) => r.slice(0, 20));
          });
          entry.xlsx_preview = preview;
        }
        if (file.size <= 8 * 1024 * 1024) {
          const bytes = new Uint8Array(buf);
          let bin = "";
          for (let i = 0; i < bytes.byteLength; i += 0x8000) {
            bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
          }
          const blobPath = `data/docs_blobs/${docId}.json`;
          batchFiles.push({
            path: blobPath,
            json: { filename: fname, mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", b64: btoa(bin) }
          });
          entry.blob_path = blobPath;
        }
      } else if (ext === "pptx") {
        entry.pptx_slides = await parsePptxBuffer(buf);
      } else if (ext === "pdf") {
        if (file.size <= 8 * 1024 * 1024) {
          const bytes = new Uint8Array(buf);
          let bin = "";
          for (let i = 0; i < bytes.byteLength; i += 0x8000) {
            bin += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
          }
          const blobPath = `data/docs_blobs/${docId}.json`;
          batchFiles.push({
            path: blobPath,
            json: { filename: fname, mime: "application/pdf", b64: btoa(bin) }
          });
          entry.blob_path = blobPath;
        } else {
          ctx.showToast(`${fname} > 8 MB: metadata indexed locally only.`);
        }
      }

      const existIdx = ctx.docsManifest.findIndex((d) => d.id === docId);
      if (existIdx >= 0) ctx.docsManifest[existIdx] = entry;
      else ctx.docsManifest.push(entry);
      ctx.setActiveDocId(docId);
    }

    batchFiles.push({ path: "data/docs_manifest.json", json: ctx.docsManifest });
    await root.DTCloud.commitBatch(batchFiles, `Upload ${files.length} native document(s) to Docs Hub`, (msg) => {
      ctx.showToast(msg, 2500);
    });
    blobUrlCache.clear();
    ctx.showToast("Documents committed to encrypted Hub!");
    ctx.refresh();
  }

  function openGlobalSearchModal(elModalContainer, ctx) {
    elModalContainer.innerHTML = `
      <div class="modal-overlay open" id="modalGlobalSearch">
        <div class="modal-box modal-lg">
          <div class="modal-header">
            <h2 class="modal-title">Global Engineering Search (Ctrl+K)</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <div class="form-group">
            <input type="text" id="globalSpotlightInput" class="form-input" placeholder="Search parts, versions, Obsidian .md notes, FEA, ISO fits, requirements..." autofocus>
          </div>
          <div id="globalSpotlightResults" style="max-height: 420px; overflow-y: auto; display: flex; flex-direction: column; gap: 0.45rem;"></div>
        </div>
      </div>
    `;

    const inp = document.getElementById("globalSpotlightInput");
    const resEl = document.getElementById("globalSpotlightResults");

    const runSearch = (rawQ) => {
      const q = (rawQ || "").trim().toLowerCase();
      const hits = [];
      if (!q) {
        resEl.innerHTML = `<div style="padding: 1.5rem; text-align: center; color: var(--text-dim); font-size: 0.85rem;">Type keywords (e.g. <code>HMSA10</code>, <code>spline</code>, <code>Pugsley</code>, <code>UP_01</code>, <code>v7.0.3</code>, <code>206 Nm</code>)...</div>`;
        return;
      }

      // 1. Search Docs Manifest (.md, .pptx, .xlsx, .pdf)
      (ctx.docsManifest || []).forEach((d) => {
        const slideTxt = (d.pptx_slides || []).map((s) => `${s.title} ${(s.bullets || []).join(" ")}`).join(" ");
        const sheetTxt = d.xlsx_preview ? JSON.stringify(d.xlsx_preview) : "";
        const hay = `${d.title} ${d.filename} ${d.part} ${d.md_content || ""} ${slideTxt} ${sheetTxt}`.toLowerCase();
        if (hay.includes(q)) {
          hits.push({
            kind: `DOC (.${d.ext})`,
            title: `${d.part} — ${d.title}`,
            sub: d.rel_path,
            action: () => { window.closeModal(); ctx.openDoc(d.id); }
          });
        }
      });

      // 2. Search Part Iterations
      (ctx.partsData || []).forEach((p) => {
        const hay = `${p["Part Name"]} ${p.Version} ${p.Description || ""} ${p.Specifications || ""} ${p.Justification || ""} ${p["Tolerancing Data"] || ""}`.toLowerCase();
        if (hay.includes(q)) {
          hits.push({
            kind: "ITERATION",
            title: `${p["Part Name"]} v${p.Version} (${parseFloat(p["Weight (g)"] || 0).toFixed(1)} g)`,
            sub: (p.Description || "").slice(0, 95),
            action: () => { window.closeModal(); ctx.openPartVersion(p["Part Name"], p.Version); }
          });
        }
      });

      // 3. Search Requirements
      (ctx.requirementsData || []).forEach((r) => {
        const hay = `${r.ID} ${r.Requirement} ${r.Explanation || ""} ${r["Related Parts"] || ""}`.toLowerCase();
        if (hay.includes(q)) {
          hits.push({
            kind: "REQ",
            title: `${r.ID}: ${(r.Requirement || "").slice(0, 75)}`,
            sub: `Related: ${r["Related Parts"] || "—"}`,
            action: () => { window.closeModal(); ctx.openRequirements(); }
          });
        }
      });

      const top = hits.slice(0, 30);
      if (!top.length) {
        resEl.innerHTML = `<div style="padding: 1.5rem; text-align: center; color: var(--text-dim);">No matches found for "${esc(rawQ)}".</div>`;
        return;
      }

      resEl.innerHTML = top.map((h, idx) => `
        <div class="search-result-item" data-hit="${idx}">
          <div>
            <div style="font-size: 0.86rem; font-weight: 600; color: var(--text-main);">${esc(h.title)}</div>
            <div style="font-size: 0.76rem; color: var(--text-dim);">${esc(h.sub)}</div>
          </div>
          <span class="tag">${esc(h.kind)}</span>
        </div>
      `).join("");

      resEl.querySelectorAll(".search-result-item").forEach((el) => {
        el.onclick = () => {
          const i = parseInt(el.getAttribute("data-hit"), 10);
          if (top[i]) top[i].action();
        };
      });
    };

    runSearch("");
    inp.addEventListener("input", (e) => runSearch(e.target.value));
    setTimeout(() => inp.focus(), 50);
  }

  // =========================================================================
  // 4. 2D TECHNICAL DRAWINGS, ISO 286 FITS & GD&T CENTER
  // =========================================================================
  const ISO_DIAM_RANGES = [
    [6, 10], [10, 18], [18, 30], [30, 50], [50, 80], [80, 120], [120, 180]
  ];
  // Deviations in micrometers [upper, lower]
  const ISO_TABLE = {
    H7:  [[15,0],   [18,0],   [21,0],   [25,0],   [30,0],   [35,0],   [40,0]],
    H8:  [[22,0],   [27,0],   [33,0],   [39,0],   [46,0],   [54,0],   [63,0]],
    H9:  [[36,0],   [43,0],   [52,0],   [62,0],   [74,0],   [87,0],   [100,0]],
    H11: [[90,0],   [110,0],  [130,0],  [160,0],  [190,0],  [220,0],  [250,0]],
    F7:  [[28,13],  [34,16],  [41,20],  [50,25],  [60,30],  [71,36],  [83,43]],
    G7:  [[20,5],   [24,6],   [28,7],   [34,9],   [40,10],  [47,12],  [54,14]],
    P7:  [[-9,-24], [-11,-29],[-14,-35],[-17,-42],[-21,-51],[-24,-59],[-28,-68]],
    h6:  [[0,-9],   [0,-11],  [0,-13],  [0,-16],  [0,-19],  [0,-22],  [0,-25]],
    h9:  [[0,-36],  [0,-43],  [0,-52],  [0,-62],  [0,-74],  [0,-87],  [0,-100]],
    k6:  [[10,1],   [12,1],   [15,2],   [18,2],   [21,2],   [25,3],   [28,3]],
    m6:  [[15,6],   [18,7],   [21,8],   [25,9],   [30,11],  [35,13],  [40,15]],
    g6:  [[-5,-14], [-6,-17], [-7,-20], [-9,-25], [-10,-29],[-12,-34],[-14,-39]]
  };

  function computeIsoFitInfo(nominalStr, fitStr) {
    const nomMatch = String(nominalStr || "").replace(",", ".").match(/(\d+(?:\.\d+)?)/);
    if (!nomMatch) return "—";
    const d = parseFloat(nomMatch[1]);
    let bIdx = ISO_DIAM_RANGES.findIndex(([lo, hi]) => d > lo && d <= hi);
    if (d === 6) bIdx = 0;
    if (bIdx < 0) return "Out of range";

    const tokens = String(fitStr || "").match(/\b([FGHPhkmg]{1,2}\d{1,2})\b/g);
    if (!tokens || !tokens.length) return "—";
    const parts = [];
    tokens.forEach((tok) => {
      if (ISO_TABLE[tok]) {
        const [es, ei] = ISO_TABLE[tok][bIdx];
        parts.push(`${tok}: ${es >= 0 ? "+" + es : es} / ${ei >= 0 ? "+" + ei : ei} µm`);
      }
    });
    return parts.length ? parts.join(" | ") : "—";
  }

  function getGdtPresetRows(presetKey, partName) {
    const isHub = String(partName).startsWith("HB");
    if (presetKey === "bearing") {
      return isHub ? [
        { "Interface / Feature": "Motor-Side Bearing 61815-Y Outer Seat", "Nominal (mm)": "95", "Fit / Tolerance": "P7", "Roughness / Notes": "Ra 1.6 | Runout <= 0.015 A-B | R0.5 max corner" },
        { "Interface / Feature": "Rim-Side Bearing 61816-Y Outer Seat", "Nominal (mm)": "100", "Fit / Tolerance": "P7", "Roughness / Notes": "Ra 1.6 | Runout <= 0.015 A-B | R0.5 max corner" }
      ] : [
        { "Interface / Feature": "Motor-Side Bearing 61815-Y Inner Seat", "Nominal (mm)": "75", "Fit / Tolerance": "h6", "Roughness / Notes": "Ra 0.8 | Perp/Runout <= 0.02 A | R0.5 max corner" },
        { "Interface / Feature": "Rim-Side Bearing 61816-Y Inner Seat", "Nominal (mm)": "80", "Fit / Tolerance": "h6", "Roughness / Notes": "Ra 0.8 | Perp/Runout <= 0.02 A | R0.5 max corner" }
      ];
    }
    if (presetKey === "oring") {
      return [
        { "Interface / Feature": "Static O-Ring Groove (Parker / Trelleborg)", "Nominal (mm)": "96", "Fit / Tolerance": "h9 / H9 (+0.1/0 depth)", "Roughness / Notes": "Detail 2:1 | 2x R0.3 +/-0.2 bottom | Ra 1.6 | 15-20 deg lead-in chamfer" }
      ];
    }
    if (presetKey === "helicoil") {
      return [
        { "Interface / Feature": "Threaded Inserts in Al 7075-T6 (Caliper / Motor)", "Nominal (mm)": "M5 / M6", "Fit / Tolerance": "STI 6H + Helicoil 1.5D", "Roughness / Notes": "Thread callout + min tap depth; countersink 120 deg" }
      ];
    }
    if (presetKey === "datum") {
      return [
        { "Interface / Feature": "Datum A / B Bearing Coaxiality & Shoulder Runout", "Nominal (mm)": "80", "Fit / Tolerance": "Runout <= 0.01 mm A-B", "Roughness / Notes": "General ISO 2768-mK | General Ra 3.2 | Al 7075-T6" }
      ];
    }
    if (presetKey === "seal") {
      return [
        { "Interface / Feature": "SKF Radial Oil Seal Housing (85x100x9 HMSA10 V)", "Nominal (mm)": "100", "Fit / Tolerance": "H8", "Roughness / Notes": "Ra 1.6 | 15 deg assembly lead-in chamfer" }
      ];
    }
    return [];
  }

  function getAuditChecklistState(partName) {
    try {
      const raw = localStorage.getItem(`fst16_2d_audit_${partName}`);
      return raw ? JSON.parse(raw) : {};
    } catch (e) {
      return {};
    }
  }

  function renderGdtWorkspace(partName, evalRow, ctx) {
    const tolRaw = evalRow["Tolerancing Data"];
    let records = [];
    try {
      if (typeof tolRaw === "string" && tolRaw.trim()) records = JSON.parse(tolRaw) || [];
      else if (Array.isArray(tolRaw)) records = tolRaw;
    } catch (e) {}

    const partPdfs = (ctx.docsManifest || []).filter((d) => d.ext === "pdf" && d.part === partName);
    const hasSplitPdf = Boolean(ctx.showDrawingSplit && partPdfs.length);

    const auditItems = [
      { id: "iso2768", label: "General Tolerance ISO 2768-mK & Ra 3.2 stated" },
      { id: "material", label: "Material & Temper (Al 7075-T6 / USIDUR 400) specified" },
      { id: "bearings", label: "Bearing seats P7 / h6 & corner radii R0.5 max checked" },
      { id: "oring", label: "O-ring grooves 2:1/5:1 detail view, R0.3, Ra 1.6, 15°-20° chamfer" },
      { id: "helicoil", label: "All aluminum threads specify Helicoil STI tap & depth" },
      { id: "nooverdim", label: "Functional dimension chains closed (no redundant over-dim)" }
    ];
    const auditState = getAuditChecklistState(partName);

    return `
      <div class="inline-tab-card" style="margin-bottom: 1rem;">
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.75rem; margin-bottom: 0.75rem;">
          <div>
            <h3 style="font-size: 1.05rem; margin-bottom: 0.15rem;">2D Technical Drawings, ISO 286 Fits &amp; GD&amp;T</h3>
            <p style="font-size: 0.8rem; color: var(--text-muted);">Standard tolerances per FST Technical Drawing rules (automatically computes ISO 286 limits in &mu;m).</p>
          </div>
          <div style="display: flex; gap: 0.5rem; flex-wrap: wrap;">
            ${partPdfs.length ? `<button type="button" class="btn-action" id="btnToggleGdtPdf">${ctx.showDrawingSplit ? "Hide 2D Drawing PDF" : `Show 2D Drawing PDF (${partPdfs.length})`}</button>` : ""}
            ${ctx.isEditor ? `<button type="button" class="btn-primary" onclick="window.openTolerancesModal('${esc(partName)}')">Edit GD&amp;T Table</button>` : ""}
          </div>
        </div>

        <div class="gdt-split-layout ${hasSplitPdf ? "with-pdf" : ""}">
          <div>
            <div class="card-table-wrapper">
              <table class="styled-table">
                <thead>
                  <tr>
                    <th>Interface / Feature</th>
                    <th>Nominal (mm)</th>
                    <th>Fit / Tolerance</th>
                    <th>ISO Limits <span style="text-transform: none;">(&mu;m)</span></th>
                    <th>Roughness / Notes</th>
                  </tr>
                </thead>
                <tbody>
                  ${records.length ? records.map((r) => {
                    const feat = r["Interface / Feature"] || r["Interface / Elemento"] || "—";
                    const nom = r["Nominal (mm)"] || "—";
                    const fit = r["Fit / Tolerance"] || r["Ajuste / Tolerância"] || "—";
                    const isoLim = computeIsoFitInfo(nom, fit);
                    const notes = r["Roughness / Notes"] || r["Rugosidade / Notas"] || "—";
                    return `
                      <tr>
                        <td><strong>${esc(feat)}</strong></td>
                        <td class="mono">${esc(nom)}</td>
                        <td class="mono">${esc(fit)}</td>
                        <td class="mono" style="color: #93c5fd; font-size: 0.78rem;">${esc(isoLim)}</td>
                        <td style="color: var(--text-muted); font-size: 0.82rem;">${esc(notes)}</td>
                      </tr>
                    `;
                  }).join("") : `
                    <tr><td colspan="5" style="text-align: center; color: var(--text-dim);">No GD&amp;T specifications added yet. Click "Edit GD&amp;T Table" to use FST 1-click presets.</td></tr>
                  `}
                </tbody>
              </table>
            </div>

            <div style="margin-top: 1.25rem;">
              <strong style="font-size: 0.88rem;">Pre-CNC SolidWorks 2D Audit Checklist</strong>
              <div class="checklist-grid">
                ${auditItems.map((it) => `
                  <label class="checklist-item">
                    <input type="checkbox" ${auditState[it.id] ? "checked" : ""} onchange="window.toggleGdtAuditItem('${esc(partName)}', '${it.id}', this.checked)">
                    <span>${esc(it.label)}</span>
                  </label>
                `).join("")}
              </div>
            </div>
          </div>

          ${hasSplitPdf ? `
            <div>
              <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.5rem;">
                <strong style="font-size: 0.86rem;">2D Drawing Preview: ${esc(partPdfs[0].title)}</strong>
                <button type="button" class="btn-action" onclick="window.openHubDocById('${esc(partPdfs[0].id)}')">Open Full in Docs Hub</button>
              </div>
              <div id="gdtSplitPdfContainer">
                <div style="padding: 2rem; text-align: center; color: var(--text-muted);">Loading 2D Drawing PDF...</div>
              </div>
            </div>
          ` : ""}
        </div>
      </div>
    `;
  }

  root.DTHub = {
    renderVaultLockScreen,
    renderVaultSettingsSection,
    encryptAllRemoteData,
    parseStructuredIterDesc,
    formatStructuredIterDesc,
    renderStructuredDescriptionHtml,
    renderTimelineWorkbench,
    attachTimelineListeners,
    renderPartDocsPanel,
    renderDocsHubView,
    attachActiveDocViewerListeners,
    ingestUploadedDocFiles,
    openGlobalSearchModal,
    computeIsoFitInfo,
    getGdtPresetRows,
    renderGdtWorkspace,
    ensureDocBlobUrl
  };
})(window);
