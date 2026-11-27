/**
 * app.js
 * Main application script for FST 16 Drivetrain Tracker Web Portal.
 * 24/7 web application on GitHub Pages with two-tier access, multi-image gallery,
 * SheetJS Excel export, and complete feature parity.
 */
(function () {
  "use strict";

  // State
  let partsData = [];
  let assembliesData = [];
  let requirementsData = [];
  let trashData = [];
  let docsManifest = [];

  let currentView = "assembly"; // 'assembly', 'requirements', 'changelog', 'docs', 'trash', or part name (e.g. 'UP_01')
  let currentPartName = null;
  let selectedEvalVersion = null;
  let selectedRefVersion = null;
  let selectedEvalAssVersion = null;
  let selectedRefAssVersion = null;
  let activeGalleryIndex = 0;
  let reqActiveTab = "list"; // 'list' or 'diagrams'
  let activeFeaLc = "LC1";
  let activePartTab = "tabOverview";
  let newIterLcImages = {};
  let editIterLcImages = {};
  let newIterSchematics = [];
  let editIterSchematics = null;
  let editStagedPartVer = null;
  let activePasteTarget = "fea"; // 'fea' or 'schematic'
  let feaCompareMode = "side"; // 'side' or 'flip'
  let feaFlipShowRef = false;
  let hasUnsavedChanges = false;
  let newIterDraft = { part: null, weight: "", desc: "", specs: "", stiff: {} };

  // Post-design Hub State
  let isVaultEncryptedRemote = false;
  let docsPartFilter = "ALL";
  let docsCatFilter = "ALL";
  let docsSearchQuery = "";
  let activeDocId = null;
  let activeXlsxSheet = {};
  let activePptxSlide = {};
  let timelineSelectedVer = {};
  let timelineCompareVer = {};
  let timelineFilterMode = "all";
  let timelinePendingSaves = false;
  let gdtShowDrawingSplit = false;

  // DOM Elements
  const elSidebarNav = document.getElementById("sidebarNav");
  const elContentArea = document.getElementById("contentArea");
  const elUserRoleBar = document.getElementById("userRoleBar");
  const elBtnOpenSync = document.getElementById("btnOpenSync");
  const elModalContainer = document.getElementById("modalContainer");

  window.toggleMobileSidebar = function (forceState) {
    const sb = document.querySelector(".sidebar");
    const bd = document.getElementById("sidebarBackdrop");
    if (!sb) return;
    const isOpen = forceState !== undefined ? forceState : !sb.classList.contains("open");
    sb.classList.toggle("open", isOpen);
    if (bd) bd.classList.toggle("open", isOpen);
  };

  window.markUnsaved = function (state = true) {
    hasUnsavedChanges = state;
    ["btnSaveNewIterInline", "btnSaveEditIterInline"].forEach((id) => {
      const btn = document.getElementById(id);
      if (btn) btn.classList.toggle("unsaved-pulse", state);
    });
  };

  // Helper: Two-tier permissions
  function isEditor() {
    return window.DTCloud && window.DTCloud.isConfigured();
  }

  // In-memory cache for instant preview of uploaded/pasted images
  const localImageCache = new Map();

  function formatImageSrc(val) {
    if (!val) return "";
    const s = String(val).trim();
    if (s.startsWith("data:") || s.startsWith("http:") || s.startsWith("https:") || s.startsWith("blob:")) {
      return s;
    }
    const clean = s.replace(/\\/g, "/");
    const cleanPath = clean.startsWith("/") ? clean.slice(1) : (clean.startsWith("../") ? clean.slice(3) : clean);

    if (localImageCache.has(cleanPath)) {
      return localImageCache.get(cleanPath);
    }
    return `../${cleanPath}`;
  }

  window.handleImageFallback = function (imgEl, rawPath) {
    if (!imgEl) return;
    const p = rawPath || imgEl.getAttribute("data-rawpath") || imgEl.getAttribute("src");
    if (!p) return;
    const s = String(p).trim();
    if (s.startsWith("data:") || s.startsWith("http:") || s.startsWith("https:") || s.startsWith("blob:")) {
      return;
    }
    const clean = s.replace(/\\/g, "/");
    const cleanPath = clean.startsWith("/") ? clean.slice(1) : (clean.startsWith("../") ? clean.slice(3) : clean);

    if (localImageCache.has(cleanPath)) {
      imgEl.src = localImageCache.get(cleanPath);
      return;
    }
    const remoteRaw = `https://raw.githubusercontent.com/diogoribeir07/fst16-drivetrain/main/${cleanPath}`;
    if (imgEl.src !== remoteRaw) {
      imgEl.src = remoteRaw;
      return;
    }
    imgEl.style.opacity = "0.5";
  };

  // Multi-image schema helpers
  function parseImagePaths(val) {
    if (!val) return [];
    if (Array.isArray(val)) {
      return val.filter(Boolean).map(s => String(s).trim().replace(/\\/g, "/"));
    }
    const s = String(val).trim();
    if (!s || s === "null" || s === "nan" || s === "[]") return [];
    if (s.startsWith("[") && s.endsWith("]")) {
      try {
        const parsed = JSON.parse(s);
        if (Array.isArray(parsed)) {
          return parsed.filter(Boolean).map(x => String(x).trim().replace(/\\/g, "/"));
        }
      } catch (e) {}
    }
    return [s.replace(/\\/g, "/")];
  }

  function formatImagePaths(arr) {
    if (!arr || !arr.length) return null;
    const clean = arr.map(x => String(x).trim().replace(/\\/g, "/")).filter(Boolean);
    if (!clean.length) return null;
    if (clean.length === 1) return clean[0];
    return JSON.stringify(clean);
  }

  // Version formatting helper
  function formatVersion(v) {
    if (!v) return "";
    const str = String(v).trim();
    if (str.startsWith("v") || str.startsWith("V") || str.startsWith("FST") || str.startsWith("OEM")) {
      return str;
    }
    return `v${str}`;
  }

  // Client-side downscaling for image uploads (max 1920x1080)
  function downscaleImage(fileOrDataUrl, maxW = 1920, maxH = 1080) {
    return new Promise((resolve, reject) => {
      const img = new Image();
      img.onload = () => {
        let w = img.width;
        let h = img.height;
        if (w > maxW || h > maxH) {
          const ratio = Math.min(maxW / w, maxH / h);
          w = Math.round(w * ratio);
          h = Math.round(h * ratio);
        }
        const canvas = document.createElement("canvas");
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext("2d");
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL("image/png"));
      };
      img.onerror = reject;

      if (typeof fileOrDataUrl === "string") {
        img.src = fileOrDataUrl;
      } else {
        const reader = new FileReader();
        reader.onload = (e) => (img.src = e.target.result);
        reader.onerror = reject;
        reader.readAsDataURL(fileOrDataUrl);
      }
    });
  }

  // Toast notification helper
  function showToast(message, duration = 3500) {
    const existing = document.getElementById("ocrToastNotification");
    if (existing) existing.remove();

    const toast = document.createElement("div");
    toast.id = "ocrToastNotification";
    toast.className = "ocr-toast";
    toast.innerHTML = `<span>${message}</span>`;
    document.body.appendChild(toast);

    setTimeout(() => {
      toast.style.opacity = "0";
      toast.style.transform = "translateY(20px)";
      setTimeout(() => toast.remove(), 300);
    }, duration);
  }

  // Central FEA configuration per part
  function getPartFeaConfig(partName) {
    if (partName === "HB_01") {
      return {
        isFea: true,
        decimals: 5,
        step: "0.00001",
        lcs: ["LC1", "LC2", "LC3", "LC4", "LC5", "LC6", "LC7", "LC8", "LC9"],
        descMap: {
          LC1: "Pure Braking",
          LC2: "Pure Acceleration",
          LC3: "Pure Cornering",
          LC4: "Braking + Cornering 1",
          LC5: "Braking + Cornering 2",
          LC6: "Acceleration + Cornering 1",
          LC7: "Acceleration + Cornering 2",
          LC8: "1kN Fy",
          LC9: "-1kN Fy"
        }
      };
    }
    if (partName === "UP_01" || partName === "UP_01R") {
      return {
        isFea: true,
        decimals: 4,
        step: "0.0001",
        lcs: ["LC1", "LC2", "LC3", "LC4", "LC5", "LC6", "LC7", "LC8", "LC9"],
        descMap: {
          LC1: "Pure Braking",
          LC2: "Pure Acceleration",
          LC3: "Pure Cornering",
          LC4: "Braking + Cornering 1",
          LC5: "Braking + Cornering 2",
          LC6: "Acceleration + Cornering 1",
          LC7: "Acceleration + Cornering 2",
          LC8: "1kN Fy",
          LC9: "-1kN Fy"
        }
      };
    }
    if (partName === "UP_05") {
      return {
        isFea: true,
        decimals: 5,
        step: "0.00001",
        lcs: ["LC1", "LC2", "LC3", "LC4", "LC5", "LC6"],
        descMap: {
          LC1: "Compression",
          LC2: "Traction",
          LC3: "Full Down",
          LC4: "Full Up",
          LC5: "Full Rear",
          LC6: "Full Front"
        }
      };
    }
    return null;
  }

  // Preprocess image on canvas and run OCR via Tesseract.js
  async function extractNtopFeaFromImage(fileOrDataUrl, targetPart) {
    if (typeof Tesseract === "undefined") {
      showToast("OCR Error: Tesseract.js library not loaded.");
      return { detectedLc: null, detectedDisp: null, fullImage: null };
    }

    showToast("Analyzing FEA screenshot with OCR...", 6000);

    return new Promise((resolve) => {
      const img = new Image();
      img.onload = async () => {
        try {
          const w = img.width;
          const h = img.height;

          // Crop top-right legend (w * 0.60 to w, and 0.12 to 0.75 * h)
          const cropX = Math.floor(w * 0.60);
          const cropY = Math.floor(h * 0.12);
          const cropW = w - cropX;
          const cropH = Math.floor(h * 0.85);

          const canvas = document.createElement("canvas");
          const scale = 2.5;
          canvas.width = Math.round(cropW * scale);
          canvas.height = Math.round(cropH * scale);
          const ctx = canvas.getContext("2d");

          // Draw cropped & scaled region
          ctx.drawImage(img, cropX, cropY, cropW, cropH, 0, 0, canvas.width, canvas.height);

          // Invert & suppress nTop input box borders (gray < 115 -> white 255)
          const imgData = ctx.getImageData(0, 0, canvas.width, canvas.height);
          const d = imgData.data;
          for (let i = 0; i < d.length; i += 4) {
            const gray = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
            let finalVal;
            if (gray < 115) {
              finalVal = 255;
            } else {
              const inv = 255 - gray;
              finalVal = Math.min(255, Math.max(0, (inv - 128) * 2.0 + 100));
            }
            d[i] = finalVal;
            d[i + 1] = finalVal;
            d[i + 2] = finalVal;
          }
          ctx.putImageData(imgData, 0, 0);

          // Run OCR recognition
          const res = await Tesseract.recognize(canvas, "eng");
          const text = (res && res.data && res.data.text) ? res.data.text : "";
          console.log("OCR Recognized Text:\n", text);

          // Match Load Case keywords
          const cleanText = text.replace(/[\u2010-\u2015\u2212\uFE58\uFE63\uFF0D]/g, "-");
          const lines = cleanText.split("\n").map(l => l.trim()).filter(Boolean);
          const firstLines = lines.slice(0, 8).join(" ").toLowerCase();
          const nospace = firstLines.replace(/[\s_]/g, "");

          let detectedLc = null;

          // 0. Dedicated UP_05 matchers
          if (targetPart === "UP_05") {
            if (firstLines.includes("compress") || nospace.includes("compression")) {
              detectedLc = "LC1";
            } else if (firstLines.includes("tract") || nospace.includes("traction")) {
              detectedLc = "LC2";
            } else if (firstLines.includes("down") || nospace.includes("fulldown")) {
              detectedLc = "LC3";
            } else if (firstLines.includes("up") || nospace.includes("fullup")) {
              detectedLc = "LC4";
            } else if (firstLines.includes("rear") || nospace.includes("fullrear")) {
              detectedLc = "LC5";
            } else if (firstLines.includes("front") || nospace.includes("fullfront")) {
              detectedLc = "LC6";
            }
          }

          // 1. Direct explicit LC tag (e.g. "LC5", "LoadCase8", "Load Case 9")
          const mDirect = firstLines.match(/\b(?:lc|load\s*case)\s*([1-9])\b/i);
          if (mDirect) {
            const num = parseInt(mDirect[1], 10);
            if (targetPart !== "UP_05" || num <= 6) {
              detectedLc = `LC${num}`;
            }
          }

          // 2. Unit Lateral Load Cases (LC8: 1kN Fy, LC9: -1kN Fy)
          if (!detectedLc) {
            const isNeg = /(?:^|\s)-+\s*(?:1|1\.0|i)\s*k?n\b/i.test(firstLines) ||
                          /(?:^|\s)-+\s*fy\b/i.test(firstLines) ||
                          nospace.includes("-1kn") ||
                          nospace.includes("-ikn") ||
                          nospace.includes("-1.0kn") ||
                          nospace.includes("loadcase9") ||
                          nospace.includes("lc9") ||
                          nospace.includes("result2") ||
                          nospace.includes("res2") ||
                          nospace.includes("-fy") ||
                          nospace.includes("-1knfy");

            const isPos = /(?:^|[^\-])\b(?:1|1\.0|i)\s*k?n\b/i.test(firstLines) ||
                          /(?:^|[^\-])\bfy\b/i.test(firstLines) ||
                          nospace.includes("1kn") ||
                          nospace.includes("ikn") ||
                          nospace.includes("1.0kn") ||
                          nospace.includes("loadcase8") ||
                          nospace.includes("lc8") ||
                          nospace.includes("result1") ||
                          nospace.includes("res1") ||
                          nospace.includes("1knfy") ||
                          nospace.includes("+fy");

            if (isNeg) {
              detectedLc = "LC9";
            } else if (isPos) {
              detectedLc = "LC8";
            }
          }

          // 3. Pure modes (LC1, LC2, LC3)
          if (!detectedLc) {
            if (firstLines.includes("pure") && firstLines.includes("brak")) {
              detectedLc = "LC1";
            } else if (firstLines.includes("pure") && firstLines.includes("acc")) {
              detectedLc = "LC2";
            } else if (firstLines.includes("pure") && (firstLines.includes("corn") || firstLines.includes("com"))) {
              detectedLc = "LC3";
            }
          }

          // 4. Braking + Cornering (LC4 vs LC5)
          if (!detectedLc) {
            const isBc = (firstLines.includes("brak") && (firstLines.includes("corn") || firstLines.includes("com"))) ||
                         nospace.includes("b+c") || /\bb\+c\b|\bb\s*\+\s*c\b/i.test(firstLines);
            if (isBc) {
              const has2 = /(?:cornering|comering|b\+c|bc)\s*[\(:[\]\-]*(?:[2\?zZ]|two|case\s*5)/i.test(firstLines) ||
                           nospace.includes("cornering2") || nospace.includes("cornering?") || nospace.includes("corneringz") ||
                           nospace.includes("comering2") || nospace.includes("comering?") ||
                           nospace.includes("bc2") || nospace.includes("b+c2") || nospace.includes("case5") || nospace.includes("lc5");

              const has1 = /(?:cornering|comering|b\+c|bc)\s*[\(:[\]\-]*(?:[1l\|!iI]|one|case\s*4)/i.test(firstLines) ||
                           nospace.includes("cornering1") || nospace.includes("corneringl") || nospace.includes("cornering|") ||
                           nospace.includes("comering1") || nospace.includes("comeringl") ||
                           nospace.includes("bc1") || nospace.includes("b+c1") || nospace.includes("case4") || nospace.includes("lc4");

              if (has2 && !has1) {
                detectedLc = "LC5";
              } else if (has1 && !has2) {
                detectedLc = "LC4";
              } else {
                let titleLine = "";
                for (const l of lines.slice(0, 5)) {
                  const ll = l.toLowerCase();
                  if (ll.includes("brak") || ll.includes("b+c") || ll.includes("corn")) {
                    titleLine += " " + ll;
                  }
                }
                if (/[2\?zZ]|\(2\)/i.test(titleLine)) {
                  detectedLc = "LC5";
                } else {
                  detectedLc = "LC4";
                }
              }
            }
          }

          // 5. Acceleration + Cornering (LC6 vs LC7)
          if (!detectedLc) {
            const isAc = (firstLines.includes("acc") && (firstLines.includes("corn") || firstLines.includes("com"))) ||
                         nospace.includes("a+c") || /\ba\+c\b|\ba\s*\+\s*c\b/i.test(firstLines);
            if (isAc) {
              const has2 = /(?:cornering|comering|a\+c)\s*[\(:[\]\-]*(?:[2\?zZ]|two|case\s*7)/i.test(firstLines) ||
                           nospace.includes("cornering2") || nospace.includes("cornering?") || nospace.includes("corneringz") ||
                           nospace.includes("comering2") || nospace.includes("comering?") ||
                           nospace.includes("ac2") || nospace.includes("a+c2") || nospace.includes("case7") || nospace.includes("lc7");

              const has1 = /(?:cornering|comering|a\+c)\s*[\(:[\]\-]*(?:[1l\|!iI]|one|case\s*6)/i.test(firstLines) ||
                           nospace.includes("cornering1") || nospace.includes("corneringl") || nospace.includes("cornering|") ||
                           nospace.includes("comering1") || nospace.includes("comeringl") ||
                           nospace.includes("ac1") || nospace.includes("a+c1") || nospace.includes("case6") || nospace.includes("lc6");

              if (has2 && !has1) {
                detectedLc = "LC7";
              } else if (has1 && !has2) {
                detectedLc = "LC6";
              } else {
                let titleLine = "";
                for (const l of lines.slice(0, 5)) {
                  const ll = l.toLowerCase();
                  if (ll.includes("acc") || ll.includes("a+c") || ll.includes("corn")) {
                    titleLine += " " + ll;
                  }
                }
                if (/[2\?zZ]|\(2\)/i.test(titleLine)) {
                  detectedLc = "LC7";
                } else {
                  detectedLc = "LC6";
                }
              }
            }
          }

          // Extract scientific notation or decimal displacement numbers
          const nums = [];
          const sciRegex = /([1-9Il|!])[.,\-]?(\d{3,5})\s*(?:e\s*[\-+]|[\+&]|\s*-\s*)[0Oo]([0-4Il|])/gi;
          let match;
          while ((match = sciRegex.exec(cleanText)) !== null) {
            const leadDig = /[Il|!]/.test(match[1]) ? "1" : match[1];
            const expDig = /[Il|]/.test(match[3]) ? "1" : match[3];
            const mant = parseFloat(leadDig + "." + match[2]);
            const exp = parseInt(expDig, 10);
            const val = mant * Math.pow(10, -exp);
            if (val > 1e-7 && val < 100) {
              nums.push(val);
            }
          }

          if (!nums.length) {
            const decRegex = /\b0\.(\d{3,5})\b/g;
            while ((match = decRegex.exec(cleanText)) !== null) {
              const val = parseFloat(match[0]);
              if (val > 1e-7) nums.push(val);
            }
          }

          // Reconstruct true 6/6 colorbar maximum using nTop's 6-interval linear scale law
          function resolveNtopColorbarMax(extractedNums) {
            if (!extractedNums || !extractedNums.length) return null;
            const unique = [];
            extractedNums.forEach((v) => {
              if (!unique.some((u) => Math.abs(u - v) / Math.max(u, v) < 1e-4)) {
                unique.push(v);
              }
            });
            unique.sort((a, b) => b - a);
            if (unique.length === 1) return unique[0];

            // Compute candidate unit steps from consecutive differences
            const diffs = [];
            for (let i = 0; i < unique.length - 1; i++) {
              const dStep = unique[i] - unique[i + 1];
              if (dStep > 1e-7) diffs.push(dStep);
            }
            // Find consensus unit step
            let bestStep = null;
            let bestScore = 0;
            const candidates = [...diffs, unique[unique.length - 1]];
            for (const cand of candidates) {
              const matchedTicks = unique.filter((v) => {
                const k = Math.round(v / cand);
                return k >= 1 && k <= 6 && Math.abs(v / cand - k) < 0.04;
              });
              if (matchedTicks.length > bestScore || (matchedTicks.length === bestScore && bestStep && cand < bestStep)) {
                bestScore = matchedTicks.length;
                bestStep = cand;
              }
            }

            if (bestStep && bestScore >= 3) {
              let sumStep = 0;
              let countStep = 0;
              let tick6Direct = null;
              for (const v of unique) {
                const k = Math.round(v / bestStep);
                if (k >= 1 && k <= 6 && Math.abs(v / bestStep - k) < 0.04) {
                  sumStep += v / k;
                  countStep++;
                  if (k === 6 && tick6Direct === null) {
                    tick6Direct = v;
                  }
                }
              }
              if (tick6Direct !== null) {
                return tick6Direct;
              }
              if (countStep > 0) {
                return 6 * (sumStep / countStep);
              }
            }
            return unique[0];
          }

          let detectedDisp = null;
          const feaCfg = getPartFeaConfig(targetPart);
          const partDecimals = feaCfg ? feaCfg.decimals : 4;

          if (nums.length) {
            const rawMax = resolveNtopColorbarMax(nums);
            const factor = Math.pow(10, partDecimals);
            detectedDisp = Math.round(rawMax * factor) / factor;
          }
          // Full image as compressed data URL for saving as LC contour
          const fullCanvas = document.createElement("canvas");
          const maxDim = 1200;
          let outW = w;
          let outH = h;
          if (w > maxDim || h > maxDim) {
            const r = Math.min(maxDim / w, maxDim / h);
            outW = Math.round(w * r);
            outH = Math.round(h * r);
          }
          fullCanvas.width = outW;
          fullCanvas.height = outH;
          const fullCtx = fullCanvas.getContext("2d");
          fullCtx.drawImage(img, 0, 0, outW, outH);
          const fullDataUrl = fullCanvas.toDataURL("image/png");

          if (detectedLc && detectedDisp !== null) {
            showToast(`Detected ${detectedLc}: ${detectedDisp.toFixed(partDecimals)} mm`);
          } else if (detectedDisp !== null) {
            showToast(`Detected displacement: ${detectedDisp.toFixed(partDecimals)} mm`);
          } else if (detectedLc) {
            showToast(`Detected ${detectedLc}, but could not read displacement scale.`);
          }

          resolve({ detectedLc, detectedDisp, fullImage: fullDataUrl });
        } catch (err) {
          console.error("OCR Exception:", err);
          showToast("OCR processing failed: " + err.message);
          resolve({ detectedLc: null, detectedDisp: null, fullImage: null });
        }
      };
      img.onerror = () => {
        showToast("Error loading image for OCR.");
        resolve({ detectedLc: null, detectedDisp: null, fullImage: null });
      };

      if (typeof fileOrDataUrl === "string") {
        img.src = fileOrDataUrl;
      } else {
        const reader = new FileReader();
        reader.onload = (e) => (img.src = e.target.result);
        reader.onerror = () => resolve({ detectedLc: null, detectedDisp: null, fullImage: null });
        reader.readAsDataURL(fileOrDataUrl);
      }
    });
  }

  // Handle OCR from pasted or dropped image
  async function handleFeaScreenshotPasted(fileOrDataUrl, targetPart, mode = "new") {
    const res = await extractNtopFeaFromImage(fileOrDataUrl, targetPart);
    const feaCfg = getPartFeaConfig(targetPart);
    const partDecimals = feaCfg ? feaCfg.decimals : 4;

    if (res.detectedLc && res.detectedDisp !== null) {
      const formattedVal = res.detectedDisp.toFixed(partDecimals);
      const inpId = mode === "new" ? `newLC_${res.detectedLc}` : `editLC_${res.detectedLc}`;
      const inp = document.getElementById(inpId);
      if (inp) {
        inp.value = formattedVal;
        inp.style.transition = "border-color 0.25s ease, background-color 0.25s ease, box-shadow 0.25s ease";
        inp.style.borderColor = "var(--delta-green)";
        inp.style.backgroundColor = "rgba(34, 197, 94, 0.14)";
        inp.style.boxShadow = "0 0 0 2px rgba(34, 197, 94, 0.22)";
        setTimeout(() => {
          inp.style.borderColor = "";
          inp.style.backgroundColor = "";
          inp.style.boxShadow = "";
        }, 1800);
      }

      if (mode === "new") {
        newIterLcImages[res.detectedLc] = res.fullImage;
        newIterDraft.stiff[res.detectedLc] = formattedVal;
      } else {
        editIterLcImages[res.detectedLc] = res.fullImage;
      }

      const badgeId = `${mode}_badge_${res.detectedLc}`;
      const badge = document.getElementById(badgeId);
      if (badge) {
        badge.style.display = "inline-flex";
        badge.setAttribute("data-imgsrc", res.fullImage);
        badge.textContent = "Attached";
      }
      window.markUnsaved(true);
      window.updateLiveFormTelemetry(targetPart, mode);
    } else if (res.detectedDisp !== null) {
      showToast(`Detected ${res.detectedDisp.toFixed(partDecimals)} mm. Enter into target LC.`);
    } else if (!res.detectedLc && res.fullImage) {
      showToast("No FEA legend detected — staging as CAD schematic...");
      await window.stageSchematicFiles([res.fullImage], mode);
    }
  }

  // Client-side Markdown and KaTeX math renderer
  function renderMarkdown(md) {
    if (!md) return "";
    let str = String(md);

    // 1. Extract and protect Display Math: $$ ... $$
    const mathBlocks = [];
    str = str.replace(/\$\$([\s\S]*?)\$\$/g, (match, expr) => {
      let rendered = "";
      if (typeof katex !== "undefined" && katex.renderToString) {
        try {
          rendered = katex.renderToString(expr.trim(), { displayMode: true, throwOnError: false });
        } catch (e) {
          rendered = '<div class="katex-display-error">$$' + expr + '$$</div>';
        }
      } else {
        rendered = '<div class="katex-display-raw">$$' + expr + '$$</div>';
      }
      const token = '@@MATHBLOCK_' + mathBlocks.length + '@@';
      mathBlocks.push(rendered);
      return '\n\n' + token + '\n\n';
    });

    // 2. Extract and protect Inline Math: $ ... $ (excluding escaped \$)
    const mathInlines = [];
    str = str.replace(/(^|[^\\])\$([^\$\n]+?)\$/g, (match, prefix, expr) => {
      let rendered = "";
      if (typeof katex !== "undefined" && katex.renderToString) {
        try {
          rendered = katex.renderToString(expr.trim(), { displayMode: false, throwOnError: false });
        } catch (e) {
          rendered = '<span class="katex-inline-error">$' + expr + '$</span>';
        }
      } else {
        rendered = '<span class="katex-inline-raw">$' + expr + '$</span>';
      }
      const token = '@@MATHINLINE_' + mathInlines.length + '@@';
      mathInlines.push(rendered);
      return prefix + token;
    });

    // 3. Parse Markdown with Marked.js (GFM tables, headers, lists)
    let html = "";
    const parseFn = typeof marked === "function" ? marked : (typeof marked !== "undefined" && typeof marked.parse === "function" ? marked.parse.bind(marked) : null);
    if (parseFn) {
      try {
        if (typeof marked.setOptions === "function") {
          marked.setOptions({ gfm: true, breaks: true });
        }
        html = parseFn(str);
      } catch (err) {
        console.warn("Marked parse error, using fallback:", err);
        html = fallbackMarkdown(str);
      }
    } else {
      html = fallbackMarkdown(str);
    }

    // 4. Restore math blocks and inlines
    mathBlocks.forEach((blockHtml, i) => {
      const pRegex = new RegExp('<p>\\s*@@MATHBLOCK_' + i + '@@\\s*<\\/p>', 'g');
      if (pRegex.test(html)) {
        html = html.replace(pRegex, blockHtml);
      } else {
        html = html.replace(new RegExp('@@MATHBLOCK_' + i + '@@', 'g'), blockHtml);
      }
    });
    mathInlines.forEach((inlineHtml, i) => {
      html = html.replace(new RegExp('@@MATHINLINE_' + i + '@@', 'g'), inlineHtml);
    });

    return html;
  }

  function fallbackMarkdown(raw) {
    let out = String(raw)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;");
    out = out.replace(/^###### (.*$)/gim, '<h6 style="margin: 0.5rem 0 0.2rem; font-size: 0.85rem; font-weight: 700; color: var(--text-muted);">$1</h6>');
    out = out.replace(/^##### (.*$)/gim, '<h5 style="margin: 0.6rem 0 0.3rem; font-size: 0.92rem; font-weight: 700; color: var(--text-muted);">$1</h5>');
    out = out.replace(/^#### (.*$)/gim, '<h4 style="margin: 0.8rem 0 0.4rem; font-size: 1.0rem; font-weight: 700; color: var(--text-main);">$1</h4>');
    out = out.replace(/^### (.*$)/gim, '<h3 style="margin: 1rem 0 0.5rem; font-size: 1.1rem; font-weight: 700; color: var(--text-main);">$1</h3>');
    out = out.replace(/^## (.*$)/gim, '<h2 style="margin: 1.2rem 0 0.6rem; font-size: 1.25rem; font-weight: 700; color: var(--text-main);">$1</h2>');
    out = out.replace(/^# (.*$)/gim, '<h1 style="margin: 1.4rem 0 0.7rem; font-size: 1.4rem; font-weight: 700; color: var(--text-main);">$1</h1>');
    out = out.replace(/\*\*(.*?)\*\*/gim, '<strong>$1</strong>');
    out = out.replace(/\*(.*?)\*/gim, '<em>$1</em>');
    out = out.replace(/^[-*]{3,}$/gim, '<hr>');
    out = out.replace(/^(\d+)\.\s+(.*$)/gim, '<div style="margin-left: 1.25rem; margin-bottom: 0.25rem;"><strong>$1.</strong> $2</div>');
    out = out.replace(/^[-*]\s+(.*$)/gim, '<div style="margin-left: 1.25rem; margin-bottom: 0.25rem;">&bull; $1</div>');
    out = out.replace(/\n\n+/g, '<div style="height: 0.5rem;"></div>');
    out = out.replace(/\n/g, '<br>');
    return out;
  }

  // Direct paste from system clipboard via Clipboard API
  window.pasteFeaFromClipboard = async function (targetPart, mode = "new") {
    if (!navigator.clipboard || !navigator.clipboard.read) {
      showToast("Clipboard API unavailable. Please press Ctrl+V directly.");
      return;
    }
    try {
      const items = await navigator.clipboard.read();
      for (const item of items) {
        for (const type of item.types) {
          if (type.startsWith("image/")) {
            const blob = await item.getType(type);
            await handleFeaScreenshotPasted(blob, targetPart, mode);
            return;
          }
        }
      }
      showToast("No screenshot on clipboard. Take a capture (Win+Shift+S) first.");
    } catch (err) {
      console.warn("Clipboard read error:", err);
      showToast("Clipboard access denied. Use Ctrl+V or browse file.");
    }
  };

  window.setPasteTarget = function (target) {
    activePasteTarget = target === "schematic" ? "schematic" : "fea";
    document.querySelectorAll(".paste-zone-box").forEach((el) => {
      const z = el.getAttribute("data-paste-zone");
      el.classList.toggle("active-zone", z === activePasteTarget);
    });
  };

  window.stageSchematicFiles = async function (filesOrUrls, mode = "new") {
    if (!filesOrUrls || !filesOrUrls.length) return;
    const targetArr = mode === "new" ? newIterSchematics : (editIterSchematics || []);
    for (const item of filesOrUrls) {
      const dataUrl = typeof item === "string" && item.startsWith("data:")
        ? item
        : await downscaleImage(item, 1920, 1080);
      if (dataUrl) targetArr.push(dataUrl);
    }
    if (mode === "new") {
      newIterSchematics = targetArr;
    } else {
      editIterSchematics = targetArr;
    }
    window.markUnsaved(true);
    refreshStagedSchematicsDOM(mode);
    showToast(`Staged ${filesOrUrls.length} schematic photo(s)`);
  };

  window.removeStagedSchematic = function (mode, idx) {
    const targetArr = mode === "new" ? newIterSchematics : (editIterSchematics || []);
    if (idx >= 0 && idx < targetArr.length) {
      targetArr.splice(idx, 1);
      window.markUnsaved(true);
      refreshStagedSchematicsDOM(mode);
    }
  };

  function renderStagedSchematicsList(mode) {
    const arr = mode === "new" ? newIterSchematics : (editIterSchematics || []);
    if (!arr.length) {
      return '<p style="font-size: 0.8rem; color: var(--text-dim); margin-top: 0.5rem;">No CAD schematics staged.</p>';
    }
    return `
      <div style="display: flex; gap: 0.75rem; flex-wrap: wrap; align-items: center; margin-top: 0.5rem;">
        ${arr.map((imgP, i) => {
          const src = formatImageSrc(imgP);
          const isNewB64 = String(imgP).startsWith("data:");
          return `
            <div style="position: relative; display: inline-block; background: var(--bg-sidebar); padding: 4px; border-radius: var(--radius-sm); border: 1px solid ${isNewB64 ? "var(--delta-green)" : "var(--border-color)"};">
              <img src="${src}" data-rawpath="${imgP}" onerror="window.handleImageFallback(this, '${imgP}')" style="height: 72px; width: 115px; object-fit: cover; border-radius: 3px; cursor: pointer; display: block;" onclick="window.openLightbox(this.src)">
              <span style="position: absolute; bottom: 6px; left: 6px; font-size: 0.62rem; font-weight: 700; padding: 1px 5px; border-radius: 3px; background: rgba(0,0,0,0.78); color: ${isNewB64 ? "var(--delta-green)" : "var(--text-main)"};">#${i + 1}</span>
              <button type="button" style="position: absolute; top: -6px; right: -6px; background: var(--delta-red); color: #fff; border: 1px solid var(--bg-card); border-radius: 50%; width: 20px; height: 20px; font-size: 11px; font-weight: 700; cursor: pointer; display: flex; align-items: center; justify-content: center;" onclick="window.removeStagedSchematic('${mode}', ${i})" title="Remove photo">x</button>
            </div>
          `;
        }).join("")}
      </div>
    `;
  }

  function refreshStagedSchematicsDOM(mode) {
    const cont = document.getElementById(mode === "new" ? "newSchematicPreview" : "editSchematicPreview");
    if (cont) cont.innerHTML = renderStagedSchematicsList(mode);
  }

  window.pasteSchematicFromClipboard = async function (targetPart, mode = "edit") {
    window.setPasteTarget("schematic");
    if (!navigator.clipboard || !navigator.clipboard.read) {
      showToast("Press Ctrl+V directly to paste without popup.");
      return;
    }
    try {
      const items = await navigator.clipboard.read();
      const blobs = [];
      for (const item of items) {
        for (const type of item.types) {
          if (type.startsWith("image/")) {
            blobs.push(await item.getType(type));
          }
        }
      }
      if (blobs.length) {
        await window.stageSchematicFiles(blobs, mode);
      } else {
        showToast("No image on clipboard. Capture (Win+Shift+S) then press Ctrl+V.");
      }
    } catch (err) {
      showToast("Click this box and press Ctrl+V on your keyboard.");
    }
  };

  // M2: Hover Thumbnail Preview & Click-to-Zoom on Attached LC Badge
  window.showLcThumbPreview = function (evt, badgeEl) {
    if (!badgeEl) return;
    const rawSrc = badgeEl.getAttribute("data-imgsrc");
    if (!rawSrc) return;
    const cleanSrc = formatImageSrc(rawSrc);
    let tip = document.getElementById("lcHoverTooltip");
    if (!tip) {
      tip = document.createElement("div");
      tip.id = "lcHoverTooltip";
      tip.className = "lc-hover-tooltip";
      document.body.appendChild(tip);
    }
    tip.innerHTML = `
      <img src="${cleanSrc}" onerror="window.handleImageFallback(this, '${rawSrc}')">
      <span>Click badge to zoom</span>
    `;
    tip.style.display = "flex";
    const rect = badgeEl.getBoundingClientRect();
    const topPos = Math.max(12, rect.top - 148);
    const leftPos = Math.min(window.innerWidth - 220, Math.max(12, rect.left - 60));
    tip.style.top = `${topPos}px`;
    tip.style.left = `${leftPos}px`;
  };

  window.hideLcThumbPreview = function () {
    const tip = document.getElementById("lcHoverTooltip");
    if (tip) tip.style.display = "none";
  };

  // M1 + M3: Live Delta Telemetry vs Baseline (FST15 (1 body) for UP_01, FST15 for HB_01) & 0/9 LC Progress Bar
  window.updateLiveFormTelemetry = function (partName, mode = "new") {
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    if (!iters.length) return;
    const baseVer = getDefaultBaseline(partName, iters);
    const baseRow = iters.find((p) => String(p.Version) === String(baseVer)) || iters[0];
    const baseWeight = parseFloat(baseRow["Weight (g)"]) || 0;
    let baseStiff = {};
    try {
      if (baseRow["Stiffness Data"]) baseStiff = JSON.parse(baseRow["Stiffness Data"]);
    } catch (e) {}

    const wInp = document.getElementById(mode === "new" ? "newIterWeight" : "editIterWeight");
    const wDeltaEl = document.getElementById(mode === "new" ? "newWeightLiveDelta" : "editWeightLiveDelta");
    if (wInp && wDeltaEl) {
      if (mode === "new") newIterDraft.weight = wInp.value;
      const val = parseFloat(wInp.value);
      if (!isNaN(val) && val > 0 && baseWeight > 0) {
        const diff = val - baseWeight;
        const pct = (diff / baseWeight) * 100;
        const cls = Math.abs(diff) < 1e-6 ? "delta-neutral" : (diff < 0 ? "delta-good" : "delta-bad");
        const sign = diff > 0 ? "+" : "";
        wDeltaEl.className = `live-delta-pill ${cls}`;
        wDeltaEl.textContent = `${sign}${diff.toFixed(1)} g (${sign}${pct.toFixed(1)}% vs ${formatVersion(baseRow.Version)})`;
      } else {
        wDeltaEl.className = "live-delta-pill";
        wDeltaEl.textContent = "";
      }
    }

    const feaCfg = getPartFeaConfig(partName);
    if (!feaCfg) return;
    const lcs = feaCfg.lcs;
    const decimals = feaCfg.decimals;
    const totalLcs = lcs.length;
    let filledCount = 0;

    lcs.forEach((lc) => {
      const inp = document.getElementById(`${mode}LC_${lc}`);
      const dEl = document.getElementById(`${mode}Delta_${lc}`);
      if (!inp) return;
      const raw = inp.value.trim();
      if (mode === "new") newIterDraft.stiff[lc] = raw;
      const val = parseFloat(raw);
      if (raw !== "" && !isNaN(val) && val > 0) {
        filledCount++;
        if (dEl) {
          const bVal = typeof baseStiff[lc] === "object" ? baseStiff[lc].disp : parseFloat(baseStiff[lc] || 0);
          if (bVal > 0) {
            const diff = val - bVal;
            const pct = (diff / bVal) * 100;
            const cls = Math.abs(diff) < 1e-7 ? "delta-neutral" : (diff < 0 ? "delta-good" : "delta-bad");
            const sign = diff > 0 ? "+" : "";
            dEl.className = `live-delta-pill ${cls}`;
            dEl.textContent = `${sign}${diff.toFixed(decimals)} (${sign}${pct.toFixed(1)}%)`;
          } else {
            dEl.textContent = "";
          }
        }
      } else if (dEl) {
        dEl.textContent = "";
      }
    });

    const progFill = document.getElementById(`${mode}LcProgressFill`);
    const progText = document.getElementById(`${mode}LcProgressText`);
    if (progFill && progText) {
      const pct = Math.round((filledCount / totalLcs) * 100);
      progFill.style.width = `${pct}%`;
      progFill.classList.toggle("complete", filledCount === totalLcs);
      progText.textContent = `${filledCount} / ${totalLcs} LCs`;
      progText.style.color = filledCount === totalLcs ? "var(--delta-green)" : "var(--text-muted)";
    }
  };

  // M6: 1-Click Copy Markdown/KaTeX Table with Emerald Flash
  window.copyTableMarkdown = function (btnEl, type, partName) {
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    if (!iters.length) return;
    const evalRow = iters.find((p) => String(p.Version) === String(selectedEvalVersion)) || iters[iters.length - 1];
    const refRow = iters.find((p) => String(p.Version) === String(selectedRefVersion)) || iters[0];
    let md = "";

    if (type === "mass") {
      const ew = parseFloat(evalRow["Weight (g)"]) || 0;
      const rw = parseFloat(refRow["Weight (g)"]) || 0;
      const diff = ew - rw;
      const pct = rw > 0 ? ((diff / rw) * 100).toFixed(1) : "0.0";
      const sign = diff > 0 ? "+" : "";
      md = `| Metric | ${formatVersion(evalRow.Version)} | ${formatVersion(refRow.Version)} | Diff ($\\Delta\\text{ g}$) | $\\Delta\\%$ |\n| :--- | :---: | :---: | :---: | :---: |\n| **Total Weight** | $${ew.toFixed(1)}\\text{ g}$ | $${rw.toFixed(1)}\\text{ g}$ | **$${sign}${diff.toFixed(1)}\\text{ g}$** | **$${sign}${pct}\\%$** |`;
    } else {
      let evalStiff = {}, refStiff = {};
      try {
        if (evalRow["Stiffness Data"]) evalStiff = JSON.parse(evalRow["Stiffness Data"]);
        if (refRow["Stiffness Data"]) refStiff = JSON.parse(refRow["Stiffness Data"]);
      } catch (e) {}
      const feaCfg = getPartFeaConfig(partName) || { decimals: 4, lcs: ["LC1", "LC2", "LC3", "LC4", "LC5", "LC6", "LC7", "LC8", "LC9"], descMap: {} };
      const decimals = feaCfg.decimals;
      const descMap = feaCfg.descMap;
      md = `| Load Case | Description | ${formatVersion(evalRow.Version)} ($\\text{mm}$) | ${formatVersion(refRow.Version)} ($\\text{mm}$) | $\\Delta\\text{ (mm)}$ | $\\Delta\\%$ |\n| :--- | :--- | :---: | :---: | :---: | :---: |\n`;
      feaCfg.lcs.forEach((lc) => {
        const eVal = typeof evalStiff[lc] === "object" ? evalStiff[lc].disp : parseFloat(evalStiff[lc] || 0);
        const rVal = typeof refStiff[lc] === "object" ? refStiff[lc].disp : parseFloat(refStiff[lc] || 0);
        const diff = eVal - rVal;
        const pct = rVal > 0 ? ((diff / rVal) * 100).toFixed(1) : "0.0";
        const sign = diff > 0 ? "+" : "";
        md += `| **${lc}** | ${descMap[lc] || lc} | $${eVal.toFixed(decimals)}$ | $${rVal.toFixed(decimals)}$ | **$${sign}${diff.toFixed(decimals)}$** | **$${sign}${pct}\\%$** |\n`;
      });
    }

    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(md.trim()).then(() => {
        if (btnEl) {
          const orig = btnEl.textContent;
          btnEl.textContent = "Copied!";
          btnEl.classList.add("copied-flash");
          setTimeout(() => {
            btnEl.textContent = orig;
            btnEl.classList.remove("copied-flash");
          }, 1500);
        }
      });
    }
  };

  window.switchToTab = function (tabId) {
    const btn = document.querySelector(`.main-tabs-header .tab-btn[data-tab="${tabId}"]`);
    if (btn) btn.click();
  };

  // URL Hash token auto-configuration
  function processUrlHashToken() {
    const hash = window.location.hash;
    if (hash && hash.includes("setup_token=")) {
      const m = hash.match(/setup_token=([^&]+)/);
      if (m && m[1]) {
        const token = decodeURIComponent(m[1]).trim();
        if (token) {
          window.DTCloud.saveConfig(token);
          // Clean hash from address bar without reloading
          window.history.replaceState(null, "", window.location.pathname + window.location.search);
        }
      }
    }
  }

  // Initialize data loading
  async function init() {
    processUrlHashToken();
    updateRoleIndicator();

    const safeAuxFetch = (p) => window.DTCloud.fetchFile(p).catch((err) => {
      if (err && err.code && err.code.startsWith("VAULT_")) throw err;
      return { data: [] };
    });

    try {
      const [resParts, resAss, resReq, resTrash, resDocs] = await Promise.all([
        window.DTCloud.fetchFile("data/parts.json"),
        safeAuxFetch("data/assemblies.json"),
        safeAuxFetch("data/requirements.json"),
        safeAuxFetch("data/trash.json"),
        safeAuxFetch("data/docs_manifest.json")
      ]);

      partsData = resParts.data || [];
      assembliesData = resAss.data || [];
      requirementsData = resReq.data || [];
      trashData = resTrash.data || [];
      docsManifest = Array.isArray(resDocs.data) ? resDocs.data : [];
      isVaultEncryptedRemote = Boolean(resParts.encrypted);

      buildSidebar();
      renderCurrentView();
    } catch (err) {
      if (err && err.code && err.code.startsWith("VAULT_") && window.DTHub) {
        window.DTHub.renderVaultLockScreen(
          elSidebarNav,
          elContentArea,
          err.code === "VAULT_INVALID_PASSWORD",
          () => init()
        );
        return;
      }
      console.error("Data load error:", err);
      elContentArea.innerHTML = `
        <div style="padding: 2rem; background: var(--bg-card); border-radius: var(--radius-md); border: 1px solid var(--border-color);">
          <h2 style="color: var(--accent-red); margin-bottom: 0.5rem;">Load Error</h2>
          <p style="color: var(--text-muted);">${err.message}</p>
          <button onclick="location.reload()" class="btn-primary" style="margin-top: 1rem;">Retry</button>
        </div>
      `;
    }
  }

  // Update role indicator in footer
  function updateRoleIndicator() {
    if (!elUserRoleBar) return;
    if (isEditor()) {
      elUserRoleBar.innerHTML = `
        <span class="role-pill editor">Editor</span>
        <button id="btnLockEditor" class="role-action-btn">Lock Editor</button>
      `;
      const btnLock = document.getElementById("btnLockEditor");
      if (btnLock) {
        btnLock.onclick = () => {
          window.DTCloud.clearToken();
          updateRoleIndicator();
          buildSidebar();
          renderCurrentView();
        };
      }
    } else {
      elUserRoleBar.innerHTML = `
        <span class="role-pill viewer">Viewer</span>
        <button id="btnLoginEditor" class="role-action-btn">Editor Login</button>
      `;
      const btnLogin = document.getElementById("btnLoginEditor");
      if (btnLogin) {
        btnLogin.onclick = openCloudSettingsModal;
      }
    }
  }

  // Sidebar Builder
  function buildSidebar() {
    const partsBySub = {};
    partsData.forEach((p) => {
      const sub = p.Subassembly || "Other";
      if (!partsBySub[sub]) partsBySub[sub] = new Set();
      partsBySub[sub].add(p["Part Name"]);
    });

    let html = `
      <div class="sidebar-section">
        <button type="button" class="sidebar-search-btn" onclick="window.openGlobalSearch()">
          <span>Search Portal</span>
          <span class="kbd-shortcut">Ctrl+K</span>
        </button>
        <div class="section-label">General</div>
        <div class="nav-item ${currentView === "assembly" ? "active" : ""}" data-view="assembly">
          <span>Wheel Assembly</span>
          <span class="tag">Overview</span>
        </div>
        <div class="nav-item ${currentView === "requirements" ? "active" : ""}" data-view="requirements">
          <span>Requirements</span>
          <span class="tag">${requirementsData.length}</span>
        </div>
        <div class="nav-item ${currentView === "changelog" ? "active" : ""}" data-view="changelog">
          <span>ChangeLog</span>
          <span class="tag">Timeline</span>
        </div>
        <div class="nav-item ${currentView === "docs" ? "active" : ""}" data-view="docs">
          <span>Docs Hub</span>
          <span class="tag">${docsManifest.length}</span>
        </div>
        <div class="nav-item" id="btnExportExcel">
          <span>Export Excel</span>
          <span class="tag">.xlsx</span>
        </div>
        ${isEditor() ? `
        <div class="nav-item ${currentView === "trash" ? "active" : ""}" data-view="trash">
          <span>Recycle Bin</span>
          <span class="tag">${trashData.length}</span>
        </div>
        ` : ""}
      </div>
    `;

    const subOrder = ["UP", "HB", "GB", "Other"];
    const subDisplayNames = {
      "UP": "UP",
      "HB": "HB",
      "GB": "GB",
      "Other": "OTHER"
    };
    const allSubs = Array.from(new Set([...subOrder, ...Object.keys(partsBySub)]));

    allSubs.forEach((sub) => {
      const parts = Array.from(partsBySub[sub] || []).sort();
      if (!parts.length) return;

      const displayName = subDisplayNames[sub] || (sub.toUpperCase ? sub.toUpperCase() : sub);

      html += `
        <div class="sidebar-section">
          <div class="section-label">
            <span>${displayName}</span>
            ${isEditor() ? `<button class="role-action-btn" onclick="window.openNewPartModal('${sub}')">+ Part</button>` : ""}
          </div>
      `;

      parts.forEach((partName) => {
        const isActive = currentView === partName ? "active" : "";
        const iters = partsData.filter((p) => p["Part Name"] === partName);
        const latest = iters[iters.length - 1];
        const vLabel = latest ? formatVersion(latest.Version) : "";

        html += `
          <div class="nav-item ${isActive}" data-view="${partName}">
            <span>${partName}</span>
            <span class="tag">${vLabel}</span>
          </div>
        `;
      });
      html += `</div>`;
    });

    elSidebarNav.innerHTML = html;

    // Attach click events
    elSidebarNav.querySelectorAll(".nav-item[data-view]").forEach((item) => {
      item.addEventListener("click", () => {
        const nextView = item.getAttribute("data-view");
        if (nextView !== currentView) {
          if (hasUnsavedChanges && !confirm("Discard unsaved iteration changes?")) {
            return;
          }
          hasUnsavedChanges = false;
          newIterSchematics = [];
          newIterLcImages = {};
          newIterDraft = { part: null, weight: "", desc: "", specs: "", stiff: {} };
          currentPartName = null;
          selectedEvalVersion = null;
          selectedRefVersion = null;
        }
        currentView = nextView;
        activeGalleryIndex = 0;
        window.toggleMobileSidebar(false);
        buildSidebar();
        renderCurrentView();
      });
    });

    const elBtnExport = document.getElementById("btnExportExcel");
    if (elBtnExport) {
      elBtnExport.addEventListener("click", exportExcelWorkbook);
    }
  }

  // Sanitize cell values so SheetJS never exceeds Excel's 32,767-char limit
  function sanitizeExcelCell(val) {
    if (val === null || val === undefined) return "";
    let str = typeof val === "object" ? JSON.stringify(val) : String(val);
    if (str.includes("data:image")) {
      str = str.replace(/data:image\/[a-zA-Z0-9+.-]+;base64,[A-Za-z0-9+/=]+/g, "[inline-image]");
    }
    if (str.length > 32000) {
      str = str.slice(0, 32000) + "...[truncated]";
    }
    return str;
  }

  // Client-side Excel export using SheetJS (0 seconds)
  function exportExcelWorkbook() {
    if (typeof XLSX === "undefined") {
      alert("SheetJS library not loaded.");
      return;
    }

    try {
      const wb = XLSX.utils.book_new();

      // 1. Parts Sheet
      const cleanParts = partsData.map((p) => ({
        "Subassembly": sanitizeExcelCell(p.Subassembly),
        "Part Name": sanitizeExcelCell(p["Part Name"]),
        "Version": sanitizeExcelCell(p.Version),
        "Date": sanitizeExcelCell(p.Date),
        "Weight (g)": parseFloat(p["Weight (g)"] || 0),
        "Description": sanitizeExcelCell(p.Description),
        "Specifications": sanitizeExcelCell(p.Specifications),
        "Image Path": sanitizeExcelCell(p["Image Path"]),
        "Stiffness Data": sanitizeExcelCell(p["Stiffness Data"]),
        "LC Images": sanitizeExcelCell(p["LC Images"]),
        "Tolerancing Data": sanitizeExcelCell(p["Tolerancing Data"]),
        "Justification": sanitizeExcelCell(p.Justification)
      }));
      const wsParts = XLSX.utils.json_to_sheet(cleanParts);
      XLSX.utils.book_append_sheet(wb, wsParts, "Parts");

      // 2. Assemblies Sheet
      if (assembliesData && assembliesData.length) {
        const cleanAss = assembliesData.map((a) => {
          const out = {};
          for (const [k, v] of Object.entries(a)) {
            out[k] = typeof v === "number" ? v : sanitizeExcelCell(v);
          }
          return out;
        });
        const wsAss = XLSX.utils.json_to_sheet(cleanAss);
        XLSX.utils.book_append_sheet(wb, wsAss, "Assemblies");
      }

      // 3. Requirements Sheet
      if (requirementsData && requirementsData.length) {
        const cleanReqs = requirementsData.map((r) => {
          const out = {};
          for (const [k, v] of Object.entries(r)) {
            out[k] = typeof v === "number" ? v : sanitizeExcelCell(v);
          }
          return out;
        });
        const wsReq = XLSX.utils.json_to_sheet(cleanReqs);
        XLSX.utils.book_append_sheet(wb, wsReq, "Requirements");
      }

      XLSX.writeFile(wb, "FST16_DT_Parts_Export.xlsx");
      showToast("Exported FST16_DT_Parts_Export.xlsx");
    } catch (err) {
      console.error("Excel Export Error:", err);
      alert("Excel Export Error: " + err.message);
    }
  }

  // Render View Router
  function renderCurrentView() {
    if (currentView === "assembly") {
      currentPartName = null;
      renderAssemblyView();
    } else if (currentView === "requirements") {
      currentPartName = null;
      renderRequirementsView();
    } else if (currentView === "changelog") {
      currentPartName = null;
      renderChangelogView();
    } else if (currentView === "docs") {
      currentPartName = null;
      renderDocsHubPage();
    } else if (currentView === "trash") {
      currentPartName = null;
      renderTrashView();
    } else {
      renderPartView(currentView);
    }
  }

  function resolvePartInfo(partKey, verStr) {
    if (!verStr) return { version: "", weight: 0, partName: partKey, subassembly: "-" };
    const vClean = normVer(verStr).toLowerCase();

    // 1. Try custom part matching Part Name === partKey
    const customIters = partsData.filter((p) => p["Part Name"] === partKey);
    if (customIters.length) {
      const matched = customIters.find((p) => normVer(p.Version).toLowerCase() === vClean);
      if (matched) {
        return {
          version: matched.Version,
          weight: parseFloat(matched["Weight (g)"]) || 0,
          partName: partKey,
          subassembly: matched.Subassembly || "Drivetrain",
          description: matched.Description || ""
        };
      }
      return {
        version: verStr,
        weight: 0,
        partName: partKey,
        subassembly: customIters[0].Subassembly || "-"
      };
    }

    // 2. Try OEM part (Bearing / Seal / Other) matching Part Name === verStr
    const oemParts = partsData.filter(
      (p) => (p.Subassembly || "") === "Other" || partKey.includes("Bearing") || partKey.includes("Seal")
    );
    const matchedOem = oemParts.find((p) => normVer(p["Part Name"]).toLowerCase() === vClean);
    if (matchedOem) {
      return {
        version: matchedOem["Part Name"],
        weight: parseFloat(matchedOem["Weight (g)"]) || 0,
        partName: partKey,
        subassembly: "Other",
        description: matchedOem.Description || ""
      };
    }

    return { version: verStr, weight: 0, partName: partKey, subassembly: "-" };
  }

  function renderAssemblyBreakdownRows(config) {
    if (!config || !Object.keys(config).length) {
      return `<tr><td colspan="3" style="color: var(--text-dim); text-align: center;">No parts configured</td></tr>`;
    }
    return Object.keys(config)
      .map((k) => {
        const v = config[k];
        const info = resolvePartInfo(k, v);
        return `
          <tr>
            <td><strong style="color: #ffffff;">${k}</strong></td>
            <td>${formatVersion(v)}</td>
            <td class="mono">${info.weight > 0 ? info.weight.toFixed(1) + " g" : "-"}</td>
          </tr>
        `;
      })
      .join("");
  }

  window.changeAssemblyCompare = function () {
    const elEval = document.getElementById("selectEvalAss");
    const elRef = document.getElementById("selectRefAss");
    if (elEval) selectedEvalAssVersion = elEval.value;
    if (elRef) selectedRefAssVersion = elRef.value;
    renderAssemblyView();
  };

  // 1. Wheel Assembly View
  function renderAssemblyView() {
    if (!assembliesData || !assembliesData.length) {
      let emptyHtml = `
        <div class="page-header">
          <div>
            <h1 class="page-title">Wheel Assembly</h1>
            <p class="page-subtitle">Assembly comparison and subsystem breakdown</p>
          </div>
          <div class="header-actions">
            <button class="btn-action" onclick="window.exportExcelWorkbook()">Export Excel</button>
            ${isEditor() ? `
            <button class="btn-action primary" onclick="window.openManageAssembliesModal()">Manage Assemblies</button>
            <button class="btn-action" onclick="window.openNewPartModal('')">New Part</button>
            ` : ""}
          </div>
        </div>
        <div class="inline-tab-card" style="padding: 2rem; text-align: center;">
          <p style="color: var(--text-muted); margin-bottom: 1rem;">No assemblies configured in tracker.</p>
          ${isEditor() ? `<button class="btn-action primary" onclick="window.createNewAssembly()">Create Assembly</button>` : ""}
        </div>
      `;
      elContentArea.innerHTML = emptyHtml;
      return;
    }

    // Ensure selected versions exist
    if (!selectedEvalAssVersion || !assembliesData.some((a) => a["Assembly Version"] === selectedEvalAssVersion)) {
      selectedEvalAssVersion = assembliesData[0]["Assembly Version"];
    }
    if (!selectedRefAssVersion || !assembliesData.some((a) => a["Assembly Version"] === selectedRefAssVersion)) {
      const fst15Ass = assembliesData.find((a) => (a["Assembly Version"] || "").toUpperCase().includes("FST15"));
      selectedRefAssVersion = fst15Ass ? fst15Ass["Assembly Version"] : assembliesData[assembliesData.length - 1]["Assembly Version"];
    }

    const evalAss = assembliesData.find((a) => a["Assembly Version"] === selectedEvalAssVersion) || assembliesData[0];
    const refAss = assembliesData.find((a) => a["Assembly Version"] === selectedRefAssVersion) || assembliesData[assembliesData.length - 1];

    const evalConfig = parseAssemblyConfig(evalAss["Part Configuration"]);
    const refConfig = parseAssemblyConfig(refAss["Part Configuration"]);

    const standardKeys = [
      { key: "UP_01", label: "Upright Body", sub: "UP" },
      { key: "UP_01R", label: "Rear Upright Body", sub: "UP" },
      { key: "UP_02", label: "Upright Lid", sub: "UP" },
      { key: "UP_03", label: "Front Plate", sub: "UP" },
      { key: "UP_04", label: "Backplate", sub: "UP" },
      { key: "UP_05", label: "Camber Bracket", sub: "UP" },
      { key: "HB_01", label: "Wheel Hub", sub: "HB" },
      { key: "HB_02", label: "Hub Lid", sub: "HB" },
      { key: "HB_07", label: "Ring Spacer", sub: "HB" },
      { key: "TD", label: "Transmission", sub: "TD" },
      { key: "Inner Bearing", label: "Inner Bearing", sub: "Other" },
      { key: "Outer Bearing", label: "Outer Bearing", sub: "Other" },
      { key: "Seal", label: "Shaft Seal", sub: "Other" }
    ];

    const configuredKeys = new Set([...Object.keys(evalConfig), ...Object.keys(refConfig)]);
    const allRows = [];
    standardKeys.forEach((item) => {
      if (configuredKeys.has(item.key)) {
        allRows.push(item);
        configuredKeys.delete(item.key);
      }
    });
    configuredKeys.forEach((k) => {
      allRows.push({ key: k, label: k, sub: "Other" });
    });

    let evalTotalWeight = 0;
    let refTotalWeight = 0;
    const rowComparisons = allRows.map((r) => {
      const ep = resolvePartInfo(r.key, evalConfig[r.key]);
      const rp = resolvePartInfo(r.key, refConfig[r.key]);
      evalTotalWeight += ep.weight;
      refTotalWeight += rp.weight;
      const diff = ep.weight - rp.weight;
      const pct = rp.weight > 0 ? (diff / rp.weight) * 100 : 0;
      return {
        ...r,
        evalPart: ep,
        refPart: rp,
        diff,
        pct
      };
    });

    if (evalTotalWeight === 0 && evalAss["Total Weight (g)"]) {
      evalTotalWeight = parseFloat(evalAss["Total Weight (g)"]) || 0;
    }
    if (refTotalWeight === 0 && refAss["Total Weight (g)"]) {
      refTotalWeight = parseFloat(refAss["Total Weight (g)"]) || 0;
    }

    const totalDiff = evalTotalWeight - refTotalWeight;
    const isTotalZero = Math.abs(totalDiff) < 1e-7;
    const totalDeltaClass = isTotalZero ? "delta-neutral" : (totalDiff <= 0 ? "delta-good" : "delta-bad");

    let html = `
      <div class="page-header">
        <div>
          <h1 class="page-title">Wheel Assembly</h1>
          <p class="page-subtitle">Assembly comparison and subsystem breakdown</p>
        </div>
        <div class="header-actions">
          <button class="btn-action" onclick="window.exportExcelWorkbook()">Export Excel</button>
          ${isEditor() ? `
          <button class="btn-action primary" onclick="window.openManageAssembliesModal()">Manage Assemblies</button>
          <button class="btn-action" onclick="window.openNewPartModal('')">New Part</button>
          ` : ""}
        </div>
      </div>

      <div class="metrics-grid">
        <div class="metric-card">
          <div class="metric-label">Evaluated Assembly</div>
          <div class="metric-value">${evalTotalWeight.toFixed(1)} g</div>
          <div class="metric-sub delta-neutral">${(evalTotalWeight / 1000).toFixed(3)} kg &bull; ${evalAss["Assembly Version"]}</div>
        </div>
        <div class="metric-card">
          <div class="metric-label">Baseline Assembly</div>
          <div class="metric-value">${refTotalWeight.toFixed(1)} g</div>
          <div class="metric-sub delta-neutral">${(refTotalWeight / 1000).toFixed(3)} kg &bull; ${refAss["Assembly Version"]}</div>
        </div>
        <div class="metric-card">
          <div class="metric-label">Assembly Delta</div>
          <div class="metric-value ${totalDeltaClass}">
            ${totalDiff <= 0 ? "" : "+"}${totalDiff.toFixed(1)} g
          </div>
          <div class="metric-sub ${totalDeltaClass}">
            ${refTotalWeight > 0 ? ((totalDiff / refTotalWeight) * 100).toFixed(1) + "%" : "0.0%"} vs Baseline
          </div>
        </div>
      </div>

      <div style="display: flex; gap: 1.5rem; align-items: center; margin-bottom: 1.5rem; flex-wrap: wrap;">
        <label style="font-size: 0.85rem; color: var(--text-muted); font-weight: 600;">
          Evaluate Assembly:
          <select id="selectEvalAss" class="form-input" style="width: auto; display: inline-block; margin-left: 0.5rem;" onchange="window.changeAssemblyCompare()">
            ${assembliesData.map((a) => `<option value="${a["Assembly Version"]}" ${a["Assembly Version"] === evalAss["Assembly Version"] ? "selected" : ""}>${a["Assembly Version"]} (${parseFloat(a["Total Weight (g)"] || 0).toFixed(1)} g)</option>`).join("")}
          </select>
        </label>
        <label style="font-size: 0.85rem; color: var(--text-muted); font-weight: 600;">
          Baseline Assembly:
          <select id="selectRefAss" class="form-input" style="width: auto; display: inline-block; margin-left: 0.5rem;" onchange="window.changeAssemblyCompare()">
            ${assembliesData.map((a) => `<option value="${a["Assembly Version"]}" ${a["Assembly Version"] === refAss["Assembly Version"] ? "selected" : ""}>${a["Assembly Version"]} (${parseFloat(a["Total Weight (g)"] || 0).toFixed(1)} g)</option>`).join("")}
          </select>
        </label>
      </div>

      <h2 style="font-size: 1.1rem; margin-bottom: 0.75rem;">Assembly Comparison</h2>
      <div class="card-table-wrapper">
        <table class="styled-table">
          <thead>
            <tr>
              <th>Subsystem / Part</th>
              <th>${evalAss["Assembly Version"]}</th>
              <th>${refAss["Assembly Version"]}</th>
              <th>Diff (g)</th>
              <th>%</th>
            </tr>
          </thead>
          <tbody>
    `;

    rowComparisons.forEach((r) => {
      const isCustom = partsData.some((p) => p["Part Name"] === r.key);
      const isDiffZero = Math.abs(r.diff) < 1e-7;
      const diffClass = isDiffZero ? "delta-neutral" : (r.diff <= 0 ? "delta-good" : "delta-bad");
      const navClick = isCustom ? `style="cursor: pointer;" onclick="window.navigateToPart('${r.key}')"` : "";

      let pctLabel = "--";
      if (r.refPart.weight > 0) {
        pctLabel = `${r.diff <= 0 ? "" : "+"}${r.pct.toFixed(1)}%`;
      } else if (r.evalPart.weight > 0) {
        pctLabel = "New";
      }

      html += `
        <tr ${navClick}>
          <td>
            <strong>${r.sub}</strong> &bull; <span style="color: #ffffff; font-weight: 600;">${r.key}</span>
            <span style="font-size: 0.78rem; color: var(--text-muted); margin-left: 0.35rem;">(${r.label})</span>
          </td>
          <td class="mono">
            ${r.evalPart.weight > 0 ? `${formatVersion(r.evalPart.version)} (${r.evalPart.weight.toFixed(1)} g)` : `<span style="color: var(--text-dim);">--</span>`}
          </td>
          <td class="mono">
            ${r.refPart.weight > 0 ? `${formatVersion(r.refPart.version)} (${r.refPart.weight.toFixed(1)} g)` : `<span style="color: var(--text-dim);">--</span>`}
          </td>
          <td class="mono ${diffClass}">
            <strong>${r.diff <= 0 ? "" : "+"}${r.diff.toFixed(1)} g</strong>
          </td>
          <td class="mono ${diffClass}">
            <strong>${pctLabel}</strong>
          </td>
        </tr>
      `;
    });

    html += `
          </tbody>
          <tfoot>
            <tr style="background: rgba(255, 255, 255, 0.04); font-weight: 700; border-top: 2px solid var(--border-color);">
              <td><strong>Total Assembly Weight</strong></td>
              <td class="mono"><strong>${evalTotalWeight.toFixed(1)} g</strong></td>
              <td class="mono"><strong>${refTotalWeight.toFixed(1)} g</strong></td>
              <td class="mono ${totalDeltaClass}"><strong>${totalDiff <= 0 ? "" : "+"}${totalDiff.toFixed(1)} g</strong></td>
              <td class="mono ${totalDeltaClass}"><strong>${refTotalWeight > 0 ? ((totalDiff / refTotalWeight) * 100).toFixed(1) + "%" : "0.0%"}</strong></td>
            </tr>
          </tfoot>
        </table>
      </div>

      <h3 style="font-size: 1rem; margin: 1.5rem 0 0.75rem;">Side Comparison</h3>
      <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 1.25rem;">
        <div class="inline-tab-card">
          <h4 style="margin-bottom: 0.35rem; color: var(--text-muted);">Baseline: ${refAss["Assembly Version"]}</h4>
          <div style="font-size: 0.8rem; color: var(--text-dim); margin-bottom: 0.75rem;">Total: ${refTotalWeight.toFixed(1)} g | Date: ${refAss.Date || "-"}</div>
          <p style="font-size: 0.88rem; margin-bottom: 0.75rem; white-space: pre-wrap;">${escapeHtml(refAss.Description || "No description recorded.")}</p>
          <h5 style="font-size: 0.85rem; margin-bottom: 0.35rem; color: var(--text-muted);">Part Breakdown</h5>
          <div class="card-table-wrapper">
            <table class="styled-table">
              <thead>
                <tr><th>Component</th><th>Version</th><th>Weight</th></tr>
              </thead>
              <tbody>
                ${renderAssemblyBreakdownRows(refConfig)}
              </tbody>
            </table>
          </div>
        </div>
        <div class="inline-tab-card">
          <h4 style="margin-bottom: 0.35rem; color: var(--accent-red);">Evaluated: ${evalAss["Assembly Version"]}</h4>
          <div style="font-size: 0.8rem; color: var(--text-dim); margin-bottom: 0.75rem;">Total: ${evalTotalWeight.toFixed(1)} g | Date: ${evalAss.Date || "-"}</div>
          <p style="font-size: 0.88rem; margin-bottom: 0.75rem; white-space: pre-wrap;">${escapeHtml(evalAss.Description || "No description recorded.")}</p>
          <h5 style="font-size: 0.85rem; margin-bottom: 0.35rem; color: var(--text-muted);">Part Breakdown</h5>
          <div class="card-table-wrapper">
            <table class="styled-table">
              <thead>
                <tr><th>Component</th><th>Version</th><th>Weight</th></tr>
              </thead>
              <tbody>
                ${renderAssemblyBreakdownRows(evalConfig)}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    `;

    elContentArea.innerHTML = html;
  }

  // 2. Requirements View
  function renderRequirementsView() {
    let html = `
      <div class="page-header">
        <div>
          <h1 class="page-title">Requirements</h1>
          <p class="page-subtitle">Formula Student regulations and internal team hardpoints</p>
        </div>
        <div class="header-actions">
          <button class="btn-action" onclick="window.exportExcelWorkbook()">Export Excel</button>
        </div>
      </div>

      <div class="tabs-header">
        <button class="tab-btn ${reqActiveTab === "list" ? "active" : ""}" id="tabBtnReqList">Requirements List</button>
        <button class="tab-btn ${reqActiveTab === "diagrams" ? "active" : ""}" id="tabBtnReqDiag">Source Diagrams</button>
      </div>

      <div class="tab-pane ${reqActiveTab === "list" ? "active" : ""}" id="paneReqList">
        <div class="card-table-wrapper">
          <table class="styled-table">
            <thead>
              <tr>
                <th>ID</th>
                <th>Category</th>
                <th>Group</th>
                <th>Requirement</th>
                <th>Explanation</th>
                <th>Verification</th>
                <th>Validation</th>
                <th>Related Parts</th>
              </tr>
            </thead>
            <tbody>
    `;

    requirementsData.forEach((r) => {
      const reqId = r.ID || r["Requirement ID"] || "REQ";
      const cat = r.Category || r.Subassembly || "—";
      const grp = r.Group || "—";
      const reqText = r.Requirement || "—";
      const exp = r.Explanation || "—";
      const ver = r.Verification || "—";
      const val = r.Validation || "—";
      const parts = r["Related Parts"] || "—";

      html += `
        <tr>
          <td><strong style="color: var(--accent-red);">${reqId}</strong></td>
          <td>${cat}</td>
          <td><span class="tag">${grp}</span></td>
          <td><strong>${reqText}</strong></td>
          <td style="font-size: 0.82rem; color: var(--text-muted);">${exp}</td>
          <td style="font-size: 0.82rem; color: var(--text-muted);">${ver}</td>
          <td style="font-size: 0.82rem;">${val}</td>
          <td style="font-size: 0.82rem; color: var(--text-muted);">${parts}</td>
        </tr>
      `;
    });

    html += `
            </tbody>
          </table>
        </div>
      </div>

      <div class="tab-pane ${reqActiveTab === "diagrams" ? "active" : ""}" id="paneReqDiag">
        <h3 style="font-size: 1rem; margin-bottom: 0.5rem;">Source Diagrams</h3>
        <p style="color: var(--text-muted); font-size: 0.85rem; margin-bottom: 1rem;">
          Formula Student rulebook excerpts and technical specification sheets. Click any diagram to zoom.
        </p>
        <div class="diagrams-grid">
          ${renderDiagramCard("images/requirements/fsg_requirements_p1.png", "FSG Rules P1", "Formula Student rules excerpt part 1")}
          ${renderDiagramCard("images/requirements/fsg_requirements_p2.png", "FSG Rules P2", "Formula Student rules excerpt part 2")}
          ${renderDiagramCard("images/requirements/team_requirements_p1.png", "Team Targets P1", "System weight targets and motor sizing")}
          ${renderDiagramCard("images/requirements/team_requirements_p2.png", "Team Targets P2", "Thermal cooling and bearing limits")}
          ${renderDiagramCard("images/requirements/team_requirements_p3.png", "Team Targets P3", "Structural stiffness requirements")}
        </div>
      </div>
    `;

    elContentArea.innerHTML = html;

    // Attach Requirements tabs
    const btnList = document.getElementById("tabBtnReqList");
    const btnDiag = document.getElementById("tabBtnReqDiag");
    if (btnList && btnDiag) {
      btnList.onclick = () => {
        reqActiveTab = "list";
        renderRequirementsView();
      };
      btnDiag.onclick = () => {
        reqActiveTab = "diagrams";
        renderRequirementsView();
      };
    }
  }

  function renderDiagramCard(path, title, desc) {
    const cleanPath = formatImageSrc(path);
    return `
      <div class="diagram-card" onclick="window.openLightbox(this.querySelector('img')?.src)">
        <img src="${cleanPath}" data-rawpath="${path}" alt="${title}" class="diagram-preview" onerror="window.handleImageFallback(this, '${path}')">
        <div class="diagram-body">
          <div class="diagram-title">${title}</div>
          <div class="diagram-desc">${desc}</div>
        </div>
      </div>
    `;
  }

  // 3. ChangeLog View
  let changelogSub = "ALL";
  let changelogQuery = "";
  let changelogPartFilter = "ALL";

  function escapeHtml(str) {
    if (!str) return "";
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  window.navigateToPart = function (partName) {
    currentView = partName;
    activePartTab = "tabOverview";
    buildSidebar();
    renderPartView(partName);
  };

  window.navigateToPartFea = function (partName, ver) {
    currentView = partName;
    currentPartName = partName;
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    selectedEvalVersion = ver;
    selectedRefVersion = getDefaultBaseline(partName, iters);
    activePartTab = "tabOverview";
    buildSidebar();
    renderPartView(partName);
    setTimeout(() => {
      const el = document.getElementById("feaScreenshotsContainer");
      if (el) el.scrollIntoView({ behavior: "smooth", block: "start" });
    }, 80);
  };

  window.navigateToPartOverview = function (partName, ver) {
    currentView = partName;
    selectedEvalVersion = ver;
    activePartTab = "tabOverview";
    buildSidebar();
    renderPartView(partName);
  };

  window.setChangelogSub = function (sub) {
    changelogSub = sub;
    changelogPartFilter = "ALL";
    renderChangelogView();
  };

  window.setChangelogPart = function (part) {
    changelogPartFilter = part;
    renderChangelogView();
  };

  window.handleChangelogSearch = function (e) {
    changelogQuery = (e.target.value || "").trim().toLowerCase();
    renderChangelogView();
  };

  function renderChangelogView() {
    const partsBySub = {};
    const allUniqueParts = [];
    const seenParts = new Set();

    partsData.forEach((p) => {
      const sub = p.Subassembly || "Other";
      if (!partsBySub[sub]) partsBySub[sub] = [];
      const pName = p["Part Name"];
      if (!seenParts.has(pName)) {
        seenParts.add(pName);
        partsBySub[sub].push(pName);
        allUniqueParts.push({ name: pName, sub: sub });
      }
    });

    const subOrder = ["UP", "HB", "GB", "Other"];
    const allSubs = Array.from(new Set([...subOrder, ...Object.keys(partsBySub)]));

    let targetParts = allUniqueParts;
    if (changelogSub !== "ALL") {
      targetParts = targetParts.filter((p) => p.sub === changelogSub);
    }
    if (changelogPartFilter !== "ALL") {
      targetParts = targetParts.filter((p) => p.name === changelogPartFilter);
    }

    let html = `
      <div class="page-header">
        <div>
          <h2>ChangeLog</h2>
          <div class="page-subtitle">Version History</div>
        </div>
      </div>

      <div class="changelog-container">
        <div class="changelog-controls">
          <div class="changelog-filter-group">
            <span style="font-size: 0.8rem; font-weight: 600; color: var(--text-dim); margin-right: 0.25rem;">Subassembly:</span>
            <button class="changelog-pill ${changelogSub === "ALL" ? "active" : ""}" onclick="window.setChangelogSub('ALL')">All</button>
            ${allSubs.map((s) => `
              <button class="changelog-pill ${changelogSub === s ? "active" : ""}" onclick="window.setChangelogSub('${s}')">${s}</button>
            `).join("")}
          </div>

          <div style="display: flex; gap: 0.75rem; align-items: center; flex: 1; justify-content: flex-end;">
            <select class="form-input" style="width: auto; max-width: 160px; font-size: 0.8rem;" onchange="window.setChangelogPart(this.value)">
              <option value="ALL" ${changelogPartFilter === "ALL" ? "selected" : ""}>All Parts</option>
              ${allUniqueParts.filter(p => changelogSub === "ALL" || p.sub === changelogSub).map(p => `
                <option value="${p.name}" ${changelogPartFilter === p.name ? "selected" : ""}>${p.name}</option>
              `).join("")}
            </select>

            <div class="changelog-search-box">
              <input type="text"
                     id="changelogSearchInput"
                     placeholder="Search versions..."
                     value="${escapeHtml(changelogQuery)}"
                     oninput="window.handleChangelogSearch(event)" />
            </div>
          </div>
        </div>
    `;

    let renderedCount = 0;

    targetParts.forEach(({ name: partName, sub }) => {
      const iters = partsData.filter((p) => p["Part Name"] === partName);
      if (!iters.length) return;

      const chronological = [...iters].sort((a, b) => (a.Date || "").localeCompare(b.Date || ""));
      const deltaMap = new Map();
      for (let i = 0; i < chronological.length; i++) {
        const cur = chronological[i];
        const curW = parseFloat(cur["Weight (g)"]) || 0;
        if (i === 0) {
          deltaMap.set(String(cur.Version), { delta: null, label: "Baseline" });
        } else {
          const prevW = parseFloat(chronological[i - 1]["Weight (g)"]) || 0;
          const d = curW - prevW;
          const dStr = (d > 0 ? `+${d.toFixed(1)}` : d.toFixed(1)) + " g";
          deltaMap.set(String(cur.Version), { delta: d, label: dStr });
        }
      }

      let displayIters = [...chronological].reverse();

      if (changelogQuery) {
        displayIters = displayIters.filter((p) => {
          const v = String(p.Version || "").toLowerCase();
          const d = String(p.Description || "").toLowerCase();
          const j = String(p.Justification || "").toLowerCase();
          const pn = String(p["Part Name"] || "").toLowerCase();
          return v.includes(changelogQuery) || d.includes(changelogQuery) || j.includes(changelogQuery) || pn.includes(changelogQuery);
        });
      }

      if (!displayIters.length) return;
      renderedCount++;

      html += `
        <div class="changelog-part-group">
          <div class="changelog-part-header">
            <div class="changelog-part-title">
              <h3>${escapeHtml(partName)}</h3>
              <span class="badge badge-outline">${escapeHtml(sub)}</span>
              <span class="tag">${displayIters.length} Versions</span>
            </div>
            <button class="btn btn-secondary btn-sm" onclick="window.navigateToPart('${partName}')">Open Part</button>
          </div>

          <div class="changelog-timeline">
            ${displayIters.map((p) => {
              const vStr = String(p.Version);
              const dInfo = deltaMap.get(vStr) || { delta: null, label: "Baseline" };
              const w = parseFloat(p["Weight (g)"]) || 0;

              let deltaBadge = `<span class="badge badge-dim">${dInfo.label}</span>`;
              if (dInfo.delta !== null) {
                if (dInfo.delta < 0) {
                  deltaBadge = `<span class="badge badge-delta-green">${dInfo.label}</span>`;
                } else if (dInfo.delta > 0) {
                  deltaBadge = `<span class="badge badge-delta-red">${dInfo.label}</span>`;
                } else {
                  deltaBadge = `<span class="badge badge-dim">0.0 g</span>`;
                }
              }

              return `
                <div class="changelog-entry">
                  <div class="changelog-dot"></div>
                  <div class="changelog-card">
                    <div class="changelog-top">
                      <div class="changelog-version-info">
                        <span class="badge badge-accent">v${escapeHtml(p.Version)}</span>
                        <span class="changelog-date">${p.Date ? escapeHtml(p.Date) : "No date"}</span>
                      </div>
                      <div class="changelog-metrics">
                        <span class="badge badge-outline">${w.toFixed(1)} g</span>
                        ${deltaBadge}
                      </div>
                    </div>

                    <div class="changelog-desc">
                      ${window.DTHub ? window.DTHub.renderStructuredDescriptionHtml(p.Description, p.Version) : (p.Description ? escapeHtml(p.Description).replace(/\n/g, "<br>") : '<span class="text-dim">No description provided.</span>')}
                    </div>

                    ${p.Justification ? `
                      <div class="changelog-just">
                        <strong>Justification:</strong> ${escapeHtml(p.Justification)}
                      </div>
                    ` : ""}

                    ${parseImagePaths(p["Image Path"]).length ? `
                      <div class="changelog-schematic" style="display: flex; gap: 0.5rem; flex-wrap: wrap;">
                        ${parseImagePaths(p["Image Path"]).map((imgP) => `
                          <img src="${formatImageSrc(imgP)}"
                               data-rawpath="${escapeHtml(imgP)}"
                               alt="${escapeHtml(partName)} v${escapeHtml(p.Version)}"
                               class="changelog-thumb"
                               onclick="window.openLightbox(this.src)"
                               onerror="window.handleImageFallback(this, '${escapeHtml(imgP)}')" />
                        `).join("")}
                      </div>
                    ` : ""}

                    <div class="changelog-actions">
                      <button class="btn btn-secondary btn-sm" onclick="window.navigateToPartFea('${partName}', '${escapeHtml(p.Version)}')">Compare FEA</button>
                      <button class="btn btn-secondary btn-sm" onclick="window.navigateToPartOverview('${partName}', '${escapeHtml(p.Version)}')">View Overview</button>
                    </div>
                  </div>
                </div>
              `;
            }).join("")}
          </div>
        </div>
      `;
    });

    if (renderedCount === 0) {
      html += `
        <div style="padding: 3rem; text-align: center; color: var(--text-dim); background: var(--bg-card); border-radius: var(--radius-md); border: 1px solid var(--border-color);">
          No matching version logs found.
        </div>
      `;
    }

    html += `</div>`;
    elContentArea.innerHTML = html;

    const searchInp = document.getElementById("changelogSearchInput");
    if (searchInp && changelogQuery) {
      searchInp.focus();
      searchInp.selectionStart = searchInp.selectionEnd = searchInp.value.length;
    }
  }

  // 4. Recycle Bin View
  function renderTrashView() {

    let html = `
      <div class="page-header">
        <div>
          <h1 class="page-title">Recycle Bin</h1>
          <p class="page-subtitle">Deleted component iterations stored in data/trash.json</p>
        </div>
        <div class="header-actions">
          ${trashData.length && isEditor() ? `
          <button class="btn-action danger" onclick="window.emptyTrash()">Empty Bin</button>
          ` : ""}
        </div>
      </div>
    `;

    if (!trashData.length) {
      html += `
        <div style="padding: 2.5rem; text-align: center; background: var(--bg-card); border-radius: var(--radius-md); border: 1px solid var(--border-color); color: var(--text-muted);">
          Recycle Bin is empty.
        </div>
      `;
    } else {
      html += `
        <div class="card-table-wrapper">
          <table class="styled-table">
            <thead>
              <tr>
                <th>Subassembly</th>
                <th>Part Name</th>
                <th>Version</th>
                <th>Weight (g)</th>
                <th>Description</th>
                ${isEditor() ? `<th>Actions</th>` : ""}
              </tr>
            </thead>
            <tbody>
      `;

      trashData.forEach((item, idx) => {
        const w = parseFloat(item["Weight (g)"]) || 0;
        html += `
          <tr>
            <td><strong>${item.Subassembly || "—"}</strong></td>
            <td><strong style="color: var(--accent-red);">${item["Part Name"]}</strong></td>
            <td>${formatVersion(item.Version)}</td>
            <td class="mono">${w.toFixed(1)} g</td>
            <td style="color: var(--text-muted); font-size: 0.82rem;">${(item.Description || "—").slice(0, 70)}</td>
            ${isEditor() ? `
            <td>
              <button class="btn-action primary" onclick="window.restoreTrashItem(${idx})">Restore Part</button>
            </td>
            ` : ""}
          </tr>
        `;
      });

      html += `
            </tbody>
          </table>
        </div>
      `;
    }

    elContentArea.innerHTML = html;
  }

  // Restore trash item
  window.restoreTrashItem = async function (idx) {
    if (!isEditor()) return;
    const item = trashData[idx];
    if (!item) return;

    trashData.splice(idx, 1);
    partsData.push(item);

    try {
      await Promise.all([
        window.DTCloud.commitFile("data/trash.json", trashData, `Restore ${item["Part Name"]} from trash`),
        window.DTCloud.commitFile("data/parts.json", partsData, `Restore ${item["Part Name"]} to parts`)
      ]);
      alert("Part restored successfully.");
      buildSidebar();
      renderCurrentView();
    } catch (e) {
      alert("Error restoring part: " + e.message);
    }
  };

  // Empty trash
  window.emptyTrash = async function () {
    if (!isEditor()) return;
    if (!confirm("Permanently empty all items in the Recycle Bin?")) return;

    trashData = [];
    try {
      await window.DTCloud.commitFile("data/trash.json", trashData, "Empty Recycle Bin");
      alert("Recycle Bin emptied.");
      buildSidebar();
      renderCurrentView();
    } catch (e) {
      alert("Error emptying trash: " + e.message);
    }
  };

  function getDefaultBaseline(partName, iters) {
    if (partName === "UP_01") {
      const up01Body = iters.find((p) => String(p.Version).toLowerCase().includes("1 body"));
      if (up01Body) return up01Body.Version;
    }
    const fst15Exact = iters.find((p) => String(p.Version) === "FST15");
    if (fst15Exact) return fst15Exact.Version;
    const fst15Any = iters.find((p) => String(p.Version).toUpperCase().startsWith("FST15"));
    if (fst15Any) return fst15Any.Version;
    return iters[0] ? iters[0].Version : "FST15";
  }

  // 4. Component / Part Detail View
  function renderPartView(partName) {
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    if (!iters.length) {
      elContentArea.innerHTML = `<p style="padding: 2rem;">No data found for ${partName}</p>`;
      return;
    }

    if (currentPartName !== partName) {
      currentPartName = partName;
      selectedEvalVersion = iters[iters.length - 1].Version;
      selectedRefVersion = getDefaultBaseline(partName, iters);
    } else {
      if (!selectedEvalVersion || !iters.some((p) => String(p.Version) === String(selectedEvalVersion))) {
        selectedEvalVersion = iters[iters.length - 1].Version;
      }
      if (!selectedRefVersion || !iters.some((p) => String(p.Version) === String(selectedRefVersion))) {
        selectedRefVersion = getDefaultBaseline(partName, iters);
      }
    }

    const evalRow = iters.find((p) => String(p.Version) === String(selectedEvalVersion)) || iters[iters.length - 1];
    const refRow = iters.find((p) => String(p.Version) === String(selectedRefVersion)) || iters[0];

    const evalKey = `${partName}__${evalRow.Version}`;
    if (editStagedPartVer !== evalKey) {
      editStagedPartVer = evalKey;
      editIterSchematics = [...parseImagePaths(evalRow["Image Path"])];
      editIterLcImages = {};
    }
    if (newIterDraft.part !== partName) {
      newIterDraft = { part: partName, weight: "", desc: "", specs: "", stiff: {} };
      newIterSchematics = [];
      newIterLcImages = {};
    }
    const baseVerForDelta = getDefaultBaseline(partName, iters);

    const evalWeight = parseFloat(evalRow["Weight (g)"]) || 0;
    const refWeight = parseFloat(refRow["Weight (g)"]) || 0;
    const weightDiff = evalWeight - refWeight;

    const feaCfg = getPartFeaConfig(partName);
    const partLcs = feaCfg ? feaCfg.lcs : [];
    const descMap = feaCfg ? feaCfg.descMap : {};
    const partStep = feaCfg ? feaCfg.step : "0.0001";

    const latest = iters[iters.length - 1];
    const nextVer = incrementVersion(latest.Version);

    // Parse stiffness data for new/edit
    let evalStiff = {};
    try {
      if (evalRow["Stiffness Data"]) evalStiff = JSON.parse(evalRow["Stiffness Data"]);
    } catch (e) {}

    // Check active status of Justification and Tolerances
    const currJust = String(evalRow.Justification || "").trim();
    const hasJust = Boolean(currJust && currJust !== "nan" && currJust !== "null");

    let currTols = [];
    try {
      if (typeof evalRow["Tolerancing Data"] === "string") {
        currTols = JSON.parse(evalRow["Tolerancing Data"]) || [];
      } else if (Array.isArray(evalRow["Tolerancing Data"])) {
        currTols = evalRow["Tolerancing Data"];
      }
    } catch (e) {}
    const hasTol = Boolean(currTols && currTols.length > 0);

    // Related requirements
    const relatedReqs = requirementsData.filter((r) => {
      const rel = String(r["Related Parts"] || "");
      return rel.includes(partName);
    });

    const isWeightZero = Math.abs(weightDiff) < 1e-7;
    const weightDeltaClass = isWeightZero ? "delta-neutral" : (weightDiff < 0 ? "delta-good" : "delta-bad");

    let html = `
      <div class="page-header">
        <div>
          <h1 class="page-title">${partName}</h1>
          <p class="page-subtitle">${evalRow.Subassembly || "Drivetrain"} &bull; Latest: ${formatVersion(iters[iters.length - 1].Version)}</p>
        </div>
        <div class="header-actions">
          <button class="btn-action" onclick="window.exportExcelWorkbook()">Export Excel</button>
        </div>
      </div>

      <div class="metrics-grid">
        <div class="metric-card">
          <div class="metric-label">Current Weight (${formatVersion(evalRow.Version)})</div>
          <div class="metric-value">${evalWeight.toFixed(1)} g</div>
          <div class="metric-sub delta-neutral">${(evalWeight / 1000).toFixed(3)} kg</div>
        </div>
        <div class="metric-card">
          <div class="metric-label">Reference Weight (${formatVersion(refRow.Version)})</div>
          <div class="metric-value">${refWeight.toFixed(1)} g</div>
          <div class="metric-sub delta-neutral">Baseline</div>
        </div>
        <div class="metric-card">
          <div class="metric-label">Weight Delta</div>
          <div class="metric-value ${weightDeltaClass}">
            ${weightDiff <= 0 ? "" : "+"}${weightDiff.toFixed(1)} g
          </div>
          <div class="metric-sub ${weightDeltaClass}">
            ${refWeight > 0 ? ((weightDiff / refWeight) * 100).toFixed(1) + "%" : "0.0%"}
          </div>
        </div>
      </div>

      <div class="main-tabs-header tabs-header">
        <button class="tab-btn ${activePartTab === "tabOverview" ? "active" : ""}" data-tab="tabOverview">Overview</button>
        <button class="tab-btn ${activePartTab === "tabTimeline" ? "active" : ""}" data-tab="tabTimeline">Timeline Workbench</button>
        <button class="tab-btn ${activePartTab === "tabDocs" ? "active" : ""}" data-tab="tabDocs">Docs &amp; Files</button>
        <button class="tab-btn ${activePartTab === "tabJustification" ? "active" : ""}" data-tab="tabJustification">Justification</button>
        <button class="tab-btn ${activePartTab === "tabTolerances" ? "active" : ""}" data-tab="tabTolerances">2D &amp; GD&amp;T</button>
        <button class="tab-btn ${activePartTab === "tabNewIter" ? "active" : ""}" data-tab="tabNewIter">New Iteration</button>
        <button class="tab-btn ${activePartTab === "tabEdit" ? "active" : ""}" data-tab="tabEdit">Edit</button>
        <button class="tab-btn ${activePartTab === "tabSchematic" ? "active" : ""}" data-tab="tabSchematic">Schematic</button>
      </div>

      <!-- Tab: Overview -->
      <div class="tab-pane ${activePartTab === "tabOverview" ? "active" : ""}" id="tabOverview">
        ${hasJust ? `
        <div class="inline-tab-card" style="margin-bottom: 1.5rem; border-left: 3px solid var(--accent-red); background: rgba(225, 29, 72, 0.03);">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.6rem;">
            <span style="font-size: 0.75rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; color: var(--accent-red);">
              Component Justification
            </span>
            ${isEditor() ? `<button class="role-action-btn" onclick="window.switchToTab('tabJustification')">Edit</button>` : ""}
          </div>
          <div class="markdown-body" style="font-size: 0.9rem; line-height: 1.6; color: var(--text-main);">
            ${renderMarkdown(currJust)}
          </div>
        </div>
        ` : ""}

        ${iters.length > 1 ? `
        <div style="display: flex; gap: 1rem; align-items: center; margin-bottom: 1.5rem; flex-wrap: wrap;">
          <label style="font-size: 0.85rem; color: var(--text-muted); font-weight: 600;">
            Evaluate Iteration:
            <select id="selectEvalVer" class="form-input" style="width: auto; display: inline-block; margin-left: 0.5rem;">
              ${iters.map((it) => `<option value="${it.Version}" ${String(it.Version) === String(evalRow.Version) ? "selected" : ""}>${formatVersion(it.Version)} (${parseFloat(it["Weight (g)"] || 0).toFixed(1)} g)</option>`).join("")}
            </select>
          </label>
          <label style="font-size: 0.85rem; color: var(--text-muted); font-weight: 600;">
            Baseline Iteration:
            <select id="selectRefVer" class="form-input" style="width: auto; display: inline-block; margin-left: 0.5rem;">
              ${iters.map((it) => `<option value="${it.Version}" ${String(it.Version) === String(refRow.Version) ? "selected" : ""}>${formatVersion(it.Version)} (${parseFloat(it["Weight (g)"] || 0).toFixed(1)} g)</option>`).join("")}
            </select>
          </label>
        </div>
        ` : `
        <div style="margin-bottom: 1.5rem; padding: 0.6rem 0.9rem; background: rgba(225, 29, 72, 0.08); border-left: 3px solid var(--accent-red); border-radius: 4px; font-size: 0.85rem; color: var(--text-muted);">
          Single iteration available (${formatVersion(evalRow.Version)}).
        </div>
        `}

        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.5rem;">
          <h3 style="font-size: 1rem; margin: 0;">Mass Comparison</h3>
          <button type="button" class="btn-copy-md" onclick="window.copyTableMarkdown(this, 'mass', '${partName}')">Copy Table</button>
        </div>
        <div class="card-table-wrapper">
          <table class="styled-table">
            <thead>
              <tr>
                <th>Metric</th>
                <th>${formatVersion(evalRow.Version)}</th>
                <th>${formatVersion(refRow.Version)}</th>
                <th>Diff (g)</th>
                <th>%</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td><strong>Total Weight</strong></td>
                <td class="mono">${evalWeight.toFixed(1)} g</td>
                <td class="mono">${refWeight.toFixed(1)} g</td>
                <td class="mono ${weightDeltaClass}">
                  <strong>${weightDiff <= 0 ? "" : "+"}${weightDiff.toFixed(1)} g</strong>
                </td>
                <td class="mono ${weightDeltaClass}">
                  <strong>${refWeight > 0 ? ((weightDiff / refWeight) * 100).toFixed(1) + "%" : "0.0%"}</strong>
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        ${renderFEATable(evalRow, refRow, true)}

        ${String(evalRow.Version) !== String(refRow.Version) ? `
        <h3 style="font-size: 1rem; margin: 1.5rem 0 0.75rem;">Side Comparison</h3>
        <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(320px, 1fr)); gap: 1.25rem;">
          <div class="inline-tab-card">
            <h4 style="margin-bottom: 0.35rem; color: var(--text-muted);">Baseline: ${formatVersion(refRow.Version)}</h4>
            <div style="font-size: 0.8rem; color: var(--text-dim); margin-bottom: 0.75rem;">Weight: ${refWeight.toFixed(1)} g | Date: ${refRow.Date || "—"}</div>
            <div style="font-size: 0.88rem; margin-bottom: 0.75rem;">${window.DTHub ? window.DTHub.renderStructuredDescriptionHtml(refRow.Description, refRow.Version) : escapeHtml(refRow.Description || "No description recorded.")}</div>
            <h5 style="font-size: 0.85rem; margin-bottom: 0.35rem;">Specifications</h5>
            <div class="card-table-wrapper" style="margin-bottom: 0.75rem;">
              <table class="styled-table"><tbody>${renderSpecsRows(refRow.Specifications)}</tbody></table>
            </div>
            ${renderSideSchematic(refRow)}
          </div>
          <div class="inline-tab-card">
            <h4 style="margin-bottom: 0.35rem; color: var(--accent-red);">Evaluated: ${formatVersion(evalRow.Version)}</h4>
            <div style="font-size: 0.8rem; color: var(--text-dim); margin-bottom: 0.75rem;">Weight: ${evalWeight.toFixed(1)} g | Date: ${evalRow.Date || "—"}</div>
            <div style="font-size: 0.88rem; margin-bottom: 0.75rem;">${window.DTHub ? window.DTHub.renderStructuredDescriptionHtml(evalRow.Description, evalRow.Version) : escapeHtml(evalRow.Description || "No description recorded.")}</div>
            <h5 style="font-size: 0.85rem; margin-bottom: 0.35rem;">Specifications</h5>
            <div class="card-table-wrapper" style="margin-bottom: 0.75rem;">
              <table class="styled-table"><tbody>${renderSpecsRows(evalRow.Specifications)}</tbody></table>
            </div>
            ${renderSideSchematic(evalRow)}
          </div>
        </div>
        ` : `
        <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 1.25rem; margin-top: 1.5rem;">
          <div class="inline-tab-card">
            <h4 style="margin-bottom: 0.5rem;">Specifications</h4>
            <p style="font-size: 0.88rem; margin-bottom: 0.75rem; white-space: pre-wrap;">${escapeHtml(evalRow.Description || "—")}</p>
            <div class="card-table-wrapper">
              <table class="styled-table"><tbody>${renderSpecsRows(evalRow.Specifications)}</tbody></table>
            </div>
          </div>
          <div class="inline-tab-card">
            <h4 style="margin-bottom: 0.5rem;">Schematic</h4>
            ${renderSideSchematic(evalRow)}
          </div>
        </div>
        `}

        ${hasTol ? `
        <h3 style="font-size: 1rem; margin: 1.5rem 0 0.5rem;">Manufacturing GD&T</h3>
        <div class="card-table-wrapper">
          <table class="styled-table">
            <thead>
              <tr>
                <th>Interface</th>
                <th>Nominal (mm)</th>
                <th>Fit / Tolerance</th>
                <th>Roughness / Notes</th>
              </tr>
            </thead>
            <tbody>
              ${renderTolRows(evalRow["Tolerancing Data"])}
            </tbody>
          </table>
        </div>
        ` : ""}

        ${relatedReqs.length ? `
        <h3 style="font-size: 1rem; margin: 1.5rem 0 0.5rem;">Related Requirements</h3>
        <div class="card-table-wrapper">
          <table class="styled-table">
            <thead>
              <tr>
                <th>ID</th>
                <th>Category</th>
                <th>Requirement</th>
                <th>Verification</th>
                <th>Validation</th>
              </tr>
            </thead>
            <tbody>
              ${relatedReqs.map(r => `
                <tr>
                  <td><strong style="color: var(--accent-red);">${r.ID || "—"}</strong></td>
                  <td>${r.Category || "—"}</td>
                  <td>${r.Requirement || "—"}</td>
                  <td style="color: var(--text-muted); font-size: 0.82rem;">${r.Verification || "—"}</td>
                  <td style="color: var(--text-muted); font-size: 0.82rem;">${r.Validation || "—"}</td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
        ` : ""}
      </div>

      <!-- Tab: Timeline Workbench -->
      <div class="tab-pane ${activePartTab === "tabTimeline" ? "active" : ""}" id="tabTimeline">
        ${window.DTHub ? window.DTHub.renderTimelineWorkbench({
          partName,
          iters,
          feaCfg,
          formatVersion,
          formatImageSrc,
          parseImagePaths,
          selectedVer: timelineSelectedVer[partName] || evalRow.Version,
          compareVer: timelineCompareVer[partName] || "__AUTO__",
          filterMode: timelineFilterMode,
          pendingSaves: timelinePendingSaves,
          isEditor: isEditor()
        }) : ""}
      </div>

      <!-- Tab: Docs & Files -->
      <div class="tab-pane ${activePartTab === "tabDocs" ? "active" : ""}" id="tabDocs">
        ${window.DTHub ? window.DTHub.renderPartDocsPanel(partName, {
          docsManifest,
          isOemPart: (evalRow.Subassembly || "") === "Other",
          activeDocId,
          setActiveDocId: (id) => { activeDocId = id; },
          activeXlsxSheet,
          activePptxSlide,
          renderMarkdown,
          isEditor: isEditor()
        }) : ""}
      </div>

      <!-- Tab: Justification -->
      <div class="tab-pane ${activePartTab === "tabJustification" ? "active" : ""}" id="tabJustification">
        <div class="inline-tab-card">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 1rem; flex-wrap: wrap; gap: 0.75rem;">
            <label class="checkbox-label">
              <input type="checkbox" id="cbIncludeJust" ${hasJust ? "checked" : ""}>
              Include Justification
            </label>
            ${isEditor() ? `<button class="btn-primary" id="btnSaveJustInline">Save Justification</button>` : ""}
          </div>
          <div id="justEditorContainer" style="display: ${hasJust ? "block" : "none"};">
            ${isEditor() ? `
            <div class="form-group">
              <label for="textareaJustInline">Engineering Justification</label>
              <textarea id="textareaJustInline" class="form-textarea" style="min-height: 220px;" placeholder="Document mechanical justification in Markdown format...">${currJust}</textarea>
            </div>
            ` : `
            <div class="markdown-body" style="font-size: 0.92rem; line-height: 1.6; color: var(--text-main);">
              ${renderMarkdown(currJust) || "<span style='color: var(--text-dim);'>No justification recorded.</span>"}
            </div>
            `}
          </div>
        </div>
      </div>

      <!-- Tab: Tolerances / 2D Drawings & GD&T -->
      <div class="tab-pane ${activePartTab === "tabTolerances" ? "active" : ""}" id="tabTolerances">
        ${window.DTHub ? window.DTHub.renderGdtWorkspace(partName, evalRow, {
          docsManifest,
          showDrawingSplit: gdtShowDrawingSplit,
          isEditor: isEditor()
        }) : `
        <div class="inline-tab-card">
          <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 1rem; flex-wrap: wrap; gap: 0.75rem;">
            <label class="checkbox-label">
              <input type="checkbox" id="cbIncludeTol" ${hasTol ? "checked" : ""}>
              Include Tolerances
            </label>
          </div>
        </div>
        `}
      </div>

      <!-- Tab: New Iteration -->
      <div class="tab-pane ${activePartTab === "tabNewIter" ? "active" : ""}" id="tabNewIter">
        <div class="inline-tab-card">
          <div style="margin-bottom: 1.25rem;">
            <h3 style="font-size: 1.1rem; margin-bottom: 0.25rem;">New Iteration</h3>
            <p style="font-size: 0.82rem; color: var(--text-muted);">Create blank design iteration for ${partName} (Live &Delta; vs ${formatVersion(baseVerForDelta)})</p>
          </div>

          ${!isEditor() ? `
          <div style="padding: 2rem; text-align: center; color: var(--text-muted);">
            Editor access required to create iterations. Enter fine-grained PAT in Cloud Settings.
          </div>
          ` : `
          <div class="form-row">
            <div class="form-group">
              <label for="newIterVer">Version ID</label>
              <input type="text" id="newIterVer" class="form-input" value="${nextVer}" oninput="window.markUnsaved(true)">
            </div>
            <div class="form-group">
              <label for="newIterWeight" style="display: flex; justify-content: space-between; align-items: center;">
                <span>Weight (g)</span>
                <span id="newWeightLiveDelta" class="live-delta-pill"></span>
              </label>
              <input type="number" step="0.1" id="newIterWeight" class="form-input" placeholder="0.0" value="${newIterDraft.weight}" oninput="window.markUnsaved(true); window.updateLiveFormTelemetry('${partName}', 'new')">
            </div>
          </div>

          <div class="form-group">
            <label for="newIterDesc">Description</label>
            <textarea id="newIterDesc" class="form-textarea" rows="3" placeholder="Summary of changes (Press Enter for new lines)" oninput="newIterDraft.desc = this.value; window.markUnsaved(true)">${escapeHtml(newIterDraft.desc)}</textarea>
          </div>

          <div class="form-group">
            <label for="newIterSpecs">Specifications</label>
            <textarea id="newIterSpecs" class="form-textarea" placeholder="Feature: Value" oninput="newIterDraft.specs = this.value; window.markUnsaved(true)">${escapeHtml(newIterDraft.specs)}</textarea>
          </div>

          <!-- CAD Schematics Section -->
          <div style="margin: 1.5rem 0 0.5rem;">
            <h4 style="font-size: 0.95rem; margin-bottom: 0.2rem;">CAD Schematics</h4>
            <p style="font-size: 0.8rem; color: var(--text-muted);">
              Hover or click this box and press <strong>Ctrl+V</strong> (instant, no popup), drag &amp; drop, or browse multiple photos.
            </p>
          </div>

          <div class="paste-action-bar paste-zone-box ${activePasteTarget === "schematic" ? "active-zone" : ""}" id="dropzoneNewSchematic" data-paste-zone="schematic" onmouseenter="window.setPasteTarget('schematic')" onclick="window.setPasteTarget('schematic')">
            <span class="paste-ready-badge">Ctrl+V Ready (CAD Photos)</span>
            <button type="button" class="btn-browse-file" onclick="event.stopPropagation(); document.getElementById('fileInpNewIterSchematic').click()">Browse Files</button>
            <span class="paste-hint-text">Supports multiple CAD photos (Ctrl+V or Drag &amp; Drop)</span>
          </div>
          <input type="file" id="fileInpNewIterSchematic" accept="image/*" multiple style="display: none;">

          <div id="newSchematicPreview" style="margin-bottom: 1.25rem;">
            ${renderStagedSchematicsList("new")}
          </div>

          <!-- FEA Displacements Section -->
          ${partLcs.length ? `
          <div style="margin: 1.5rem 0 0.5rem; display: flex; justify-content: space-between; align-items: flex-end; flex-wrap: wrap; gap: 0.5rem;">
            <div>
              <h4 style="font-size: 0.95rem; margin-bottom: 0.2rem;">FEA Displacements</h4>
              <p style="font-size: 0.8rem; color: var(--text-muted);">
                Hover or click below and press <strong>Ctrl+V</strong> to auto-extract LC &amp; displacement via OCR.
              </p>
            </div>
            <div style="min-width: 160px; text-align: right;">
              <div style="display: flex; justify-content: space-between; font-size: 0.75rem; font-weight: 700; margin-bottom: 4px;">
                <span style="color: var(--text-dim);">OCR Progress</span>
                <span id="newLcProgressText" style="color: var(--text-muted);">0 / 9 LCs</span>
              </div>
              <div class="lc-progress-bar">
                <div id="newLcProgressFill" class="lc-progress-fill" style="width: 0%;"></div>
              </div>
            </div>
          </div>

          <div class="paste-action-bar paste-zone-box ${activePasteTarget === "fea" ? "active-zone" : ""}" id="dropzoneNewFea" data-paste-zone="fea" onmouseenter="window.setPasteTarget('fea')" onclick="window.setPasteTarget('fea')">
            <span class="paste-ready-badge">Ctrl+V Ready (FEA OCR)</span>
            <button type="button" class="btn-browse-file" onclick="event.stopPropagation(); document.getElementById('fileInpNewIterFea').click()">Browse File</button>
            <span class="paste-hint-text">Press Ctrl+V directly after Win+Shift+S in nTop</span>
          </div>
          <input type="file" id="fileInpNewIterFea" accept="image/*" style="display: none;">

          <div class="card-table-wrapper" style="margin-top: 0.75rem; margin-bottom: 1.5rem; max-width: 760px;" onmouseenter="window.setPasteTarget('fea')">
            <table class="styled-table">
              <thead>
                <tr>
                  <th style="width: 46%;">Load Case</th>
                  <th style="width: 54%;">Displacement (mm) &amp; Live &Delta; vs ${formatVersion(baseVerForDelta)}</th>
                </tr>
              </thead>
              <tbody>
                ${partLcs.map((lc) => {
                  const draftVal = newIterDraft.stiff[lc] !== undefined ? newIterDraft.stiff[lc] : "";
                  const desc = descMap[lc] || "";
                  const imgSrc = newIterLcImages[lc] || "";
                  return `
                    <tr>
                      <td>
                        <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.5rem;">
                          <div>
                            <strong style="color: var(--text-main);">${lc}</strong>
                            <span style="color: var(--text-muted); font-size: 0.82rem; margin-left: 0.5rem;">${desc}</span>
                          </div>
                          <span id="new_badge_${lc}" class="tag lc-attached-badge" data-imgsrc="${imgSrc}" style="display: ${imgSrc ? "inline-flex" : "none"};" onmouseenter="window.showLcThumbPreview(event, this)" onmouseleave="window.hideLcThumbPreview()" onclick="window.hideLcThumbPreview(); window.openLightbox(formatImageSrc(this.getAttribute('data-imgsrc')))">Attached</span>
                        </div>
                      </td>
                      <td>
                        <div style="display: flex; align-items: center; gap: 0.6rem;">
                          <input type="number" step="${partStep}" id="newLC_${lc}" class="form-input" style="padding: 0.35rem 0.6rem; font-family: monospace; max-width: 145px;" placeholder="0.00000" value="${draftVal}" oninput="window.markUnsaved(true); window.updateLiveFormTelemetry('${partName}', 'new')">
                          <span id="newDelta_${lc}" class="live-delta-pill"></span>
                        </div>
                      </td>
                    </tr>
                  `;
                }).join("")}
              </tbody>
            </table>
          </div>
          ` : ""}

          <div style="display: flex; justify-content: flex-end; margin-top: 1.5rem;">
            <button class="btn-primary" id="btnSaveNewIterInline">Save Iteration</button>
          </div>
          `}
        </div>
      </div>

      <!-- Tab: Edit -->
      <div class="tab-pane ${activePartTab === "tabEdit" ? "active" : ""}" id="tabEdit">
        <div class="inline-tab-card">
          <div style="margin-bottom: 1.25rem;">
            <h3 style="font-size: 1.1rem; margin-bottom: 0.25rem;">Edit Iteration</h3>
            <p style="font-size: 0.82rem; color: var(--text-muted);">Modify recorded parameters for ${partName} (Live &Delta; vs ${formatVersion(baseVerForDelta)})</p>
          </div>

          ${!isEditor() ? `
          <div style="padding: 2rem; text-align: center; color: var(--text-muted);">
            Editor access required to edit iterations. Enter fine-grained PAT in Cloud Settings.
          </div>
          ` : `
          <div style="display: flex; gap: 1rem; align-items: center; margin-bottom: 1rem;">
            <label style="font-size: 0.85rem; color: var(--text-muted); font-weight: 600;">
              Select Iteration:
              <select id="editSelectVer" class="form-input" style="width: auto; display: inline-block; margin-left: 0.5rem;">
                ${iters.map((it) => `<option value="${it.Version}" ${String(it.Version) === String(evalRow.Version) ? "selected" : ""}>${formatVersion(it.Version)} (${parseFloat(it["Weight (g)"] || 0).toFixed(1)} g)</option>`).join("")}
              </select>
            </label>
          </div>

          <div class="form-row">
            <div class="form-group">
              <label>Version</label>
              <input type="text" class="form-input" value="${formatVersion(evalRow.Version)}" disabled>
            </div>
            <div class="form-group">
              <label for="editIterWeight" style="display: flex; justify-content: space-between; align-items: center;">
                <span>Weight (g)</span>
                <span id="editWeightLiveDelta" class="live-delta-pill"></span>
              </label>
              <input type="number" step="0.1" id="editIterWeight" class="form-input" value="${parseFloat(evalRow["Weight (g)"] || 0)}" oninput="window.markUnsaved(true); window.updateLiveFormTelemetry('${partName}', 'edit')">
            </div>
          </div>

          <div class="form-group">
            <label for="editIterDesc">Description</label>
            <textarea id="editIterDesc" class="form-textarea" rows="3" oninput="window.markUnsaved(true)">${escapeHtml(evalRow.Description || "")}</textarea>
          </div>

          <div class="form-group">
            <label for="editIterSpecs">Specifications</label>
            <textarea id="editIterSpecs" class="form-textarea" oninput="window.markUnsaved(true)">${escapeHtml(evalRow.Specifications || "")}</textarea>
          </div>

          <!-- CAD Schematics Section -->
          <div style="margin: 1.5rem 0 0.5rem;">
            <h4 style="font-size: 0.95rem; margin-bottom: 0.2rem;">CAD Schematics</h4>
            <p style="font-size: 0.8rem; color: var(--text-muted);">
              Hover or click this box and press <strong>Ctrl+V</strong> (instant, no popup), drag &amp; drop, or browse multiple photos.
            </p>
          </div>

          <div class="paste-action-bar paste-zone-box ${activePasteTarget === "schematic" ? "active-zone" : ""}" id="dropzoneEditSchematic" data-paste-zone="schematic" onmouseenter="window.setPasteTarget('schematic')" onclick="window.setPasteTarget('schematic')">
            <span class="paste-ready-badge">Ctrl+V Ready (CAD Photos)</span>
            <button type="button" class="btn-browse-file" onclick="event.stopPropagation(); document.getElementById('fileInpEditIterSchematic').click()">Browse Files</button>
            <span class="paste-hint-text">Add or remove multiple photos before clicking Save</span>
          </div>
          <input type="file" id="fileInpEditIterSchematic" accept="image/*" multiple style="display: none;">

          <div id="editSchematicPreview" style="margin-bottom: 1.25rem;">
            ${renderStagedSchematicsList("edit")}
          </div>

          <!-- FEA Displacements Section -->
          ${partLcs.length ? `
          <div style="margin: 1.5rem 0 0.5rem; display: flex; justify-content: space-between; align-items: flex-end; flex-wrap: wrap; gap: 0.5rem;">
            <div>
              <h4 style="font-size: 0.95rem; margin-bottom: 0.2rem;">FEA Displacements</h4>
              <p style="font-size: 0.8rem; color: var(--text-muted);">
                Hover or click below and press <strong>Ctrl+V</strong> to auto-extract LC &amp; displacement via OCR.
              </p>
            </div>
            <div style="min-width: 160px; text-align: right;">
              <div style="display: flex; justify-content: space-between; font-size: 0.75rem; font-weight: 700; margin-bottom: 4px;">
                <span style="color: var(--text-dim);">OCR Progress</span>
                <span id="editLcProgressText" style="color: var(--text-muted);">0 / 9 LCs</span>
              </div>
              <div class="lc-progress-bar">
                <div id="editLcProgressFill" class="lc-progress-fill" style="width: 0%;"></div>
              </div>
            </div>
          </div>

          <div class="paste-action-bar paste-zone-box ${activePasteTarget === "fea" ? "active-zone" : ""}" id="dropzoneEditFea" data-paste-zone="fea" onmouseenter="window.setPasteTarget('fea')" onclick="window.setPasteTarget('fea')">
            <span class="paste-ready-badge">Ctrl+V Ready (FEA OCR)</span>
            <button type="button" class="btn-browse-file" onclick="event.stopPropagation(); document.getElementById('fileInpEditIterFea').click()">Browse File</button>
            <span class="paste-hint-text">Press Ctrl+V directly after Win+Shift+S in nTop</span>
          </div>
          <input type="file" id="fileInpEditIterFea" accept="image/*" style="display: none;">

          <div class="card-table-wrapper" style="margin-top: 0.75rem; margin-bottom: 1.5rem; max-width: 760px;" onmouseenter="window.setPasteTarget('fea')">
            <table class="styled-table">
              <thead>
                <tr>
                  <th style="width: 46%;">Load Case</th>
                  <th style="width: 54%;">Displacement (mm) &amp; Live &Delta; vs ${formatVersion(baseVerForDelta)}</th>
                </tr>
              </thead>
              <tbody>
                ${partLcs.map((lc) => {
                  const curVal = typeof evalStiff[lc] === "object" ? evalStiff[lc].disp : (evalStiff[lc] || 0.0);
                  const desc = descMap[lc] || "";
                  const savedLcMap = evalRow["LC Images"] ? parseLcImages(evalRow["LC Images"]) : {};
                  const imgSrc = editIterLcImages[lc] || savedLcMap[lc] || "";
                  return `
                    <tr>
                      <td>
                        <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.5rem;">
                          <div>
                            <strong style="color: var(--text-main);">${lc}</strong>
                            <span style="color: var(--text-muted); font-size: 0.82rem; margin-left: 0.5rem;">${desc}</span>
                          </div>
                          <span id="edit_badge_${lc}" class="tag lc-attached-badge" data-imgsrc="${imgSrc}" style="display: ${imgSrc ? "inline-flex" : "none"};" onmouseenter="window.showLcThumbPreview(event, this)" onmouseleave="window.hideLcThumbPreview()" onclick="window.hideLcThumbPreview(); window.openLightbox(formatImageSrc(this.getAttribute('data-imgsrc')))">Attached</span>
                        </div>
                      </td>
                      <td>
                        <div style="display: flex; align-items: center; gap: 0.6rem;">
                          <input type="number" step="${partStep}" id="editLC_${lc}" class="form-input" style="padding: 0.35rem 0.6rem; font-family: monospace; max-width: 145px;" value="${curVal}" oninput="window.markUnsaved(true); window.updateLiveFormTelemetry('${partName}', 'edit')">
                          <span id="editDelta_${lc}" class="live-delta-pill"></span>
                        </div>
                      </td>
                    </tr>
                  `;
                }).join("")}
              </tbody>
            </table>
          </div>
          ` : ""}

          <div style="display: flex; gap: 0.5rem; justify-content: space-between; align-items: center; margin-top: 1.5rem; flex-wrap: wrap;">
            <div style="display: flex; gap: 0.5rem;">
              <button class="btn-action danger" onclick="window.deleteIteration('${partName}', '${evalRow.Version}')">Delete Iteration</button>
              <button class="btn-action danger" onclick="window.deletePart('${partName}')">Delete Part</button>
            </div>
            <button class="btn-primary" id="btnSaveEditIterInline">Save Iteration</button>
          </div>
          `}
        </div>
      </div>

      <!-- Tab: Schematic Gallery -->
      <div class="tab-pane ${activePartTab === "tabSchematic" ? "active" : ""}" id="tabSchematic">
        ${renderGallery(evalRow, partName)}
      </div>
    `;

    elContentArea.innerHTML = html;

    // Attach Version Selectors
    const selEval = document.getElementById("selectEvalVer");
    const selRef = document.getElementById("selectRefVer");
    if (selEval) {
      selEval.addEventListener("change", (e) => {
        selectedEvalVersion = e.target.value;
        activeGalleryIndex = 0;
        renderPartView(partName);
      });
    }
    if (selRef) {
      selRef.addEventListener("change", (e) => {
        selectedRefVersion = e.target.value;
        renderPartView(partName);
      });
    }

    const hydrateTabDocsAndGdt = () => {
      if (!window.DTHub) return;
      const isOemPart = (evalRow.Subassembly || "") === "Other";
      const partDocs = docsManifest.filter((d) => d.part === partName || (isOemPart && d.part === "OEM"));
      const selPartDoc = partDocs.find((d) => d.id === activeDocId) || partDocs[0] || null;
      if (selPartDoc && activePartTab === "tabDocs") {
        window.DTHub.attachActiveDocViewerListeners(selPartDoc, {
          docsManifest,
          setActiveDocId: (id) => { activeDocId = id; },
          refresh: () => renderPartView(partName),
          showToast
        });
      }
      if (gdtShowDrawingSplit && activePartTab === "tabTolerances") {
        const partPdfs = docsManifest.filter((d) => d.ext === "pdf" && (d.part === partName || (isOemPart && d.part === "OEM")));
        const pdfCont = document.getElementById("gdtSplitPdfContainer");
        if (partPdfs.length && pdfCont) {
          window.DTHub.ensureDocBlobUrl(partPdfs[0]).then((blobInfo) => {
            const srcUrl = blobInfo ? `${blobInfo.url}#view=FitH` : `../${partPdfs[0].rel_path}#view=FitH`;
            pdfCont.innerHTML = `<iframe src="${srcUrl}" class="pdf-viewer-frame" title="${escapeHtml(partPdfs[0].title)}"></iframe>`;
          }).catch((e) => {
            pdfCont.innerHTML = `<div style="padding: 1rem; color: var(--delta-red);">Could not decrypt PDF: ${escapeHtml(e.message)}</div>`;
          });
        }
      }
    };

    // Attach Tab Navigation strictly to main-tabs-header
    elContentArea.querySelectorAll(".main-tabs-header .tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        elContentArea.querySelectorAll(".main-tabs-header .tab-btn").forEach((b) => b.classList.remove("active"));
        elContentArea.querySelectorAll(".tab-pane").forEach((p) => p.classList.remove("active"));
        btn.classList.add("active");
        const targetId = btn.getAttribute("data-tab");
        activePartTab = targetId;
        const targetPane = document.getElementById(targetId);
        if (targetPane) targetPane.classList.add("active");
        hydrateTabDocsAndGdt();
      });
    });

    // Attach listeners for inline actions & initialize live telemetry
    attachInlineFormListeners(partName, evalRow, iters);
    attachFeaListeners(evalRow, partName);
    window.updateLiveFormTelemetry(partName, "new");
    window.updateLiveFormTelemetry(partName, "edit");
    window.markUnsaved(hasUnsavedChanges);

    // Attach Timeline Workbench, Docs Hub & 2D GD&T Split PDF Listeners
    if (window.DTHub) {
      window.DTHub.attachTimelineListeners({
        partName,
        iters,
        selectedVer: timelineSelectedVer[partName] || evalRow.Version,
        getPartsData: () => partsData,
        onStageChange: () => { timelinePendingSaves = true; },
        onSelectVer: (ver) => { timelineSelectedVer[partName] = ver; renderPartView(partName); },
        onCommitCloud: async (msg) => {
          await window.DTCloud.commitFile("data/parts.json", partsData, msg);
          timelinePendingSaves = false;
          showToast("Timeline committed to Cloud!");
          buildSidebar();
          renderPartView(partName);
        },
        showToast
      });

      const fileInpDoc = document.getElementById(`fileInpDocDrop_${partName}`);
      if (fileInpDoc) {
        fileInpDoc.onchange = async (e) => {
          if (e.target.files && e.target.files.length) {
            await window.DTHub.ingestUploadedDocFiles(e.target.files, (evalRow.Subassembly || "") === "Other" ? "OEM" : partName, {
              docsManifest,
              setActiveDocId: (id) => { activeDocId = id; },
              refresh: () => { buildSidebar(); renderPartView(partName); },
              showToast
            });
            fileInpDoc.value = "";
          }
        };
      }

      const btnToggleGdtPdf = document.getElementById("btnToggleGdtPdf");
      if (btnToggleGdtPdf) {
        btnToggleGdtPdf.onclick = () => {
          gdtShowDrawingSplit = !gdtShowDrawingSplit;
          renderPartView(partName);
        };
      }

      hydrateTabDocsAndGdt();
    }
  }

  function renderSideSchematic(row) {
    const imgs = parseImagePaths(row["Image Path"]);
    if (!imgs.length) {
      return `<div style="color: var(--text-dim); font-size: 0.82rem; padding: 1rem; text-align: center;">No schematic image.</div>`;
    }
    const clean = formatImageSrc(imgs[0]);
    return `
      <div style="cursor: pointer; text-align: center; margin-top: 0.5rem;" onclick="window.openLightbox(this.querySelector('img')?.src)">
        <img src="${clean}" data-rawpath="${imgs[0]}" alt="Schematic" onerror="window.handleImageFallback(this, '${imgs[0]}')" style="max-width: 100%; max-height: 240px; object-fit: contain; border-radius: var(--radius-sm); border: 1px solid var(--border-color);">
      </div>
    `;
  }

  function attachInlineFormListeners(partName, evalRow, iters) {
    // 1. Justification Toggle & Save
    const cbJust = document.getElementById("cbIncludeJust");
    const justCont = document.getElementById("justEditorContainer");
    if (cbJust && justCont) {
      cbJust.onchange = () => {
        justCont.style.display = cbJust.checked ? "block" : "none";
      };
    }

    const btnSaveJust = document.getElementById("btnSaveJustInline");
    if (btnSaveJust) {
      btnSaveJust.onclick = async () => {
        const isEnabled = cbJust ? cbJust.checked : false;
        const txt = isEnabled && document.getElementById("textareaJustInline")
          ? document.getElementById("textareaJustInline").value.trim()
          : null;

        partsData.forEach((p) => {
          if (p["Part Name"] === partName) {
            p.Justification = txt || null;
          }
        });
        try {
          await window.DTCloud.commitFile("data/parts.json", partsData, `Update justification for ${partName}`);
          showToast(isEnabled && txt ? "Justification saved!" : "Justification disabled!");
          renderPartView(partName);
        } catch (e) {
          alert("Error saving justification: " + e.message);
        }
      };
    }

    // 2. Tolerances Toggle & Save
    const cbTol = document.getElementById("cbIncludeTol");
    const tolCont = document.getElementById("tolTableContainer");
    const btnEditTol = document.getElementById("btnEditTol");
    if (cbTol) {
      cbTol.onchange = () => {
        if (tolCont) tolCont.style.display = cbTol.checked ? "block" : "none";
        if (btnEditTol) btnEditTol.style.display = cbTol.checked ? "inline-block" : "none";
      };
    }

    const btnSaveTol = document.getElementById("btnSaveTolInline");
    if (btnSaveTol) {
      btnSaveTol.onclick = async () => {
        const isEnabled = cbTol ? cbTol.checked : false;
        if (!isEnabled) {
          partsData.forEach((p) => {
            if (p["Part Name"] === partName) {
              p["Tolerancing Data"] = null;
            }
          });
          try {
            await window.DTCloud.commitFile("data/parts.json", partsData, `Remove tolerances for ${partName}`);
            showToast("Tolerances disabled!");
            renderPartView(partName);
          } catch (e) {
            alert("Error removing tolerances: " + e.message);
          }
        } else {
          window.openTolerancesModal(partName);
        }
      };
    }

    // 3. File Browse & Drag-and-Drop Bindings (New & Edit)
    const fileNewFea = document.getElementById("fileInpNewIterFea");
    if (fileNewFea) {
      fileNewFea.onchange = (e) => {
        if (e.target.files && e.target.files[0]) {
          handleFeaScreenshotPasted(e.target.files[0], partName, "new");
        }
      };
    }

    const fileEditFea = document.getElementById("fileInpEditIterFea");
    if (fileEditFea) {
      fileEditFea.onchange = (e) => {
        if (e.target.files && e.target.files[0]) {
          handleFeaScreenshotPasted(e.target.files[0], partName, "edit");
        }
      };
    }

    const fileNewSch = document.getElementById("fileInpNewIterSchematic");
    if (fileNewSch) {
      fileNewSch.onchange = async (e) => {
        if (e.target.files && e.target.files.length) {
          await window.stageSchematicFiles(Array.from(e.target.files), "new");
          fileNewSch.value = "";
        }
      };
    }

    const fileEditSch = document.getElementById("fileInpEditIterSchematic");
    if (fileEditSch) {
      fileEditSch.onchange = async (e) => {
        if (e.target.files && e.target.files.length) {
          await window.stageSchematicFiles(Array.from(e.target.files), "edit");
          fileEditSch.value = "";
        }
      };
    }

    [
      { id: "dropzoneNewSchematic", mode: "new", type: "schematic" },
      { id: "dropzoneEditSchematic", mode: "edit", type: "schematic" },
      { id: "dropzoneNewFea", mode: "new", type: "fea" },
      { id: "dropzoneEditFea", mode: "edit", type: "fea" }
    ].forEach(({ id, mode, type }) => {
      const dz = document.getElementById(id);
      if (!dz) return;
      dz.ondragover = (e) => {
        e.preventDefault();
        window.setPasteTarget(type);
      };
      dz.ondrop = async (e) => {
        e.preventDefault();
        const files = Array.from(e.dataTransfer.files || []).filter((f) => f.type.startsWith("image/"));
        if (!files.length) return;
        if (type === "schematic") {
          await window.stageSchematicFiles(files, mode);
        } else {
          for (const f of files) {
            await handleFeaScreenshotPasted(f, partName, mode);
          }
        }
      };
    });

    // 4. Save New Iteration Button (Atomic Batch Commit, 100% Blank Inheritance)
    const btnSaveNew = document.getElementById("btnSaveNewIterInline");
    if (btnSaveNew) {
      btnSaveNew.onclick = async () => {
        if (btnSaveNew.disabled) return;
        const v = document.getElementById("newIterVer").value.trim();
        const w = parseFloat(document.getElementById("newIterWeight").value) || 0;
        const desc = document.getElementById("newIterDesc").value.trim();
        const specs = document.getElementById("newIterSpecs").value.trim();

        if (!v) {
          alert("Version string is required.");
          return;
        }
        if (iters.some((it) => String(it.Version) === v)) {
          alert("Version " + v + " already exists for this part.");
          return;
        }

        btnSaveNew.disabled = true;
        const origBtnText = btnSaveNew.textContent;
        btnSaveNew.textContent = "Preparing...";

        const feaCfg = getPartFeaConfig(partName);
        const partLcs = feaCfg ? feaCfg.lcs : [];

        const stiffObj = {};
        if (partLcs.length) {
          partLcs.forEach((lc) => {
            const inp = document.getElementById("newLC_" + lc);
            stiffObj[lc] = inp ? parseFloat(inp.value) || 0 : 0;
          });
        }

        const latest = iters[iters.length - 1] || {};
        const now = new Date().toISOString().replace("T", " ").slice(0, 19);
        const vClean = formatVersion(v).replace(/[^a-zA-Z0-9_-]/g, "_");
        const timestamp = new Date().toISOString().replace(/[-:T.]/g, "").slice(0, 14);

        const batchFiles = [];
        const finalLcImages = {};

        for (const [lc, imgVal] of Object.entries(newIterLcImages)) {
          if (typeof imgVal === "string" && imgVal.startsWith("data:image")) {
            const filename = `images/${partName}_${vClean}_${lc}_${timestamp}.png`;
            localImageCache.set(filename, imgVal);
            batchFiles.push({ path: filename, base64: imgVal });
            finalLcImages[lc] = filename;
          } else if (imgVal) {
            finalLcImages[lc] = imgVal;
          }
        }

        const finalSchematics = [];
        newIterSchematics.forEach((imgVal, idx) => {
          if (typeof imgVal === "string" && imgVal.startsWith("data:image")) {
            const filename = `images/${partName}_${vClean}_${timestamp}_sch${idx + 1}.png`;
            localImageCache.set(filename, imgVal);
            batchFiles.push({ path: filename, base64: imgVal });
            finalSchematics.push(filename);
          } else if (imgVal) {
            finalSchematics.push(imgVal);
          }
        });

        const newRow = {
          Subassembly: latest.Subassembly || "Drivetrain",
          "Part Name": partName,
          Version: v,
          Date: now,
          "Weight (g)": w,
          Description: desc,
          Specifications: specs,
          "Image Path": formatImagePaths(finalSchematics),
          "Stiffness Data": partLcs.length ? JSON.stringify(stiffObj) : null,
          "LC Images": Object.keys(finalLcImages).length ? JSON.stringify(finalLcImages) : null,
          "Tolerancing Data": latest["Tolerancing Data"] || null,
          Justification: latest["Justification"] || null
        };

        partsData.push(newRow);
        batchFiles.push({ path: "data/parts.json", json: partsData });

        try {
          await window.DTCloud.commitBatch(batchFiles, `Add ${partName} v${v}`, (msg) => {
            btnSaveNew.textContent = msg;
          });
          selectedEvalVersion = v;
          newIterLcImages = {};
          newIterSchematics = [];
          newIterDraft = { part: partName, weight: "", desc: "", specs: "", stiff: {} };
          window.markUnsaved(false);
          activePartTab = "tabOverview";
          buildSidebar();
          renderPartView(partName);
          showToast(`Iteration v${v} saved!`);
        } catch (e) {
          partsData.pop();
          btnSaveNew.disabled = false;
          btnSaveNew.textContent = origBtnText;
          alert("Error saving iteration: " + e.message);
        }
      };
    }

    // 5. Edit Iteration Selector & Atomic Batch Save Button
    const editSelVer = document.getElementById("editSelectVer");
    if (editSelVer) {
      editSelVer.onchange = (e) => {
        selectedEvalVersion = e.target.value;
        renderPartView(partName);
      };
    }

    const btnSaveEdit = document.getElementById("btnSaveEditIterInline");
    if (btnSaveEdit) {
      btnSaveEdit.onclick = async () => {
        if (btnSaveEdit.disabled) return;
        const targetVer = editSelVer ? editSelVer.value : evalRow.Version;
        const row = partsData.find((p) => p["Part Name"] === partName && String(p.Version) === String(targetVer));
        if (!row) return;

        btnSaveEdit.disabled = true;
        const origBtnText = btnSaveEdit.textContent;
        btnSaveEdit.textContent = "Preparing...";

        const w = parseFloat(document.getElementById("editIterWeight").value) || 0;
        const desc = document.getElementById("editIterDesc").value.trim();
        const specs = document.getElementById("editIterSpecs").value.trim();

        row["Weight (g)"] = w;
        row.Description = desc;
        row.Specifications = specs;

        const feaCfg = getPartFeaConfig(partName);
        const partLcs = feaCfg ? feaCfg.lcs : [];

        if (partLcs.length) {
          const stiffObj = {};
          partLcs.forEach((lc) => {
            const inp = document.getElementById("editLC_" + lc);
            stiffObj[lc] = inp ? parseFloat(inp.value) || 0 : 0;
          });
          row["Stiffness Data"] = JSON.stringify(stiffObj);
        }

        const vClean = formatVersion(targetVer).replace(/[^a-zA-Z0-9_-]/g, "_");
        const timestamp = new Date().toISOString().replace(/[-:T.]/g, "").slice(0, 14);
        const batchFiles = [];

        if (Object.keys(editIterLcImages).length) {
          let curLc = {};
          try {
            if (row["LC Images"]) curLc = JSON.parse(row["LC Images"]);
          } catch (e) {}

          for (const [lc, imgVal] of Object.entries(editIterLcImages)) {
            if (typeof imgVal === "string" && imgVal.startsWith("data:image")) {
              const filename = `images/${partName}_${vClean}_${lc}_${timestamp}.png`;
              localImageCache.set(filename, imgVal);
              batchFiles.push({ path: filename, base64: imgVal });
              curLc[lc] = filename;
            } else if (imgVal) {
              curLc[lc] = imgVal;
            }
          }
          row["LC Images"] = JSON.stringify(curLc);
        }

        if (Array.isArray(editIterSchematics)) {
          const finalEditSchematics = [];
          editIterSchematics.forEach((imgVal, idx) => {
            if (typeof imgVal === "string" && imgVal.startsWith("data:image")) {
              const filename = `images/${partName}_${vClean}_${timestamp}_sch${idx + 1}.png`;
              localImageCache.set(filename, imgVal);
              batchFiles.push({ path: filename, base64: imgVal });
              finalEditSchematics.push(filename);
            } else if (imgVal) {
              finalEditSchematics.push(imgVal);
            }
          });
          row["Image Path"] = formatImagePaths(finalEditSchematics);
        }

        batchFiles.push({ path: "data/parts.json", json: partsData });

        try {
          await window.DTCloud.commitBatch(batchFiles, `Update ${partName} v${targetVer}`, (msg) => {
            btnSaveEdit.textContent = msg;
          });
          editIterLcImages = {};
          editStagedPartVer = null;
          window.markUnsaved(false);
          activePartTab = "tabOverview";
          renderPartView(partName);
          showToast(`Iteration ${formatVersion(targetVer)} updated!`);
        } catch (e) {
          btnSaveEdit.disabled = false;
          btnSaveEdit.textContent = origBtnText;
          alert("Error saving iteration: " + e.message);
        }
      };
    }
  }

  // Global paste listener for Instant Zero-Popup Ctrl+V (Routes to CAD Schematics or FEA OCR)
  window.addEventListener("paste", async (e) => {
    if (!currentView || currentView === "assembly" || currentView === "requirements" || currentView === "changelog" || currentView === "docs" || currentView === "trash") {
      return;
    }
    if (!isEditor()) return;
    if (activePartTab !== "tabNewIter" && activePartTab !== "tabEdit") {
      return;
    }

    if (e.clipboardData && e.clipboardData.items) {
      const imageFiles = [];
      for (const item of e.clipboardData.items) {
        if (item.type.indexOf("image") !== -1) {
          const file = item.getAsFile();
          if (file) imageFiles.push(file);
        }
      }
      if (imageFiles.length) {
        e.preventDefault();
        const mode = activePartTab === "tabNewIter" ? "new" : "edit";
        if (activePasteTarget === "schematic") {
          await window.stageSchematicFiles(imageFiles, mode);
        } else {
          for (const f of imageFiles) {
            await handleFeaScreenshotPasted(f, currentView, mode);
          }
        }
      }
    }
  });

  // Specifications parser
  function renderSpecsRows(specStr) {
    if (!specStr || !String(specStr).trim()) {
      return `<tr><td colspan="2" style="color: var(--text-dim);">No specifications defined.</td></tr>`;
    }
    const lines = String(specStr).split("\n");
    return lines
      .map((l) => {
        if (l.includes(":")) {
          const parts = l.split(":");
          return `<tr><td><strong>${parts[0].trim()}</strong></td><td>${parts.slice(1).join(":").trim()}</td></tr>`;
        }
        return `<tr><td colspan="2">${l.trim()}</td></tr>`;
      })
      .join("");
  }

  // Tolerancing parser
  function renderTolRows(tolData) {
    if (!tolData) return `<tr><td colspan="4" style="color: var(--text-dim);">No GD&T tolerances specified.</td></tr>`;
    let records = [];
    try {
      if (typeof tolData === "string") {
        records = JSON.parse(tolData);
      } else if (Array.isArray(tolData)) {
        records = tolData;
      }
    } catch (e) {
      return `<tr><td colspan="4" style="color: var(--text-dim);">Invalid GD&T format.</td></tr>`;
    }

    if (!records.length) {
      return `<tr><td colspan="4" style="color: var(--text-dim);">No GD&T tolerances specified.</td></tr>`;
    }

    return records
      .map(
        (r) => `
        <tr>
          <td><strong>${r["Interface / Feature"] || r["Interface / Elemento"] || "—"}</strong></td>
          <td class="mono">${r["Nominal (mm)"] || "—"}</td>
          <td class="mono">${r["Fit / Tolerance"] || r["Ajuste / Tolerância"] || "—"}</td>
          <td style="color: var(--text-muted);">${r["Roughness / Notes"] || r["Rugosidade / Notas"] || "—"}</td>
        </tr>
      `
      )
      .join("");
  }

  // Parse LC Images dictionary
  function parseLcImages(raw) {
    if (!raw) return {};
    if (typeof raw === "object") return raw;
    try {
      return JSON.parse(raw) || {};
    } catch (e) {
      return {};
    }
  }

  // FEA Displacements Table Renderer
  function renderFEATable(evalRow, refRow, showFull = false) {
    let evalStiff = {};
    let refStiff = {};
    try {
      if (evalRow["Stiffness Data"]) evalStiff = JSON.parse(evalRow["Stiffness Data"]);
      if (refRow["Stiffness Data"]) refStiff = JSON.parse(refRow["Stiffness Data"]);
    } catch (e) {}

    const partName = evalRow["Part Name"];
    const feaCfg = getPartFeaConfig(partName);
    let lcKeys = Object.keys(evalStiff).length ? Object.keys(evalStiff) : Object.keys(refStiff);
    if (!lcKeys.length) {
      if (feaCfg) {
        lcKeys = feaCfg.lcs;
      } else {
        const fallbackMsg = `
          <h3 style="font-size: 1rem; margin: 1.5rem 0 0.5rem;">FEA Displacements</h3>
          <p style="color: var(--text-dim); font-size: 0.88rem;">No FEA load-case displacement data recorded for this iteration.</p>
        `;
        return showFull ? fallbackMsg + renderFeaScreenshots(evalRow, refRow) : fallbackMsg;
      }
    }

    const descMap = feaCfg ? feaCfg.descMap : {
      LC1: "Pure Braking",
      LC2: "Pure Acceleration",
      LC3: "Pure Cornering",
      LC4: "Braking + Cornering 1",
      LC5: "Braking + Cornering 2",
      LC6: "Acceleration + Cornering 1",
      LC7: "Acceleration + Cornering 2",
      LC8: "1kN Fy",
      LC9: "-1kN Fy"
    };

    const decimals = feaCfg ? feaCfg.decimals : 4;

    let rowsHtml = "";
    lcKeys.forEach((lc) => {
      const eVal = typeof evalStiff[lc] === "object" ? evalStiff[lc].disp : parseFloat(evalStiff[lc] || 0);
      const rVal = typeof refStiff[lc] === "object" ? refStiff[lc].disp : parseFloat(refStiff[lc] || 0);
      const diff = eVal - rVal;
      const pct = rVal > 0 ? (diff / rVal) * 100 : 0;
      const isZero = Math.abs(diff) < 1e-7;
      const deltaClass = isZero ? "delta-neutral" : (diff < 0 ? "delta-good" : "delta-bad");

      rowsHtml += `
        <tr>
          <td><strong>${lc}</strong></td>
          <td style="color: var(--text-muted); font-size: 0.82rem;">${descMap[lc] || lc}</td>
          <td class="mono">${eVal.toFixed(decimals)} mm</td>
          <td class="mono">${rVal.toFixed(decimals)} mm</td>
          <td class="mono ${deltaClass}">
            <strong>${isZero ? "0.0" : (diff <= 0 ? "" : "+")}${diff.toFixed(decimals)} mm</strong>
          </td>
          <td class="mono ${deltaClass}">
            <strong>${isZero ? "0.0%" : (diff <= 0 ? "" : "+") + pct.toFixed(1) + "%"}</strong>
          </td>
        </tr>
      `;
    });

    let html = `
      <div style="display: flex; justify-content: space-between; align-items: center; margin: 1.5rem 0 0.5rem;">
        <h3 style="font-size: 1rem; margin: 0;">FEA Displacements</h3>
        <button type="button" class="btn-copy-md" onclick="window.copyTableMarkdown(this, 'fea', '${evalRow["Part Name"]}')">Copy Table</button>
      </div>
      <div class="card-table-wrapper">
        <table class="styled-table">
          <thead>
            <tr>
              <th>Load Case</th>
              <th>Description</th>
              <th>${formatVersion(evalRow.Version)}</th>
              <th>${formatVersion(refRow.Version)}</th>
              <th>Diff (mm)</th>
              <th>%</th>
            </tr>
          </thead>
          <tbody>
            ${rowsHtml}
          </tbody>
        </table>
      </div>
    `;

    if (showFull) {
      html += renderFeaScreenshots(evalRow, refRow);
    }

    return html;
  }

  function renderFeaScreenshots(evalRow, refRow) {
    const evalLcMap = parseLcImages(evalRow["LC Images"]);
    const refLcMap = parseLcImages(refRow["LC Images"]);
    const partName = evalRow["Part Name"];

    const feaCfg = getPartFeaConfig(partName);
    let allLcs = [];
    if (feaCfg) {
      allLcs = feaCfg.lcs;
    } else {
      allLcs = Array.from(new Set([...Object.keys(evalLcMap), ...Object.keys(refLcMap)]));
    }

    const availLcs = allLcs.filter(lc => evalLcMap[lc] || refLcMap[lc]);
    if (!availLcs.length) {
      return `
        <div style="margin-top: 1.5rem; padding: 2rem; text-align: center; background: var(--bg-card); border: 1px solid var(--border-color); border-radius: var(--radius-md); color: var(--text-dim);">
          No FEA screenshots attached.
        </div>
      `;
    }

    if (!availLcs.includes(activeFeaLc)) {
      activeFeaLc = availLcs[0];
    }

    const evalImg = evalLcMap[activeFeaLc];
    const refImg = refLcMap[activeFeaLc];

    const cleanEval = evalImg ? formatImageSrc(evalImg) : null;
    const cleanRef = refImg ? formatImageSrc(refImg) : null;
    const isDistinct = String(evalRow.Version) !== String(refRow.Version);

    let html = `
      <div style="margin-top: 1.5rem;" id="feaScreenshotsContainer">
        <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.75rem; flex-wrap: wrap; gap: 0.5rem;">
          <h3 style="font-size: 1rem; margin: 0;">FEA Screenshots</h3>
          ${isDistinct && cleanRef && cleanEval ? `
          <div class="fea-mode-toggle">
            <button type="button" class="fea-mode-btn ${feaCompareMode === "side" ? "active" : ""}" onclick="window.setFeaCompareMode('side')">Side by Side</button>
            <button type="button" class="fea-mode-btn ${feaCompareMode === "flip" ? "active" : ""}" onclick="window.setFeaCompareMode('flip')">Flip Overlay</button>
          </div>
          ` : ""}
        </div>
        <div class="fea-lc-header">
          ${availLcs.map(lc => `
            <button class="fea-lc-btn ${lc === activeFeaLc ? "active" : ""}" onclick="window.selectFeaLc('${lc}')">${lc}</button>
          `).join("")}
        </div>
    `;

    if (isDistinct && cleanRef && cleanEval) {
      if (feaCompareMode === "flip") {
        const showingRef = feaFlipShowRef;
        const activeSrc = showingRef ? cleanRef : cleanEval;
        const activeRaw = showingRef ? refImg : evalImg;
        const activeLabel = showingRef
          ? `Baseline: ${formatVersion(refRow.Version)} (${activeFeaLc})`
          : `Evaluated: ${formatVersion(evalRow.Version)} (${activeFeaLc})`;
        html += `
          <div class="card-table-wrapper" style="padding: 0.85rem; text-align: center;">
            <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.6rem; flex-wrap: wrap; gap: 0.5rem;">
              <span class="badge" style="background: ${showingRef ? "rgba(255,255,255,0.06)" : "rgba(34, 197, 94, 0.15)"}; color: ${showingRef ? "var(--text-muted)" : "var(--delta-green)"}; border: 1px solid ${showingRef ? "var(--border-color)" : "rgba(34, 197, 94, 0.35)"}; padding: 3px 10px; border-radius: 4px; font-size: 0.8rem; font-weight: 700;">
                ${activeLabel}
              </span>
              <div style="display: flex; gap: 0.5rem;">
                <button type="button" class="btn-action" onclick="window.toggleFeaFlipSource()">Flip (${showingRef ? "Show " + formatVersion(evalRow.Version) : "Show " + formatVersion(refRow.Version)})</button>
                <button type="button" class="btn-action" onclick="window.openLightbox('${activeSrc}')">Zoom</button>
              </div>
            </div>
            <div class="gallery-viewport" style="min-height: 300px; padding: 0.5rem; cursor: pointer;" onclick="window.toggleFeaFlipSource()" title="Click image to flip between Baseline and Evaluated">
              <img src="${activeSrc}" data-rawpath="${activeRaw}" alt="${activeLabel}" onerror="window.handleImageFallback(this, '${activeRaw}')" class="gallery-main-img" style="max-height: 500px; max-width: 100%; width: auto; height: auto; object-fit: contain;">
            </div>
          </div>
        `;
      } else {
        html += `
          <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 1rem;">
            <div class="card-table-wrapper" style="padding: 0.75rem; text-align: center;">
              <div style="font-size: 0.82rem; font-weight: 600; color: var(--text-muted); margin-bottom: 0.5rem;">
                Baseline: ${formatVersion(refRow.Version)} (${activeFeaLc})
              </div>
              <div class="gallery-viewport" style="min-height: 260px; padding: 0.5rem;" onclick="window.openLightbox(this.querySelector('img')?.src)">
                <img src="${cleanRef}" data-rawpath="${refImg}" alt="${activeFeaLc} Baseline" onerror="window.handleImageFallback(this, '${refImg}')" class="gallery-main-img" style="max-height: 440px; max-width: 100%; width: auto; height: auto; object-fit: contain;">
              </div>
            </div>
            <div class="card-table-wrapper" style="padding: 0.75rem; text-align: center;">
              <div style="font-size: 0.82rem; font-weight: 600; color: var(--text-main); margin-bottom: 0.5rem;">
                Evaluated: ${formatVersion(evalRow.Version)} (${activeFeaLc})
              </div>
              <div class="gallery-viewport" style="min-height: 260px; padding: 0.5rem;" onclick="window.openLightbox(this.querySelector('img')?.src)">
                <img src="${cleanEval}" data-rawpath="${evalImg}" alt="${activeFeaLc} Evaluated" onerror="window.handleImageFallback(this, '${evalImg}')" class="gallery-main-img" style="max-height: 440px; max-width: 100%; width: auto; height: auto; object-fit: contain;">
              </div>
            </div>
          </div>
        `;
      }
    } else if (cleanEval) {
      html += `
        <div class="card-table-wrapper" style="padding: 0.75rem; text-align: center;">
          <div style="font-size: 0.82rem; font-weight: 600; color: var(--text-muted); margin-bottom: 0.5rem;">
            ${formatVersion(evalRow.Version)} (${activeFeaLc})
          </div>
          <div class="gallery-viewport" style="min-height: 300px; padding: 0.5rem;" onclick="window.openLightbox(this.querySelector('img')?.src)">
            <img src="${cleanEval}" data-rawpath="${evalImg}" alt="${activeFeaLc}" onerror="window.handleImageFallback(this, '${evalImg}')" class="gallery-main-img" style="max-height: 500px; max-width: 100%; width: auto; height: auto; object-fit: contain;">
          </div>
        </div>
      `;
    } else if (cleanRef) {
      html += `
        <div class="card-table-wrapper" style="padding: 0.75rem; text-align: center;">
          <div style="font-size: 0.82rem; font-weight: 600; color: var(--text-muted); margin-bottom: 0.5rem;">
            ${formatVersion(refRow.Version)} (${activeFeaLc})
          </div>
          <div class="gallery-viewport" style="min-height: 300px; padding: 0.5rem;" onclick="window.openLightbox(this.querySelector('img')?.src)">
            <img src="${cleanRef}" data-rawpath="${refImg}" alt="${activeFeaLc}" onerror="window.handleImageFallback(this, '${refImg}')" class="gallery-main-img" style="max-height: 500px; max-width: 100%; width: auto; height: auto; object-fit: contain;">
          </div>
        </div>
      `;
    }

    if (isEditor()) {
      html += `
        <div style="margin-top: 1rem; display: flex; justify-content: flex-end;">
          <input type="file" id="inputUploadFeaLc" accept="image/*" style="display: none;">
          <button class="btn-action" onclick="document.getElementById('inputUploadFeaLc').click()">Upload ${activeFeaLc}</button>
        </div>
      `;
    }

    html += `</div>`;
    return html;
  }

  function attachFeaListeners(evalRow, partName) {
    const fileInp = document.getElementById("inputUploadFeaLc");
    if (!fileInp) return;

    fileInp.onchange = async () => {
      const file = fileInp.files[0];
      if (!file) return;

      try {
        const dataUrl = await downscaleImage(file, 1920, 1080);
        const timestamp = new Date().toISOString().replace(/[-:T.]/g, "").slice(0, 14);
        const vClean = formatVersion(evalRow.Version).replace(/[^a-zA-Z0-9_-]/g, "_");
        const filename = `images/${partName}_${vClean}_${activeFeaLc}_${timestamp}.png`;

        localImageCache.set(filename, dataUrl);

        const lcMap = parseLcImages(evalRow["LC Images"]);
        lcMap[activeFeaLc] = filename;
        evalRow["LC Images"] = JSON.stringify(lcMap);

        await window.DTCloud.commitBatch([
          { path: filename, base64: dataUrl },
          { path: "data/parts.json", json: partsData }
        ], `Update ${activeFeaLc} for ${partName} ${evalRow.Version}`);
        renderPartView(partName);
      } catch (err) {
        alert("Upload error: " + err.message);
      }
    };
  }

  function refreshFeaScreenshotsDOM() {
    const iters = partsData.filter((p) => p["Part Name"] === currentView);
    if (!iters.length) return;
    const evalRow = iters.find((p) => String(p.Version) === String(selectedEvalVersion)) || iters[iters.length - 1];
    const refRow = iters.find((p) => String(p.Version) === String(selectedRefVersion)) || iters[0];
    const container = document.getElementById("feaScreenshotsContainer");
    if (container) {
      const tempDiv = document.createElement("div");
      tempDiv.innerHTML = renderFeaScreenshots(evalRow, refRow);
      const inner = tempDiv.querySelector("#feaScreenshotsContainer");
      if (inner) {
        container.innerHTML = inner.innerHTML;
        attachFeaListeners(evalRow, currentView);
        return;
      }
    }
    renderCurrentView();
  }

  window.selectFeaLc = function (lc) {
    activeFeaLc = lc;
    refreshFeaScreenshotsDOM();
  };

  window.setFeaCompareMode = function (mode) {
    feaCompareMode = mode === "flip" ? "flip" : "side";
    feaFlipShowRef = false;
    refreshFeaScreenshotsDOM();
  };

  window.toggleFeaFlipSource = function () {
    feaFlipShowRef = !feaFlipShowRef;
    refreshFeaScreenshotsDOM();
  };

  // Multi-image Read-Only Gallery Renderer (Add/Remove is exclusively in New Iteration and Edit)
  function renderGallery(evalRow) {
    const images = parseImagePaths(evalRow["Image Path"]);
    if (activeGalleryIndex >= images.length) {
      activeGalleryIndex = Math.max(0, images.length - 1);
    }

    const currentImg = images[activeGalleryIndex];
    const currentClean = currentImg ? formatImageSrc(currentImg) : "";

    let html = `<div class="gallery-container">`;

    if (images.length > 0) {
      html += `
        <div class="gallery-viewport" onclick="window.openLightbox(this.querySelector('img')?.src)">
          <img src="${currentClean}" data-rawpath="${currentImg}" alt="CAD Schematic" class="gallery-main-img" onerror="window.handleImageFallback(this, '${currentImg}')">
          <span class="gallery-count-badge">${activeGalleryIndex + 1} / ${images.length}</span>
        </div>
      `;

      if (images.length > 1) {
        html += `
          <div class="gallery-filmstrip">
            ${images.map((imgP, i) => {
              const cleanThumb = formatImageSrc(imgP);
              const isActive = i === activeGalleryIndex ? "active" : "";
              return `
                <div class="gallery-thumb-item">
                  <img src="${cleanThumb}" data-rawpath="${imgP}" alt="Thumbnail ${i + 1}" class="gallery-thumb ${isActive}" onerror="window.handleImageFallback(this, '${imgP}')" onclick="window.selectGalleryImage(${i})">
                </div>
              `;
            }).join("")}
          </div>
        `;
      }
    } else {
      html += `
        <div style="padding: 3rem; text-align: center; background: var(--bg-card); border: 1px solid var(--border-color); border-radius: var(--radius-md); color: var(--text-dim);">
          No CAD schematic attached for this iteration. Add photos in Edit or New Iteration.
        </div>
      `;
    }

    html += `</div>`;
    return html;
  }

  window.selectGalleryImage = function (index) {
    activeGalleryIndex = index;
    renderCurrentView();
  };

  // Upload multiple images with downscaling
  async function uploadImagesToIteration(files, evalRow, partName) {
    const existingImages = parseImagePaths(evalRow["Image Path"]);
    const vStr = formatVersion(evalRow.Version);
    const versionClean = vStr.replace(/[^a-zA-Z0-9_-]/g, "_");

    for (let i = 0; i < files.length; i++) {
      const file = files[i];
      try {
        const dataUrl = await downscaleImage(file, 1920, 1080);
        const timestamp = new Date().toISOString().replace(/[-:T.]/g, "").slice(0, 14);
        const filename = `images/${partName}_${versionClean}_${timestamp}_${i + 1}.png`;

        localImageCache.set(filename, dataUrl);

        if (window.DTCloud && window.DTCloud.isConfigured()) {
          await window.DTCloud.commitBinaryFile(filename, dataUrl, `Upload ${filename}`);
          existingImages.push(filename);
        } else {
          existingImages.push(dataUrl);
        }
      } catch (err) {
        console.error("Image upload failed:", err);
        alert("Image upload error: " + err.message);
      }
    }

    evalRow["Image Path"] = formatImagePaths(existingImages);
    try {
      await window.DTCloud.commitFile("data/parts.json", partsData, `Attach images to ${partName} ${evalRow.Version}`);
      activeGalleryIndex = existingImages.length - 1;
      renderPartView(partName);
    } catch (err) {
      alert("Error saving iteration images: " + err.message);
    }
  }

  // Lightbox Modal (Click-to-zoom)
  window.openLightbox = function (imgSrc) {
    if (!imgSrc) return;
    elModalContainer.innerHTML = `
      <div class="lightbox-modal" onclick="window.closeLightbox()">
        <button class="lightbox-close" onclick="window.closeLightbox()">Close</button>
        <img src="${imgSrc}" class="lightbox-img" onclick="event.stopPropagation();">
      </div>
    `;

    window.onkeydown = (e) => {
      if (e.key === "Escape") window.closeLightbox();
    };
  };

  window.closeLightbox = function () {
    elModalContainer.innerHTML = "";
    window.onkeydown = null;
  };

  // Cloud Settings Modal
  function openCloudSettingsModal() {
    const cfg = window.DTCloud.getConfig();
    const vaultHtml = window.DTHub ? window.DTHub.renderVaultSettingsSection(isVaultEncryptedRemote) : "";
    elModalContainer.innerHTML = `
      <div class="modal-overlay open" id="modalCloud">
        <div class="modal-box modal-lg">
          <div class="modal-header">
            <h2 class="modal-title">Cloud Settings &amp; Security Vault</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <p style="color: var(--text-muted); font-size: 0.85rem; margin-bottom: 1rem;">
            Configure your GitHub Personal Access Token to unlock editor permissions and 24/7 synchronization.
          </p>
          <div class="form-group">
            <label for="inputToken">Access Token</label>
            <input type="password" id="inputToken" class="form-input" placeholder="ghp_xxxxxxxxxxxxxxxxxxxx" value="${cfg.token || ""}">
          </div>
          <div class="form-group">
            <label for="inputRepo">Repository</label>
            <input type="text" id="inputRepo" class="form-input" value="${cfg.repo || "diogoribeir07/fst16-drivetrain"}">
          </div>
          <div class="form-group">
            <label for="inputBranch">Branch</label>
            <input type="text" id="inputBranch" class="form-input" value="${cfg.branch || "main"}">
          </div>
          ${vaultHtml}
          <div style="display: flex; gap: 0.5rem; justify-content: flex-end; margin-top: 1.5rem;">
            <button class="btn-secondary" onclick="window.closeModal()">Cancel</button>
            <button class="btn-primary" id="btnSaveCloudCfg">Save Settings</button>
          </div>
        </div>
      </div>
    `;

    document.getElementById("btnSaveCloudCfg").onclick = () => {
      const tok = document.getElementById("inputToken").value.trim();
      const rep = document.getElementById("inputRepo").value.trim();
      const br = document.getElementById("inputBranch").value.trim();
      window.DTCloud.saveConfig(tok, rep, br);
      const vp = document.getElementById("inputVaultPass")?.value?.trim();
      const rem = document.getElementById("cbRememberVaultPass")?.checked !== false;
      if (vp !== undefined && vp !== "") {
        window.DTCloud.setVaultPassword(vp, rem);
      }
      window.closeModal();
      showToast("Settings saved successfully.");
      init();
    };

    const btnEncrypt = document.getElementById("btnEncryptRemoteVault");
    if (btnEncrypt && window.DTHub) {
      btnEncrypt.onclick = async () => {
        const tok = document.getElementById("inputToken").value.trim();
        const rep = document.getElementById("inputRepo").value.trim();
        const br = document.getElementById("inputBranch").value.trim();
        window.DTCloud.saveConfig(tok, rep, br);

        const vp = document.getElementById("inputVaultPass")?.value?.trim();
        const rem = document.getElementById("cbRememberVaultPass")?.checked !== false;
        const stEl = document.getElementById("vaultActionStatus");
        btnEncrypt.disabled = true;
        try {
          await window.DTHub.encryptAllRemoteData({
            getPartsData: () => partsData,
            getAssembliesData: () => assembliesData,
            getRequirementsData: () => requirementsData,
            getTrashData: () => trashData,
            getDocsManifest: () => docsManifest
          }, vp, rem, stEl);
          isVaultEncryptedRemote = true;
          if (stEl) stEl.innerHTML = `<span style="color: var(--delta-green);">Success! Remote database &amp; docs encrypted with AES-256-GCM.</span>`;
          showToast("Remote Vault Encrypted!");
        } catch (err) {
          if (stEl) stEl.innerHTML = `<span style="color: var(--delta-red);">${escapeHtml(err.message)}</span>`;
        } finally {
          btnEncrypt.disabled = false;
        }
      };
    }

    const btnLock = document.getElementById("btnLockVaultSession");
    if (btnLock) {
      btnLock.onclick = () => {
        window.DTCloud.setVaultPassword("", false);
        window.closeModal();
        init();
      };
    }
  }

  // Modal Closer
  window.closeModal = function () {
    elModalContainer.innerHTML = "";
  };

  // Modal: + New Iteration (Clones previous iteration)
  window.openNewIterationModal = function (partName) {
    if (!isEditor()) return;
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    const latest = iters[iters.length - 1] || {};

    const nextVer = incrementVersion(latest.Version || "1.0");
    const feaCfg = getPartFeaConfig(partName);
    const partLcs = feaCfg ? feaCfg.lcs : [];
    const partStep = feaCfg ? feaCfg.step : "0.0001";

    let latestStiff = {};
    try {
      if (latest["Stiffness Data"]) latestStiff = JSON.parse(latest["Stiffness Data"]);
    } catch (e) {}

    let lcInputsHtml = "";
    if (partLcs.length) {
      lcInputsHtml = `
        <h4 style="font-size: 0.9rem; margin: 1rem 0 0.5rem;">FEA Displacements</h4>
        <div class="form-row">
          ${partLcs.map((lc) => {
            const curVal = typeof latestStiff[lc] === "object" ? latestStiff[lc].disp : (latestStiff[lc] || 0.0);
            return `
              <div class="form-group">
                <label for="inputLC_${lc}">${lc} (mm)</label>
                <input type="number" step="${partStep}" id="inputLC_${lc}" class="form-input" value="${curVal}">
              </div>
            `;
          }).join("")}
        </div>
      `;
    }

    elModalContainer.innerHTML = `
      <div class="modal-overlay open">
        <div class="modal-box modal-lg">
          <div class="modal-header">
            <h2 class="modal-title">New Iteration</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <div class="form-row">
            <div class="form-group">
              <label>Part Name</label>
              <input type="text" class="form-input" value="${partName}" disabled>
            </div>
            <div class="form-group">
              <label for="inputNewVer">Version</label>
              <input type="text" id="inputNewVer" class="form-input" value="${nextVer}">
            </div>
            <div class="form-group">
              <label for="inputNewWeight">Weight (g)</label>
              <input type="number" step="0.1" id="inputNewWeight" class="form-input" value="${parseFloat(latest["Weight (g)"] || 0)}">
            </div>
          </div>
          <div class="form-group">
            <label for="inputNewDesc">Description</label>
            <textarea id="inputNewDesc" class="form-textarea" rows="3" placeholder="Iteration description">${escapeHtml(latest.Description || "")}</textarea>
          </div>
          <div class="form-group">
            <label for="inputNewSpecs">Specifications</label>
            <textarea id="inputNewSpecs" class="form-textarea" placeholder="Feature: Value">${latest.Specifications || ""}</textarea>
          </div>
          ${lcInputsHtml}
          <div style="display: flex; gap: 0.5rem; justify-content: flex-end; margin-top: 1.5rem;">
            <button class="btn-secondary" onclick="window.closeModal()">Cancel</button>
            <button class="btn-primary" id="btnSaveNewIter">Save Iteration</button>
          </div>
        </div>
      </div>
    `;

    document.getElementById("btnSaveNewIter").onclick = async () => {
      const v = document.getElementById("inputNewVer").value.trim();
      const w = parseFloat(document.getElementById("inputNewWeight").value) || 0;
      const desc = document.getElementById("inputNewDesc").value.trim();
      const specs = document.getElementById("inputNewSpecs").value.trim();

      if (!v) {
        alert("Version string is required.");
        return;
      }

      // Check if version already exists
      if (iters.some((it) => String(it.Version) === v)) {
        alert("Version " + v + " already exists for this part.");
        return;
      }

      const stiffObj = {};
      if (partLcs.length) {
        partLcs.forEach((lc) => {
          const inp = document.getElementById(`inputLC_${lc}`);
          stiffObj[lc] = inp ? parseFloat(inp.value) || 0 : 0;
        });
      }

      const now = new Date().toISOString().replace("T", " ").slice(0, 19);
      const newRow = {
        "Subassembly": latest.Subassembly || "Drivetrain",
        "Part Name": partName,
        "Version": v,
        "Date": now,
        "Weight (g)": w,
        "Description": desc,
        "Specifications": specs,
        "Image Path": latest["Image Path"] || null,
        "Stiffness Data": partLcs.length ? JSON.stringify(stiffObj) : latest["Stiffness Data"],
        "LC Images": latest["LC Images"] || null,
        "Tolerancing Data": latest["Tolerancing Data"] || null,
        "Justification": latest["Justification"] || null
      };

      partsData.push(newRow);
      try {
        await window.DTCloud.commitFile("data/parts.json", partsData, `Add ${partName} v${v}`);
        selectedEvalVersion = v;
        window.closeModal();
        buildSidebar();
        renderPartView(partName);
      } catch (e) {
        alert("Error saving new iteration: " + e.message);
      }
    };
  };

  // Helper to increment version string (e.g. 1.0 -> 1.1)
  function incrementVersion(verStr) {
    const clean = String(verStr).replace(/^v/i, "").trim();
    const parts = clean.split(".");
    if (parts.length >= 2) {
      const last = parseInt(parts[parts.length - 1], 10);
      if (!isNaN(last)) {
        parts[parts.length - 1] = String(last + 1);
        return parts.join(".");
      }
    }
    const num = parseFloat(clean);
    if (!isNaN(num)) {
      return (num + 0.1).toFixed(1);
    }
    return clean + "_new";
  }

  // Modal: Edit Iteration
  window.openEditIterationModal = function (partName, version) {
    if (!isEditor()) return;
    const row = partsData.find((p) => p["Part Name"] === partName && String(p.Version) === String(version));
    if (!row) return;

    const feaCfg = getPartFeaConfig(partName);
    const partLcs = feaCfg ? feaCfg.lcs : [];
    const partStep = feaCfg ? feaCfg.step : "0.0001";

    let currentStiff = {};
    try {
      if (row["Stiffness Data"]) currentStiff = JSON.parse(row["Stiffness Data"]);
    } catch (e) {}

    let lcInputsHtml = "";
    if (partLcs.length) {
      lcInputsHtml = `
        <h4 style="font-size: 0.9rem; margin: 1rem 0 0.5rem;">FEA Displacements</h4>
        <div class="form-row">
          ${partLcs.map((lc) => {
            const curVal = typeof currentStiff[lc] === "object" ? currentStiff[lc].disp : (currentStiff[lc] || 0.0);
            return `
              <div class="form-group">
                <label for="editLC_${lc}">${lc} (mm)</label>
                <input type="number" step="${partStep}" id="editLC_${lc}" class="form-input" value="${curVal}">
              </div>
            `;
          }).join("")}
        </div>
      `;
    }

    elModalContainer.innerHTML = `
      <div class="modal-overlay open">
        <div class="modal-box modal-lg">
          <div class="modal-header">
            <h2 class="modal-title">Edit Iteration</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <div class="form-row">
            <div class="form-group">
              <label>Part Name</label>
              <input type="text" class="form-input" value="${partName}" disabled>
            </div>
            <div class="form-group">
              <label>Version</label>
              <input type="text" class="form-input" value="${formatVersion(version)}" disabled>
            </div>
            <div class="form-group">
              <label for="editWeight">Weight (g)</label>
              <input type="number" step="0.1" id="editWeight" class="form-input" value="${parseFloat(row["Weight (g)"] || 0)}">
            </div>
          </div>
          <div class="form-group">
            <label for="editDesc">Description</label>
            <textarea id="editDesc" class="form-textarea" rows="3">${escapeHtml(row.Description || "")}</textarea>
          </div>
          <div class="form-group">
            <label for="editSpecs">Specifications</label>
            <textarea id="editSpecs" class="form-textarea">${row.Specifications || ""}</textarea>
          </div>
          ${lcInputsHtml}
          <div style="display: flex; gap: 0.5rem; justify-content: flex-end; margin-top: 1.5rem;">
            <button class="btn-secondary" onclick="window.closeModal()">Cancel</button>
            <button class="btn-primary" id="btnSaveEditIter">Save Iteration</button>
          </div>
        </div>
      </div>
    `;

    document.getElementById("btnSaveEditIter").onclick = async () => {
      row["Weight (g)"] = parseFloat(document.getElementById("editWeight").value) || 0;
      row.Description = document.getElementById("editDesc").value.trim();
      row.Specifications = document.getElementById("editSpecs").value.trim();

      if (partLcs.length) {
        const stiffObj = {};
        partLcs.forEach((lc) => {
          const inp = document.getElementById(`editLC_${lc}`);
          stiffObj[lc] = inp ? parseFloat(inp.value) || 0 : 0;
        });
        row["Stiffness Data"] = JSON.stringify(stiffObj);
      }

      try {
        await window.DTCloud.commitFile("data/parts.json", partsData, `Update ${partName} v${version}`);
        window.closeModal();
        renderPartView(partName);
      } catch (e) {
        alert("Error saving iteration: " + e.message);
      }
    };
  };

  // Delete Iteration
  window.deleteIteration = async function (partName, version) {
    if (!isEditor()) return;
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    if (iters.length <= 1) {
      alert("Cannot delete sole iteration. Delete part instead.");
      return;
    }

    if (!confirm(`Delete iteration ${formatVersion(version)} for ${partName}?`)) return;

    const delIdx = partsData.findIndex((p) => p["Part Name"] === partName && String(p.Version) === String(version));
    if (delIdx !== -1) {
      partsData.splice(delIdx, 1);
      try {
        await window.DTCloud.commitFile("data/parts.json", partsData, `Delete ${partName} v${version}`);
        const remaining = partsData.filter((p) => p["Part Name"] === partName);
        selectedEvalVersion = remaining[remaining.length - 1].Version;
        buildSidebar();
        renderPartView(partName);
      } catch (e) {
        alert("Error deleting iteration: " + e.message);
      }
    }
  };

  // Delete Part (Moves to Recycle Bin)
  window.deletePart = async function (partName) {
    if (!isEditor()) return;
    if (!confirm(`Delete part ${partName} and move all iterations to Recycle Bin?`)) return;

    const toDelete = partsData.filter((p) => p["Part Name"] === partName);
    trashData.push(...toDelete);
    partsData = partsData.filter((p) => p["Part Name"] !== partName);

    try {
      await Promise.all([
        window.DTCloud.commitFile("data/trash.json", trashData, `Move ${partName} to trash`),
        window.DTCloud.commitFile("data/parts.json", partsData, `Delete ${partName}`)
      ]);
      alert("Part moved to Recycle Bin.");
      currentView = "assembly";
      buildSidebar();
      renderCurrentView();
    } catch (e) {
      alert("Error deleting part: " + e.message);
    }
  };

  // Modal: + New Part
  window.openNewPartModal = function (prefilledSub) {
    if (!isEditor()) return;
    elModalContainer.innerHTML = `
      <div class="modal-overlay open">
        <div class="modal-box modal-lg">
          <div class="modal-header">
            <h2 class="modal-title">New Part</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <div class="form-row">
            <div class="form-group">
              <label for="newPartSub">Subassembly</label>
              <input type="text" id="newPartSub" class="form-input" placeholder="Upright / Hub / Gearbox" value="${prefilledSub || "Upright"}">
            </div>
            <div class="form-group">
              <label for="newPartName">Part Name</label>
              <input type="text" id="newPartName" class="form-input" placeholder="e.g. UP_05">
            </div>
            <div class="form-group">
              <label for="newPartVer">Version</label>
              <input type="text" id="newPartVer" class="form-input" value="1.0">
            </div>
          </div>
          <div class="form-group">
            <label for="newPartWeight">Weight (g)</label>
            <input type="number" step="0.1" id="newPartWeight" class="form-input" value="0.0">
          </div>
          <div class="form-group">
            <label for="newPartDesc">Description</label>
            <textarea id="newPartDesc" class="form-textarea" rows="3" placeholder="Part description"></textarea>
          </div>
          <div class="form-group">
            <label for="newPartSpecs">Specifications</label>
            <textarea id="newPartSpecs" class="form-textarea" placeholder="Feature: Value"></textarea>
          </div>
          <div style="display: flex; gap: 0.5rem; justify-content: flex-end; margin-top: 1.5rem;">
            <button class="btn-secondary" onclick="window.closeModal()">Cancel</button>
            <button class="btn-primary" id="btnSaveNewPart">Save Part</button>
          </div>
        </div>
      </div>
    `;

    document.getElementById("btnSaveNewPart").onclick = async () => {
      const sub = document.getElementById("newPartSub").value.trim();
      const pName = document.getElementById("newPartName").value.trim();
      const ver = document.getElementById("newPartVer").value.trim() || "1.0";
      const w = parseFloat(document.getElementById("newPartWeight").value) || 0;
      const desc = document.getElementById("newPartDesc").value.trim();
      const specs = document.getElementById("newPartSpecs").value.trim();

      if (!pName) {
        alert("Part Name is required.");
        return;
      }

      if (partsData.some((p) => p["Part Name"] === pName)) {
        alert("Part " + pName + " already exists. Open that part to create a new iteration.");
        return;
      }

      const now = new Date().toISOString().replace("T", " ").slice(0, 19);
      const newPartRow = {
        "Subassembly": sub || "Drivetrain",
        "Part Name": pName,
        "Version": ver,
        "Date": now,
        "Weight (g)": w,
        "Description": desc,
        "Specifications": specs,
        "Image Path": null,
        "Stiffness Data": null,
        "LC Images": null,
        "Tolerancing Data": null,
        "Justification": null
      };

      partsData.push(newPartRow);
      try {
        await window.DTCloud.commitFile("data/parts.json", partsData, `Create part ${pName}`);
        window.closeModal();
        currentView = pName;
        selectedEvalVersion = ver;
        buildSidebar();
        renderPartView(pName);
      } catch (e) {
        alert("Error creating part: " + e.message);
      }
    };
  };

  // Modal: Edit Tolerances (Updates all iterations of part)
  window.openTolerancesModal = function (partName) {
    if (!isEditor()) return;
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    const firstWithTol = iters.find((p) => p["Tolerancing Data"]) || iters[0];

    let tolRecords = [];
    try {
      if (typeof firstWithTol["Tolerancing Data"] === "string") {
        tolRecords = JSON.parse(firstWithTol["Tolerancing Data"]);
      } else if (Array.isArray(firstWithTol["Tolerancing Data"])) {
        tolRecords = firstWithTol["Tolerancing Data"];
      }
    } catch (e) {}

    renderTolModalContent(partName, tolRecords);
  };

  function renderTolModalContent(partName, tolRecords) {
    let rowsHtml = tolRecords.map((r, idx) => {
      const nom = r["Nominal (mm)"] || "";
      const fit = r["Fit / Tolerance"] || "";
      const isoLim = window.DTHub ? window.DTHub.computeIsoFitInfo(nom, fit) : "—";
      return `
      <tr>
        <td><input type="text" class="form-input" value="${escapeHtml(r["Interface / Feature"] || "")}" id="tolFeat_${idx}"></td>
        <td><input type="text" class="form-input" value="${escapeHtml(nom)}" id="tolNom_${idx}"></td>
        <td><input type="text" class="form-input" value="${escapeHtml(fit)}" id="tolFit_${idx}"></td>
        <td class="mono" style="font-size: 0.76rem; color: #93c5fd;">${escapeHtml(isoLim)}</td>
        <td><input type="text" class="form-input" value="${escapeHtml(r["Roughness / Notes"] || "")}" id="tolNotes_${idx}"></td>
        <td><button class="btn-action danger" onclick="window.removeTolRow('${partName}', ${idx})">Remove</button></td>
      </tr>
    `;
    }).join("");

    elModalContainer.innerHTML = `
      <div class="modal-overlay open">
        <div class="modal-box modal-xl">
          <div class="modal-header">
            <h2 class="modal-title">Edit 2D &amp; GD&amp;T Specifications</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <p style="color: var(--text-muted); font-size: 0.85rem; margin-bottom: 0.75rem;">
            Manufacturing GD&amp;T specifications for ${partName}. Changes sync across all iterations.
          </p>
          <div style="display: flex; gap: 0.45rem; flex-wrap: wrap; margin-bottom: 1rem;">
            <span style="font-size: 0.78rem; color: var(--text-dim); align-self: center; font-weight: 700;">FST Presets:</span>
            <button type="button" class="btn-action" onclick="window.applyTolPreset('${partName}', 'bearing')">+ Bearing 61815 / 61816</button>
            <button type="button" class="btn-action" onclick="window.applyTolPreset('${partName}', 'oring')">+ O-Ring Groove (Parker)</button>
            <button type="button" class="btn-action" onclick="window.applyTolPreset('${partName}', 'helicoil')">+ Helicoil Al 7075-T6</button>
            <button type="button" class="btn-action" onclick="window.applyTolPreset('${partName}', 'datum')">+ Datum &amp; Runout &le;0.01</button>
            <button type="button" class="btn-action" onclick="window.applyTolPreset('${partName}', 'seal')">+ Oil Seal H8</button>
          </div>
          <div class="card-table-wrapper" style="margin-bottom: 1rem;">
            <table class="styled-table">
              <thead>
                <tr>
                  <th>Interface</th>
                  <th>Nominal (mm)</th>
                  <th>Fit / Tolerance</th>
                  <th>ISO 286 <span style="text-transform: none;">(&mu;m)</span></th>
                  <th>Roughness / Notes</th>
                  <th>Actions</th>
                </tr>
              </thead>
              <tbody id="tolTableBody">
                ${rowsHtml || `<tr><td colspan="6" style="text-align: center; color: var(--text-dim);">No tolerances defined. Click a Preset or Add Row below.</td></tr>`}
              </tbody>
            </table>
          </div>
          <div style="display: flex; gap: 0.5rem; justify-content: space-between; align-items: center;">
            <button class="btn-action" onclick="window.addTolRow('${partName}')">Add Row</button>
            <div style="display: flex; gap: 0.5rem;">
              <button class="btn-secondary" onclick="window.closeModal()">Cancel</button>
              <button class="btn-primary" id="btnSaveTols">Save Tolerances</button>
            </div>
          </div>
        </div>
      </div>
    `;

    document.getElementById("btnSaveTols").onclick = async () => {
      const currentModalTols = getCurrentModalTols();
      const updatedTols = currentModalTols.filter(
        (r) =>
          (r["Interface / Feature"] || "").trim() ||
          (r["Nominal (mm)"] || "").trim() ||
          (r["Fit / Tolerance"] || "").trim()
      );

      const tolJson = updatedTols.length ? JSON.stringify(updatedTols) : null;
      partsData.forEach((p) => {
        if (p["Part Name"] === partName) {
          p["Tolerancing Data"] = tolJson;
        }
      });

      try {
        await window.DTCloud.commitFile("data/parts.json", partsData, `Update GD&T for ${partName}`);
        window.closeModal();
        renderPartView(partName);
      } catch (e) {
        alert("Error saving tolerances: " + e.message);
      }
    };
  }

  window.addTolRow = function (partName) {
    const currentTols = getCurrentModalTols();
    currentTols.push({ "Interface / Feature": "", "Nominal (mm)": "", "Fit / Tolerance": "", "Roughness / Notes": "" });
    renderTolModalContent(partName, currentTols);
  };

  window.removeTolRow = function (partName, idx) {
    const currentTols = getCurrentModalTols();
    currentTols.splice(idx, 1);
    renderTolModalContent(partName, currentTols);
  };

  function getCurrentModalTols() {
    const tbody = document.getElementById("tolTableBody");
    if (!tbody) return [];
    const rows = tbody.querySelectorAll("tr");
    const result = [];
    rows.forEach((r, i) => {
      const f = document.getElementById(`tolFeat_${i}`);
      const n = document.getElementById(`tolNom_${i}`);
      const fit = document.getElementById(`tolFit_${i}`);
      const notes = document.getElementById(`tolNotes_${i}`);
      if (f && n && fit) {
        result.push({
          "Interface / Feature": f.value,
          "Nominal (mm)": n.value,
          "Fit / Tolerance": fit.value,
          "Roughness / Notes": notes ? notes.value : ""
        });
      }
    });
    return result;
  }

  // Modal: Edit Justification (Updates all iterations of part)
  window.openJustificationModal = function (partName) {
    if (!isEditor()) return;
    const iters = partsData.filter((p) => p["Part Name"] === partName);
    const firstWithJust = iters.find((p) => p.Justification) || iters[0];
    const currJust = firstWithJust.Justification || "";

    elModalContainer.innerHTML = `
      <div class="modal-overlay open">
        <div class="modal-box modal-lg">
          <div class="modal-header">
            <h2 class="modal-title">Edit Justification</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <p style="color: var(--text-muted); font-size: 0.85rem; margin-bottom: 1rem;">
            Design rationale and technical justification for ${partName}. Changes sync across all iterations.
          </p>
          <div class="form-group">
            <label for="inputJustText">Justification</label>
            <textarea id="inputJustText" class="form-textarea" style="min-height: 180px;">${currJust}</textarea>
          </div>
          <div style="display: flex; gap: 0.5rem; justify-content: flex-end; margin-top: 1.5rem;">
            <button class="btn-secondary" onclick="window.closeModal()">Cancel</button>
            <button class="btn-primary" id="btnSaveJust">Save Justification</button>
          </div>
        </div>
      </div>
    `;

    document.getElementById("btnSaveJust").onclick = async () => {
      const newJust = document.getElementById("inputJustText").value.trim() || null;
      partsData.forEach((p) => {
        if (p["Part Name"] === partName) {
          p.Justification = newJust;
        }
      });

      try {
        await window.DTCloud.commitFile("data/parts.json", partsData, `Update justification for ${partName}`);
        window.closeModal();
        renderPartView(partName);
      } catch (e) {
        alert("Error saving justification: " + e.message);
      }
    };
  };

  // -------------------------------------------------------------
  // Visual Master-Detail Assembly Builder Modal
  // -------------------------------------------------------------
  let activeAssemblyIdx = 0;

  function parseAssemblyConfig(configStr) {
    const config = {};
    if (!configStr) return config;
    const lines = String(configStr).split("\n");
    for (const line of lines) {
      const idx = line.indexOf(":");
      if (idx !== -1) {
        const k = line.substring(0, idx).trim();
        let v = line.substring(idx + 1).trim();
        if (v.startsWith("v") || v.startsWith("V")) {
          v = v.substring(1).trim();
        }
        config[k] = v;
      }
    }
    return config;
  }

  function normVer(v) {
    let s = String(v || "").trim();
    if (s.startsWith("v") || s.startsWith("V")) s = s.substring(1).trim();
    return s;
  }

  window.openManageAssembliesModal = function () {
    if (!isEditor()) return;
    activeAssemblyIdx = 0;
    renderManageAssembliesModal();
  };

  window.selectAssemblyIndex = function (idx) {
    activeAssemblyIdx = idx;
    renderManageAssembliesModal();
  };

  window.createNewAssembly = function () {
    const nowStr = new Date().toISOString().replace("T", " ").substring(0, 19);
    assembliesData.push({
      "Assembly Version": `New Assembly ${assembliesData.length + 1}`,
      "Date": nowStr,
      "Total Weight (g)": 0,
      "Description": "New wheel assembly configuration",
      "Part Configuration": ""
    });
    activeAssemblyIdx = assembliesData.length - 1;
    renderManageAssembliesModal();
  };

  window.duplicateAssembly = function () {
    const curr = assembliesData[activeAssemblyIdx];
    if (!curr) return;
    const nowStr = new Date().toISOString().replace("T", " ").substring(0, 19);
    assembliesData.push({
      "Assembly Version": `${curr["Assembly Version"]} (Copy)`,
      "Date": nowStr,
      "Total Weight (g)": parseFloat(curr["Total Weight (g)"] || 0),
      "Description": curr.Description || "",
      "Part Configuration": curr["Part Configuration"] || ""
    });
    activeAssemblyIdx = assembliesData.length - 1;
    renderManageAssembliesModal();
  };

  window.deleteActiveAssembly = async function () {
    const curr = assembliesData[activeAssemblyIdx];
    if (!curr) return;
    if (!confirm(`Delete assembly "${curr["Assembly Version"]}"?`)) return;
    assembliesData.splice(activeAssemblyIdx, 1);
    activeAssemblyIdx = Math.max(0, activeAssemblyIdx - 1);
    try {
      await window.DTCloud.commitFile("data/assemblies.json", assembliesData, `Delete assembly ${curr["Assembly Version"]}`);
      showToast("Assembly deleted!");
      if (assembliesData.length === 0) {
        window.closeModal();
      } else {
        renderManageAssembliesModal();
      }
      renderAssemblyView();
    } catch (e) {
      alert("Error deleting assembly: " + e.message);
    }
  };

  window.updateLiveAssemblyMass = function () {
    const liveWeightEl = document.getElementById("liveAssWeight");
    const liveDeltaEl = document.getElementById("liveAssDelta");
    if (!liveWeightEl) return;

    let sum = 0;
    document.querySelectorAll(".ass-part-select").forEach((sel) => {
      const selectedOpt = sel.options[sel.selectedIndex];
      if (selectedOpt && selectedOpt.dataset.weight) {
        sum += parseFloat(selectedOpt.dataset.weight) || 0;
      }
    });

    liveWeightEl.textContent = `${sum.toFixed(1)} g (${(sum / 1000).toFixed(3)} kg)`;
    if (liveDeltaEl) {
      const fst15Base = 2220.2;
      const diff = sum - fst15Base;
      const pct = (diff / fst15Base) * 100;
      const isGood = diff <= 0;
      liveDeltaEl.className = isGood ? "delta-good" : "delta-bad";
      liveDeltaEl.textContent = `${isGood ? "" : "+"}${diff.toFixed(1)} g (${pct.toFixed(1)}% vs FST15)`;
    }
  };

  window.syncLiveMassToInput = function () {
    let sum = 0;
    document.querySelectorAll(".ass-part-select").forEach((sel) => {
      const selectedOpt = sel.options[sel.selectedIndex];
      if (selectedOpt && selectedOpt.dataset.weight) {
        sum += parseFloat(selectedOpt.dataset.weight) || 0;
      }
    });
    const inp = document.getElementById("inpAssTotalWeight");
    if (inp) {
      inp.value = sum.toFixed(1);
    }
  };

  window.saveActiveAssembly = async function () {
    const curr = assembliesData[activeAssemblyIdx];
    if (!curr) return;

    const verInp = document.getElementById("inpAssVersion");
    const descInp = document.getElementById("inpAssDescription");
    const weightInp = document.getElementById("inpAssTotalWeight");

    const newVer = verInp ? verInp.value.trim() : curr["Assembly Version"];
    const newDesc = descInp ? descInp.value.trim() : (curr.Description || "");
    const newWeight = weightInp ? (parseFloat(weightInp.value) || 0) : (parseFloat(curr["Total Weight (g)"]) || 0);

    const configLines = [];
    document.querySelectorAll(".ass-part-select").forEach((sel) => {
      const partKey = sel.dataset.partKey;
      const val = sel.value;
      if (val && val !== "-- Not Included --") {
        configLines.push(`${partKey}: v${val}`);
      }
    });

    curr["Assembly Version"] = newVer;
    curr["Description"] = newDesc;
    curr["Total Weight (g)"] = newWeight;
    curr["Part Configuration"] = configLines.join("\n");
    if (!curr.Date) {
      curr.Date = new Date().toISOString().replace("T", " ").substring(0, 19);
    }

    try {
      await window.DTCloud.commitFile("data/assemblies.json", assembliesData, `Update assembly ${newVer}`);
      showToast("Assembly saved!");
      renderManageAssembliesModal();
      renderAssemblyView();
    } catch (e) {
      alert("Error saving assembly: " + e.message);
    }
  };

  function renderManageAssembliesModal() {
    if (!assembliesData || !assembliesData.length) {
      window.createNewAssembly();
      return;
    }

    if (activeAssemblyIdx >= assembliesData.length) {
      activeAssemblyIdx = 0;
    }

    const curr = assembliesData[activeAssemblyIdx];
    const currConfig = parseAssemblyConfig(curr["Part Configuration"]);

    const renderCustomPartPicker = (partKey, label) => {
      const partIters = partsData.filter((p) => p["Part Name"] === partKey);
      const chosenVer = currConfig[partKey];
      return `
        <div class="assembly-part-row">
          <div>
            <strong style="font-size: 0.88rem; color: var(--text-main);">${partKey}</strong>
            <span style="font-size: 0.78rem; color: var(--text-muted); margin-left: 0.4rem;">${label}</span>
          </div>
          <select class="form-input ass-part-select" data-part-key="${partKey}" style="width: 250px; font-size: 0.82rem;" onchange="window.updateLiveAssemblyMass()">
            <option value="" data-weight="0">-- Not Included --</option>
            ${partIters.map((it) => {
              const itNorm = normVer(it.Version);
              const isSel = chosenVer && normVer(chosenVer) === itNorm;
              const w = parseFloat(it["Weight (g)"] || 0);
              return `<option value="${it.Version}" data-weight="${w}" ${isSel ? "selected" : ""}>v${it.Version} (${w.toFixed(1)} g)</option>`;
            }).join("")}
          </select>
        </div>
      `;
    };

    const renderOemPicker = (partKey, label, filterFn) => {
      const oemParts = partsData.filter((p) => (p.Subassembly || "") === "Other" && filterFn(p["Part Name"]));
      const chosenVer = currConfig[partKey];
      return `
        <div class="assembly-part-row">
          <div>
            <strong style="font-size: 0.88rem; color: var(--text-main);">${partKey}</strong>
            <span style="font-size: 0.78rem; color: var(--text-muted); margin-left: 0.4rem;">${label}</span>
          </div>
          <select class="form-input ass-part-select" data-part-key="${partKey}" style="width: 250px; font-size: 0.82rem;" onchange="window.updateLiveAssemblyMass()">
            <option value="" data-weight="0">-- Not Included --</option>
            ${oemParts.map((p) => {
              const isSel = chosenVer && normVer(chosenVer) === normVer(p["Part Name"]);
              const w = parseFloat(p["Weight (g)"] || 0);
              return `<option value="${p["Part Name"]}" data-weight="${w}" ${isSel ? "selected" : ""}>${p["Part Name"]} (${w.toFixed(1)} g)</option>`;
            }).join("")}
          </select>
        </div>
      `;
    };

    elModalContainer.innerHTML = `
      <div class="modal-overlay open">
        <div class="modal-box modal-xl" style="max-width: 1040px; height: 86vh; display: flex; flex-direction: column;">
          
          <!-- Modal Header -->
          <div class="modal-header" style="flex-shrink: 0; margin-bottom: 0.75rem;">
            <div>
              <h2 class="modal-title">Manage Assemblies</h2>
              <p style="color: var(--text-muted); font-size: 0.82rem; margin-top: 2px;">
                Select component versions for each wheel assembly.
              </p>
            </div>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>

          <!-- Two-Pane Layout -->
          <div class="assembly-builder-container" style="flex: 1; min-height: 0; overflow: hidden;">
            
            <!-- Left Pane: Assemblies List -->
            <div class="assembly-nav-pane">
              <button class="btn-action primary" style="width: 100%; margin-bottom: 0.75rem;" onclick="window.createNewAssembly()">+ New Assembly</button>
              <div style="flex: 1; overflow-y: auto;">
                ${assembliesData.map((a, i) => `
                  <div class="assembly-nav-card ${i === activeAssemblyIdx ? "active" : ""}" onclick="window.selectAssemblyIndex(${i})">
                    <div style="font-weight: 700; font-size: 0.92rem; color: var(--text-main); margin-bottom: 3px;">
                      ${a["Assembly Version"] || "Untitled"}
                    </div>
                    <div style="font-size: 0.78rem; color: var(--text-muted); display: flex; justify-content: space-between;">
                      <span style="font-weight: 600; color: var(--text-main);">${parseFloat(a["Total Weight (g)"] || 0).toFixed(1)} g</span>
                      <span style="color: var(--text-dim);">${(a.Date || "").substring(0, 10)}</span>
                    </div>
                  </div>
                `).join("")}
              </div>
            </div>

            <!-- Right Pane: Active Assembly Details -->
            <div class="assembly-editor-pane">
              
              <!-- General Info Card -->
              <div class="assembly-section-card">
                <div class="form-row" style="margin-bottom: 0.75rem;">
                  <div class="form-group" style="flex: 2;">
                    <label for="inpAssVersion">Assembly Version ID</label>
                    <input type="text" id="inpAssVersion" class="form-input" style="font-weight: 700;" value="${curr["Assembly Version"] || ""}">
                  </div>
                  <div class="form-group" style="flex: 1;">
                    <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.25rem;">
                      <label for="inpAssTotalWeight" style="margin: 0;">Total Mass (g)</label>
                      <button type="button" class="btn-action" style="font-size: 0.68rem; padding: 1px 6px;" onclick="window.syncLiveMassToInput()">Auto Sum</button>
                    </div>
                    <input type="number" step="0.1" id="inpAssTotalWeight" class="form-input" value="${parseFloat(curr["Total Weight (g)"] || 0).toFixed(1)}">
                  </div>
                </div>

                <div class="form-group" style="margin-bottom: 0.75rem;">
                  <label for="inpAssDescription">Description</label>
                  <textarea id="inpAssDescription" class="form-textarea" rows="2" placeholder="Technical purpose and differences of this assembly">${escapeHtml(curr.Description || "")}</textarea>
                </div>

                <!-- Live Mass Status Banner -->
                <div style="display: flex; justify-content: space-between; align-items: center; background: rgba(0, 0, 0, 0.25); border: 1px solid var(--border-color); border-radius: var(--radius-sm); padding: 0.5rem 0.85rem;">
                  <div>
                    <span style="font-size: 0.76rem; text-transform: uppercase; color: var(--text-muted); font-weight: 600;">Selected Components Sum:</span>
                    <strong id="liveAssWeight" style="margin-left: 0.5rem; font-size: 0.95rem; color: var(--text-main);">0.0 g</strong>
                  </div>
                  <div>
                    <span id="liveAssDelta" style="font-size: 0.82rem; font-weight: 600;"></span>
                  </div>
                </div>
              </div>

              <!-- Component Pickers: Upright (UP) -->
              <div class="assembly-section-card">
                <div style="font-size: 0.76rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; color: var(--accent-red); margin-bottom: 0.6rem;">
                  Upright Assembly (UP)
                </div>
                ${renderCustomPartPicker("UP_01", "Main Upright Body")}
                ${renderCustomPartPicker("UP_01R", "Rear Upright Body")}
                ${renderCustomPartPicker("UP_02", "Upright Lid")}
                ${renderCustomPartPicker("UP_03", "Internal Front Plate")}
                ${renderCustomPartPicker("UP_04", "Backplate")}
                ${renderCustomPartPicker("UP_05", "Camber Bracket")}
              </div>

              <!-- Component Pickers: Hub (HB) -->
              <div class="assembly-section-card">
                <div style="font-size: 0.76rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; color: var(--accent-red); margin-bottom: 0.6rem;">
                  Hub Assembly (HB)
                </div>
                ${renderCustomPartPicker("HB_01", "Wheel Hub")}
                ${renderCustomPartPicker("HB_02", "Hub Lid")}
                ${renderCustomPartPicker("HB_07", "Outer Ring Spacer")}
              </div>

              <!-- Component Pickers: Gearbox (GB) -->
              <div class="assembly-section-card">
                <div style="font-size: 0.76rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; color: var(--accent-red); margin-bottom: 0.6rem;">
                  Transmission (GB)
                </div>
                ${renderCustomPartPicker("TD", "Transmission Drivetrain")}
              </div>

              <!-- Component Pickers: OEM Bearings & Seals -->
              <div class="assembly-section-card">
                <div style="font-size: 0.76rem; font-weight: 700; text-transform: uppercase; letter-spacing: 0.05em; color: var(--accent-red); margin-bottom: 0.6rem;">
                  OEM Bearings & Seals
                </div>
                ${renderOemPicker("Inner Bearing", "Motor-side Bearing", (name) => name.includes("618") || name.includes("718"))}
                ${renderOemPicker("Outer Bearing", "Rim-side Bearing", (name) => name.includes("618") || name.includes("718"))}
                ${renderOemPicker("Seal", "Transmission Oil Seal", (name) => name.includes("HMSA") || name.includes("X"))}
              </div>

              <!-- Actions Toolbar -->
              <div style="display: flex; justify-content: space-between; align-items: center; margin-top: 0.5rem; margin-bottom: 1rem; flex-wrap: wrap; gap: 0.5rem;">
                <div style="display: flex; gap: 0.5rem;">
                  <button type="button" class="btn-action" onclick="window.duplicateAssembly()">Duplicate</button>
                  <button type="button" class="btn-action danger" onclick="window.deleteActiveAssembly()">Delete Assembly</button>
                </div>
                <div style="display: flex; gap: 0.5rem;">
                  <button type="button" class="btn-secondary" onclick="window.closeModal()">Close</button>
                  <button type="button" class="btn-primary" onclick="window.saveActiveAssembly()">Save Assembly</button>
                </div>
              </div>

            </div>
          </div>
        </div>
      </div>
    `;

    window.updateLiveAssemblyMass();
  }

  // -------------------------------------------------------------
  // Post-Design Hub Controllers & Bridges
  // -------------------------------------------------------------
  function renderDocsHubPage() {
    if (!window.DTHub) return;
    const ctx = {
      docsManifest,
      partFilter: docsPartFilter,
      catFilter: docsCatFilter,
      searchQuery: docsSearchQuery,
      activeDocId,
      setActiveDocId: (id) => { activeDocId = id; },
      activeXlsxSheet,
      activePptxSlide,
      renderMarkdown,
      isEditor: isEditor(),
      refresh: () => { buildSidebar(); renderDocsHubPage(); },
      showToast
    };
    elContentArea.innerHTML = window.DTHub.renderDocsHubView(ctx);

    const docsSearchInp = document.getElementById("docsHubSearchInput");
    if (docsSearchInp) {
      docsSearchInp.oninput = (e) => {
        docsSearchQuery = e.target.value;
        renderDocsHubPage();
        const freshInp = document.getElementById("docsHubSearchInput");
        if (freshInp) {
          freshInp.focus();
          freshInp.selectionStart = freshInp.selectionEnd = freshInp.value.length;
        }
      };
    }

    const fileInpGlobal = document.getElementById("fileInpHubDropGlobal");
    if (fileInpGlobal) {
      fileInpGlobal.onchange = async (e) => {
        if (e.target.files && e.target.files.length) {
          await window.DTHub.ingestUploadedDocFiles(e.target.files, docsPartFilter, ctx);
          fileInpGlobal.value = "";
        }
      };
    }

    const dropZone = document.getElementById("docsGlobalDropzone");
    if (dropZone) {
      dropZone.ondragover = (e) => { e.preventDefault(); dropZone.classList.add("active-zone"); };
      dropZone.ondragleave = () => dropZone.classList.remove("active-zone");
      dropZone.ondrop = async (e) => {
        e.preventDefault();
        dropZone.classList.remove("active-zone");
        if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files.length) {
          await window.DTHub.ingestUploadedDocFiles(e.dataTransfer.files, docsPartFilter, ctx);
        }
      };
    }

    const selectedDoc = docsManifest.find((d) => d.id === activeDocId) || null;
    if (selectedDoc) {
      window.DTHub.attachActiveDocViewerListeners(selectedDoc, ctx);
    }
  }

  window.selectTimelineVersion = function (partName, ver) {
    timelineSelectedVer[partName] = ver;
    renderPartView(partName);
  };

  window.setTimelineCompareVer = function (partName, ver) {
    timelineCompareVer[partName] = ver;
    renderPartView(partName);
  };

  window.setTimelineFilter = function (mode) {
    timelineFilterMode = mode;
    if (currentView && currentView !== "assembly" && currentView !== "requirements" && currentView !== "changelog" && currentView !== "docs" && currentView !== "trash") {
      renderPartView(currentView);
    }
  };

  window.moveTimelineIter = function (partName, localIdx, dir) {
    const indices = [];
    partsData.forEach((p, gi) => {
      if (p["Part Name"] === partName) indices.push(gi);
    });
    const targetLocal = localIdx + dir;
    if (localIdx < 0 || targetLocal < 0 || targetLocal >= indices.length) return;
    const giA = indices[localIdx];
    const giB = indices[targetLocal];
    const tmp = partsData[giA];
    partsData[giA] = partsData[giB];
    partsData[giB] = tmp;
    timelinePendingSaves = true;
    renderPartView(partName);
  };

  window.selectHubDoc = function (docId) {
    activeDocId = docId;
    if (currentView === "docs") renderDocsHubPage();
    else renderPartView(currentView);
  };

  window.setDocsPartFilter = function (pName) {
    docsPartFilter = pName;
    activeDocId = null;
    renderDocsHubPage();
  };

  window.setDocsCatFilter = function (cat) {
    docsCatFilter = cat;
    activeDocId = null;
    renderDocsHubPage();
  };

  window.selectXlsxSheet = function (docId, sheetName) {
    activeXlsxSheet[docId] = sheetName;
    if (currentView === "docs") renderDocsHubPage();
    else renderPartView(currentView);
  };

  window.selectPptxSlide = function (docId, slideIdx) {
    activePptxSlide[docId] = slideIdx;
    if (currentView === "docs") renderDocsHubPage();
    else renderPartView(currentView);
  };

  window.openHubDocById = function (docId) {
    activeDocId = docId;
    currentView = "docs";
    docsPartFilter = "ALL";
    docsCatFilter = "ALL";
    buildSidebar();
    renderDocsHubPage();
  };

  window.openObsidianWikiLink = function (target) {
    const clean = String(target || "").replace(/\.md$/i, "").toLowerCase();
    const hit = docsManifest.find((d) => {
      const rp = String(d.rel_path || "").replace(/\.md$/i, "").toLowerCase();
      const fn = String(d.filename || "").replace(/\.md$/i, "").toLowerCase();
      return rp.endsWith(clean) || fn === clean || rp.includes(clean);
    });
    if (hit) {
      window.openHubDocById(hit.id);
    } else {
      showToast(`WikiLink target '${target}' not found in Docs Hub.`);
    }
  };

  window.openNewMdModal = function (defaultPart) {
    if (!isEditor()) return;
    const partChoices = Array.from(new Set(partsData.map((p) => p["Part Name"]))).sort();
    elModalContainer.innerHTML = `
      <div class="modal-overlay open">
        <div class="modal-box">
          <div class="modal-header">
            <h2 class="modal-title">New Obsidian Note (.md)</h2>
            <button class="modal-close-btn" onclick="window.closeModal()">x</button>
          </div>
          <div class="form-group">
            <label for="newMdPart">Target Component</label>
            <select id="newMdPart" class="form-input">
              <option value="ALL">General</option>
              <option value="OEM">OEM (Bearings &amp; Seals)</option>
              ${partChoices.map((pn) => `<option value="${escapeHtml(pn)}" ${pn === defaultPart ? "selected" : ""}>${escapeHtml(pn)}</option>`).join("")}
            </select>
          </div>
          <div class="form-group">
            <label for="newMdName">Filename (.md)</label>
            <input type="text" id="newMdName" class="form-input" placeholder="e.g. UP_01_Bolt_Sizing.md">
          </div>
          <div class="form-group">
            <label for="newMdContent">Initial Markdown Content</label>
            <textarea id="newMdContent" class="form-textarea" rows="5"># Engineering Note\n\n## Calculations &amp; Rationale\n</textarea>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 0.5rem;">
            <button type="button" class="btn-secondary" onclick="window.closeModal()">Cancel</button>
            <button type="button" class="btn-primary" id="btnCreateMdNote">Create &amp; Commit</button>
          </div>
        </div>
      </div>
    `;

    document.getElementById("btnCreateMdNote").onclick = async () => {
      const part = document.getElementById("newMdPart").value;
      let fname = document.getElementById("newMdName").value.trim() || "Engineering_Note.md";
      if (!fname.toLowerCase().endsWith(".md")) fname += ".md";
      const content = document.getElementById("newMdContent").value;
      const sub = part.startsWith("UP_") ? "UP" : (part.startsWith("HB_") ? "HB" : (part === "OEM" ? "Other" : "General"));
      const folder = sub === "UP" ? `01_Upright_Assembly/${part}` : (sub === "HB" ? `02_Hub_Assembly/${part}` : (sub === "Other" ? "03_OEM_Bearings_Seals_Fasteners" : "00_General"));
      const docId = `${part}__${fname}`.replace(/[^a-zA-Z0-9._-]+/g, "_");
      const entry = {
        id: docId,
        title: fname.replace(/\.md$/i, "").replace(/_/g, " "),
        filename: fname,
        part,
        subassembly: sub,
        category: "Obsidian Notes (.md)",
        ext: "md",
        rel_path: `docs/${folder}/${fname}`,
        updated_at: new Date().toISOString().replace("T", " ").slice(0, 19),
        size_kb: Number((new Blob([content]).size / 1024).toFixed(2)),
        md_content: content,
        pptx_slides: null,
        xlsx_preview: null,
        pdf_pages: null,
        blob_path: null
      };
      const idx = docsManifest.findIndex((d) => d.id === docId);
      if (idx >= 0) docsManifest[idx] = entry;
      else docsManifest.push(entry);

      try {
        await window.DTCloud.commitFile("data/docs_manifest.json", docsManifest, `Add Obsidian note ${fname}`);
        activeDocId = docId;
        window.closeModal();
        buildSidebar();
        if (currentView === "docs") renderDocsHubPage();
        else renderPartView(currentView);
        showToast(`Created ${fname}`);
      } catch (e) {
        alert("Error creating note: " + e.message);
      }
    };
  };

  window.toggleGdtAuditItem = function (partName, itemId, checked) {
    try {
      const key = `fst16_2d_audit_${partName}`;
      const st = JSON.parse(localStorage.getItem(key) || "{}");
      st[itemId] = checked;
      localStorage.setItem(key, JSON.stringify(st));
    } catch (e) {}
  };

  window.applyTolPreset = function (partName, presetKey) {
    if (!window.DTHub) return;
    const currentTols = getCurrentModalTols();
    const added = window.DTHub.getGdtPresetRows(presetKey, partName);
    renderTolModalContent(partName, [...currentTols, ...added]);
  };

  window.openGlobalSearch = function () {
    if (!window.DTHub) return;
    window.DTHub.openGlobalSearchModal(elModalContainer, {
      partsData,
      docsManifest,
      requirementsData,
      openDoc: (docId) => window.openHubDocById(docId),
      openPartVersion: (partName, ver) => {
        currentView = partName;
        selectedEvalVersion = ver;
        activePartTab = "tabOverview";
        buildSidebar();
        renderCurrentView();
      },
      openRequirements: () => {
        currentView = "requirements";
        buildSidebar();
        renderCurrentView();
      }
    });
  };

  window.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
      e.preventDefault();
      window.openGlobalSearch();
    }
  });

  // Global Navigation Shortcut
  window.navigateToPart = function (partName) {
    if (partName !== currentView) {
      currentPartName = null;
      selectedEvalVersion = null;
      selectedRefVersion = null;
    }
    currentView = partName;
    activeGalleryIndex = 0;
    buildSidebar();
    renderCurrentView();
  };

  // Export functions to window
  window.exportExcelWorkbook = exportExcelWorkbook;

  // Cloud settings trigger in footer
  if (elBtnOpenSync) {
    elBtnOpenSync.onclick = openCloudSettingsModal;
  }

  // Launch App
  init();
})();
