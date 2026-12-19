(function () {
  "use strict";
  var C = window.SHIP_CONFIG, P = window.PROVINCES;
  var COLS = ["district", "zip", "l", "w", "h", "weight", "qty"];
  var lang = localStorage.getItem("ship_lang") || "th";
  var rows = [];

  /* ---------------- ข้อความ 2 ภาษา ---------------- */
  var T = {
    th: {
      title: "คำนวณค่าขนส่ง", subtitle: "กรอกหรือวางข้อมูลจาก Excel ได้หลายแถว",
      hDistrict: "อำเภอ / เขต", hZip: "รหัสไปรษณีย์", hL: "กว้าง", hW: "ยาว", hH: "สูง",
      hWeight: "น้ำหนัก/กล่อง", gram: "กรัม", cm: "ซม.", hRemote: "ห่างไกล", remoteLong: "เกาะ / ดอย / พื้นที่ห่างไกล", hDetail: "รายละเอียด", hPrice: "ต่อลัง (บาท)", hSum: "รวม (บาท)", hQty: "จำนวนลัง", perBox: "ต่อลัง", sumLbl: "ราคารวม", badQty: "จำนวนลังต้องเป็นเลขเต็ม 1 ขึ้นไป",
      total: "รวมทั้งหมด", addRow: "+ เพิ่มแถว", add10: "+ เพิ่ม 10 แถว", copy: "คัดลอกผลไปวางใน Excel",
      clear: "ล้างทั้งหมด", rateTitle: "ดูเรทค่าส่งและเงื่อนไข",
      tips: "<b>วิธีใช้:</b> กรอก อำเภอ, รหัสไปรษณีย์, ขนาดกล่อง (ไม่มีเว้นได้) น้ำหนักต่อลัง (กรัม) และจำนวนลัง (ไม่กรอก = 1) — หรือก๊อปจาก Excel ตามลำดับคอลัมน์นี้ แล้วคลิกช่องแรกกด <b>Ctrl+V</b> · ขนาดกล่อง <b>กว้าง+ยาว+สูง รวมไม่เกิน {max} ซม.</b> · น้ำหนักเกิน {kg} กก. ระบบไม่คิดราคา ให้ {contact}",
      bkk: "กทม.และปริมณฑล", upc: "ต่างจังหวัด", km: "กม.", far: "ไกลเกิน", remote: "ห่างไกล",
      volW: "น้ำหนักตามขนาด", useW: "คิดจาก", needZip: "กรอกรหัสไปรษณีย์ 5 หลัก", sameArea: "ทุกรหัสของอำเภอนี้ราคาเท่ากัน คิดราคาให้แล้ว",
      badZip: "รหัสไปรษณีย์ไม่ถูกต้อง", partDim: "กรอกขนาดให้ครบ 3 ด้าน (หรือเว้นว่างทั้งหมด)",
      overSize: "กล่องใหญ่เกิน", overW: "น้ำหนักเกิน", needW: "กรอกน้ำหนัก",
      fixed: "แก้คำสะกดจาก", zipFilled: "เติมรหัสไปรษณีย์ให้", zipMismatch: "อำเภอนี้ไม่ตรงกับรหัส — ลองรหัส",
      chooseZip: "อำเภอนี้มีหลายรหัส:", notFound: "ไม่พบชื่ออำเภอนี้ในรหัสไปรษณีย์ที่กรอก",
      copied: "คัดลอกแล้ว วางใน Excel ได้เลย", confirmClear: "ล้างข้อมูลทั้งหมด?",
      weightCol: "น้ำหนัก (กรัม)", upTo: "ถึง", surDist: "ต่างจังหวัด ระยะเกิน {km} กม. +{add} บาท",
      surRemote: "เกาะ / ดอย / พื้นที่ห่างไกล +{add} บาท (บวกเพิ่มจากค่าระยะทาง)",
      volNote: "ขนส่งคิดน้ำหนักจากค่าที่มากกว่า ระหว่างน้ำหนักจริงกับน้ำหนักตามขนาด (ก×ย×ส÷{div})",
      dataOn: "ฐานข้อมูลรหัสไปรษณีย์: {n} รายการ", dataOff: "ยังไม่มีฐานข้อมูลรหัสไปรษณีย์ — ใช้การคำนวณจากรหัสจังหวัด"
    },
    en: {
      title: "Shipping Cost Calculator", subtitle: "Type or paste many rows from Excel",
      hDistrict: "District", hZip: "Postal code", hL: "Width", hW: "Length", hH: "Height",
      hWeight: "Weight/box", gram: "grams", cm: "cm", hRemote: "Remote", remoteLong: "Island / mountain / remote area", hDetail: "Details", hPrice: "Per box (THB)", hSum: "Total (THB)", hQty: "Boxes", perBox: "Per box", sumLbl: "Total", badQty: "Boxes must be a whole number, 1 or more",
      total: "Total", addRow: "+ Add row", add10: "+ Add 10 rows", copy: "Copy results for Excel",
      clear: "Clear all", rateTitle: "Rates and rules",
      tips: "<b>How to use:</b> enter district, postal code, box size (optional) weight per box (grams) and number of boxes (blank = 1) — or copy those columns from Excel, click the first cell and press <b>Ctrl+V</b> · Box <b>width+length+height must not exceed {max} cm</b> · Over {kg} kg is not priced: {contact}",
      bkk: "Bangkok area", upc: "Upcountry", km: "km", far: "over", remote: "remote",
      volW: "Volumetric", useW: "charged", needZip: "Enter a 5-digit postal code", sameArea: "All codes of this district cost the same — priced",
      badZip: "Invalid postal code", partDim: "Enter all 3 sides (or leave all blank)",
      overSize: "Box too large", overW: "Too heavy", needW: "Enter weight",
      fixed: "Corrected from", zipFilled: "Postal code filled in", zipMismatch: "District doesn't match this code — try",
      chooseZip: "This district has several codes:", notFound: "District not found for this postal code",
      copied: "Copied — paste into Excel", confirmClear: "Clear all rows?",
      weightCol: "Weight (g)", upTo: "up to", surDist: "Upcountry over {km} km +{add} THB",
      surRemote: "Island / mountain / remote area +{add} THB (on top of distance)",
      volNote: "Chargeable weight is the higher of actual and volumetric weight (W×L×H÷{div})",
      dataOn: "Postal database: {n} entries", dataOff: "No postal database loaded — using province from postal code"
    }
  };
  function t(k, vars) {
    var s = (T[lang][k] || T.th[k] || k);
    if (vars) for (var v in vars) s = s.split("{" + v + "}").join(vars[v]);
    return s;
  }

  /* ---------------- ฐานข้อมูลรหัสไปรษณีย์ ---------------- */
  // POSTAL_DATA: [[zip, อำเภอไทย, District EN, จังหวัดไทย, Province EN], ...]
  var byZip = {}, districts = [], dKey = {};
  if (Array.isArray(window.POSTAL_DATA)) {
    window.POSTAL_DATA.forEach(function (r) {
      var key = r[1] + "|" + r[3], d = dKey[key];
      if (!d) {
        d = dKey[key] = { th: r[1], en: r[2], pth: r[3], pen: r[4], zips: [],
                          nth: norm(r[1]), nen: norm(r[2]) };
        districts.push(d);
      }
      if (d.zips.indexOf(r[0]) < 0) d.zips.push(r[0]);
      (byZip[r[0]] = byZip[r[0]] || []);
      if (byZip[r[0]].indexOf(d) < 0) byZip[r[0]].push(d);
    });
  }

  /* ---------------- จับคำผิด ---------------- */
  function isThai(s) { return /[\u0E00-\u0E7F]/.test(s); }
  function norm(s) {
    s = String(s || "").toLowerCase().trim();
    s = s.replace(/^(กิ่งอำเภอ|อำเภอ|อ\.|เขต|ข\.)\s*/, "");
    s = s.replace(/\b(amphoe|amphur|amphor|khet|district|king amphoe)\b/g, "");
    s = s.replace(/\bmuang\b/g, "mueang").replace(/\bmuaeng\b/g, "mueang").replace(/\bkoh\b/g, "ko");
    return s.replace(/[\s\.\-_,()'"]/g, "");
  }
  function lev(a, b) {
    if (a === b) return 0;
    var m = a.length, n = b.length, prev = [], cur, i, j;
    for (j = 0; j <= n; j++) prev[j] = j;
    for (i = 1; i <= m; i++) {
      cur = [i];
      for (j = 1; j <= n; j++) {
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      }
      prev = cur;
    }
    return prev[n];
  }
  function score(q, name) {
    if (!q || !name) return 9;
    if (q === name) return 0;
    var d = lev(q, name) / Math.max(q.length, name.length);
    if (name.indexOf(q) === 0 && q.length >= 3) d = Math.min(d, 0.15); // พิมพ์ไม่ครบ
    // "เมือง" เฉย ๆ ไม่ให้ชนะ "เมืองเชียงใหม่" ด้วยวิธีนี้ ต้องใช้รหัสไปรษณีย์ช่วย
    return d;
  }
  function bestMatch(input, list) {
    var q = norm(input), th = isThai(input), best = null, bs = 9;
    // ชื่อเล่นที่คนชอบพิมพ์
    var ALIAS = { "โคราช": "เมืองนครราชสีมา", "korat": "mueangnakhonratchasima", "khorat": "mueangnakhonratchasima" };
    if (ALIAS[q]) q = ALIAS[q];
    list.forEach(function (d) {
      var s = th ? score(q, d.nth) : score(q, d.nen);
      // "เมือง" + จังหวัดไม่ต้องพิมพ์ครบ
      if (th && q === "เมือง" && d.nth.indexOf("เมือง") === 0) s = 0.05;
      if (!th && q === "mueang" && d.nen.indexOf("mueang") === 0) s = 0.05;
      if (s < bs) { bs = s; best = d; }
    });
    return { d: best, s: bs, th: th };
  }

  /* ---------------- คำนวณ ---------------- */
  function num(v) {
    v = String(v == null ? "" : v).replace(/[, ]/g, "");
    if (v === "") return null;
    var x = parseFloat(v);
    return isNaN(x) ? NaN : x;
  }
  function remoteByName(s) {
    if (!s) return null;
    var low = String(s).toLowerCase();
    for (var i = 0; i < window.REMOTE_NAMES.length; i++) {
      if (low.indexOf(window.REMOTE_NAMES[i]) >= 0) return window.REMOTE_NAMES[i];
    }
    return null;
  }

  function areaKey(z) {
    var p = z.slice(0, 2), prov = P[p] || [];
    return [p, window.DISTANCE_OVERRIDES[z] != null ? window.DISTANCE_OVERRIDES[z] : prov[2], !!window.REMOTE_ZIPS[z]].join("|");
  }
  function sameArea(zs) { return zs.every(function (z) { return areaKey(z) === areaKey(zs[0]); }); }

  function remoteByDistrict(r) {
    if (!r.matchedTh || !r.provTh) return null;
    var v = window.REMOTE_DISTRICTS[r.provTh];
    return (v === "*" || (v && v.indexOf(r.matchedTh) >= 0)) ? r.matchedTh : null;
  }
  function calc(r) {
    var o = { notes: [], price: null, contact: false };
    var zip = String(r.zip || "").replace(/\D/g, "");
    if (!zip && r.altZips && sameArea(r.altZips)) { zip = r.altZips[0]; o.sameArea = true; }
    var hasAny = COLS.some(function (c) { return String(r[c] || "").trim() !== ""; });
    if (!hasAny) return o;

    // --- พื้นที่ ---
    if (!zip) { o.notes.push(["warn", t("needZip")]); }
    if (o.sameArea) o.notes.push(["mut", t("sameArea")]);
    var prefix = zip.slice(0, 2), prov = P[prefix];
    if (zip && (zip.length !== 5 || !prov)) { o.notes.push(["bad", t("badZip")]); o.zipErr = true; prov = null; }

    // --- น้ำหนัก/ขนาด ---
    var w = num(r.weight), L = num(r.l), W = num(r.w), H = num(r.h);
    var dims = [L, W, H], given = dims.filter(function (x) { return x !== null; });
    var vol = null;
    if (given.length && given.length < 3) o.notes.push(["warn", t("partDim")]);
    if (given.length === 3 && given.every(function (x) { return x > 0; })) {
      var sum = L + W + H;
      if (sum > C.maxSumCm) {
        o.notes.push(["bad", t("overSize") + " (" + sum + " / " + C.maxSumCm + (lang === "th" ? " ซม.)" : " cm)")]);
        o.contact = true;
      }
      if (C.useVolumetric) vol = Math.ceil(L * W * H / C.volumetricDivisor * 1000);
    }
    if (w === null || isNaN(w) || w <= 0) { if (!o.contact) o.notes.push(["warn", t("needW")]); }

    if (!prov || o.zipErr) return o;
    var bkk = C.bkkPrefixes.indexOf(prefix) >= 0;
    var km = window.DISTANCE_OVERRIDES[zip] != null ? window.DISTANCE_OVERRIDES[zip] : prov[2];
    var remoteWhy = r.remote ? (lang === "th" ? "ติ๊กเอง" : "manual")
      : (remoteByDistrict(r) || window.REMOTE_ZIPS[zip] || window.REMOTE_PREFIXES[prefix] || remoteByName(r.district) || remoteByName(r.matchedTh) || remoteByName(r.matchedEn));
    o.zone = bkk ? "bkk" : "upc"; o.km = km; o.remote = remoteWhy;
    o.prov = r.provTh ? (lang === "th" ? r.provTh : r.provEn) : prov[lang === "th" ? 0 : 1];

    if (o.contact || w === null || isNaN(w) || w <= 0) return o;
    var charge = Math.max(w, vol || 0);
    o.vol = vol; o.charge = charge;
    if (charge > C.maxWeight) {
      o.notes.push(["bad", t("overW") + " " + (charge / 1000).toFixed(1) + (lang === "th" ? " กก." : " kg")]);
      o.contact = true; return o;
    }
    var tier = C.rates.filter(function (x) { return charge <= x.upTo; })[0];
    var base = bkk ? tier.bkk : tier.upc, adds = [];
    if (!bkk) {
      var ds = C.distanceSurcharges.slice().sort(function (a, b) { return b.overKm - a.overKm; })
        .filter(function (x) { return km > x.overKm; })[0];
      if (ds) adds.push([t("far") + " " + ds.overKm + " " + t("km"), ds.add]);
    }
    if (remoteWhy) adds.push([t("remote"), C.remoteSurcharge]);
    o.base = base; o.adds = adds;
    o.price = base + adds.reduce(function (s, a) { return s + a[1]; }, 0);
    var q = num(r.qty);
    if (q === null) q = 1;
    if (isNaN(q) || q < 1 || q !== Math.floor(q)) { o.notes.push(["bad", t("badQty")]); o.total = null; }
    else { o.qty = q; o.total = o.price * q; }
    return o;
  }

  /* ---------------- ตรวจ/แก้ชื่ออำเภอ ---------------- */
  function fixDistrict(r) {
    r.fixNote = null; r.altZips = null; r.matchedTh = r.matchedEn = r.provTh = r.provEn = null;
    if (!districts.length) return;
    var zip = String(r.zip || "").replace(/\D/g, ""), input = String(r.district || "").trim();
    var cand = byZip[zip];
    if (cand && !input && cand.length === 1) { setMatched(r, cand[0]); return; }
    if (!input) { if (cand) { r.provTh = cand[0].pth; r.provEn = cand[0].pen; } return; }

    var m = cand ? bestMatch(input, cand) : null;
    if (m && m.s <= 0.4) {
      applyFix(r, m, input);
      return;
    }
    // ไม่ตรงกับรหัส หรือยังไม่กรอกรหัส → หาทั้งประเทศ
    var g = bestMatch(input, districts);
    if (g.d && g.s <= 0.34) {
      if (!zip) {
        applyFix(r, g, input);
        if (g.d.zips.length === 1) { r.zip = g.d.zips[0]; r.fixNote = (r.fixNote ? r.fixNote + " · " : "") + t("zipFilled"); }
        else { r.zipHint = t("chooseZip") + " " + g.d.zips.join(", "); r.altZips = g.d.zips; }
      } else if (cand) {
        // มีรหัสแล้วแต่ชื่อไปตรงอำเภออื่น: ไม่แก้ชื่อทับ แค่เตือน
        r.provTh = cand[0].pth; r.provEn = cand[0].pen;
        r.zipHint = t("zipMismatch") + " " + g.d.zips.join(", ") + " (" + (g.th ? g.d.th : g.d.en) + ")";
      } else {
        applyFix(r, g, input);
      }
    } else if (cand) {
      r.zipHint = t("notFound");
      r.provTh = cand[0].pth; r.provEn = cand[0].pen;
    }
  }
  function setMatched(r, d) {
    r.matchedTh = d.th; r.matchedEn = d.en; r.provTh = d.pth; r.provEn = d.pen;
  }
  function applyFix(r, m, input) {
    setMatched(r, m.d);
    var proper = m.th ? m.d.th : m.d.en;
    if (proper && proper !== input) { r.fixNote = t("fixed") + " “" + input + "”"; r.district = proper; }
  }

  /* ---------------- ตาราง ---------------- */
  var tbody = document.querySelector("#grid tbody");
  function blank() { return { district: "", zip: "", l: "", w: "", h: "", weight: "", qty: "", remote: false }; }
  function save() { localStorage.setItem("ship_rows", JSON.stringify(rows.map(function (r) {
    return { district: r.district, zip: r.zip, l: r.l, w: r.w, h: r.h, weight: r.weight, remote: r.remote };
  }))); }
  function load() {
    try { rows = JSON.parse(localStorage.getItem("ship_rows")) || []; } catch (e) { rows = []; }
    while (rows.length < 10) rows.push(blank());
    rows.forEach(function (r) { fixDistrict(r); });
  }

  var LBL = {
    district: function () { return t("hDistrict"); }, zip: function () { return t("hZip"); },
    l: function () { return t("hL") + " (" + t("cm") + ")"; }, w: function () { return t("hW") + " (" + t("cm") + ")"; },
    h: function () { return t("hH") + " (" + t("cm") + ")"; }, weight: function () { return t("weightCol"); }, qty: function () { return t("hQty"); }
  };
  var PH = {
    district: function () { return lang === "th" ? "เช่น บางบัวทอง / Hat Yai" : "e.g. Hat Yai / บางบัวทอง"; },
    zip: function () { return "5 หลัก".replace("5 หลัก", lang === "th" ? "5 หลัก" : "5 digits"); },
    weight: function () { return lang === "th" ? "กรัม" : "grams"; },
    qty: function () { return "1"; }
  };
  function render() {
    tbody.innerHTML = "";
    rows.forEach(function (r, i) {
      var tr = document.createElement("tr");
      tr.innerHTML =
        '<td class="n" data-box="' + (lang === "th" ? "กล่องที่ " : "Box ") + (i + 1) + '">' + (i + 1) + "</td>" +
        COLS.map(function (c) {
          return '<td class="f-' + c + '" data-label="' + LBL[c]() + '"><input type="text" data-r="' + i + '" data-c="' + c + '" class="' + (c === "district" ? "" : "num") + '"' +
            (c === "zip" ? ' inputmode="numeric" maxlength="6" autocomplete="postal-code"' : c === "qty" ? ' inputmode="numeric"' : c !== "district" ? ' inputmode="decimal"' : ' autocomplete="off"') +
            ' placeholder="' + (PH[c] ? PH[c]() : "") + '"></td>';
        }).join("") +
        '<td class="chk"><label><input type="checkbox" data-r="' + i + '" data-c="remote"> <span class="mlabel">' + t("remoteLong") + '</span></label></td>' +
        '<td class="out"></td><td class="price" data-label="' + t("perBox") + '"></td><td class="price sum" data-label="' + t("sumLbl") + '"></td>' +
        '<td class="del"><button data-del="' + i + '" title="ลบ" aria-label="delete">×</button></td>';
      tbody.appendChild(tr);
      COLS.forEach(function (c) { tr.querySelector('[data-c="' + c + '"]').value = r[c] || ""; });
      tr.querySelector('[data-c="remote"]').checked = !!r.remote;
      paint(i);
    });
    paintTotal();
  }

  function paint(i) {
    var r = rows[i], tr = tbody.children[i]; if (!tr) return;
    var o = calc(r), out = tr.querySelector(".out"), pr = tr.querySelector(".price:not(.sum)"), sm = tr.querySelector(".sum");
    var h = "";
    if (o.prov) {
      h += '<span class="pill ' + (o.zone === "bkk" ? "z1" : "z2") + '">' + o.prov + " · " + t(o.zone) + "</span>";
      if (o.zone !== "bkk") h += '<span class="pill">~' + o.km + " " + t("km") + "</span>";
      if (o.remote) h += '<span class="pill add">' + t("remote") + ": " + o.remote + "</span>";
    }
    if (r.matchedTh && lang === "th" && r.matchedTh !== r.district) h += '<span class="note mut">' + r.matchedTh + "</span>";
    if (r.fixNote) h += '<span class="note ok">✓ ' + r.fixNote + "</span>";
    if (r.zipHint) h += '<span class="note warn">' + r.zipHint + "</span>";
    if (o.vol && o.vol > 0) h += '<span class="note mut">' + t("volW") + " " + fmt(o.vol) + " g · " + t("useW") + " " + fmt(o.charge) + " g</span>";
    if (o.adds && o.adds.length) h += '<span class="note warn">' + o.base + o.adds.map(function (a) { return " + " + a[1] + " (" + a[0] + ")"; }).join("") + "</span>";
    o.notes.forEach(function (n) { h += '<span class="note ' + n[0] + '">' + n[1] + "</span>"; });
    out.innerHTML = h;
    pr.className = "price" + (o.contact ? " contact" : "");
    pr.textContent = o.contact ? C.contactText[lang] : (o.price != null ? fmt(o.price) : "");
    sm.className = "price sum" + (o.contact ? " contact" : "");
    sm.textContent = o.contact ? "" : (o.total != null ? fmt(o.total) : "");
    if (o.qty > 1 && o.total != null) sm.setAttribute("data-label", t("sumLbl") + " (× " + o.qty + ")"); else sm.setAttribute("data-label", t("sumLbl"));
    var zi = tr.querySelector('[data-c="zip"]');
    zi.classList.toggle("err", !!(o.zipErr || r.zipHint === t("notFound")));
    tr.querySelector('[data-c="district"]').classList.toggle("fixed", !!r.fixNote);
    r._o = o;
  }
  function paintTotal() {
    var s = 0; rows.forEach(function (r) { if (r._o && r._o.total && !r._o.contact) s += r._o.total; });
    document.getElementById("total").textContent = fmt(s);
  }
  function fmt(n) { return Number(n).toLocaleString("en-US"); }

  tbody.addEventListener("input", function (e) {
    var el = e.target, i = +el.dataset.r, c = el.dataset.c; if (isNaN(i)) return;
    rows[i][c] = el.type === "checkbox" ? el.checked : el.value;
    if (c === "zip" || c === "district") { rows[i].fixNote = null; rows[i].zipHint = null; }
    paint(i); paintTotal(); save();
  });
  tbody.addEventListener("change", function (e) {
    var el = e.target, i = +el.dataset.r, c = el.dataset.c; if (isNaN(i)) return;
    if (c === "zip" || c === "district") refreshRow(i);
  });
  function refreshRow(i) {
    var r = rows[i], tr = tbody.children[i];
    r.zipHint = null; fixDistrict(r);
    tr.querySelector('[data-c="district"]').value = r.district || "";
    tr.querySelector('[data-c="zip"]').value = r.zip || "";
    paint(i); paintTotal(); save();
  }
  tbody.addEventListener("click", function (e) {
    var d = e.target.dataset.del; if (d == null) return;
    rows.splice(+d, 1); if (!rows.length) rows.push(blank()); render(); save();
  });
  // Enter = ลงแถวถัดไป
  tbody.addEventListener("keydown", function (e) {
    if (e.key !== "Enter" || !e.target.dataset.c) return;
    e.preventDefault();
    var i = +e.target.dataset.r + 1, c = e.target.dataset.c;
    if (i >= rows.length) { rows.push(blank()); render(); }
    var nx = tbody.querySelector('[data-r="' + i + '"][data-c="' + c + '"]'); if (nx) nx.focus();
  });

  /* ---------------- วางจาก Excel ---------------- */
  tbody.addEventListener("paste", function (e) {
    var el = e.target, c0 = COLS.indexOf(el.dataset.c); if (c0 < 0) return;
    var txt = (e.clipboardData || window.clipboardData).getData("text");
    if (!/[\t\n]/.test(txt.replace(/\r?\n$/, ""))) return; // ช่องเดียว ปล่อยให้วางปกติ
    e.preventDefault();
    var lines = txt.replace(/\r/g, "").replace(/\n+$/, "").split("\n").map(function (l) { return l.split("\t"); });
    // ข้ามหัวตาราง
    if (lines.length && /อำเภอ|เขต|district|รหัส|postal|zip|น้ำหนัก|weight|จำนวน|qty/i.test(lines[0].join(" "))) lines.shift();
    var r0 = +el.dataset.r;
    lines.forEach(function (cells, k) {
      var ri = r0 + k; while (ri >= rows.length) rows.push(blank());
      cells.forEach(function (v, j) { var c = COLS[c0 + j]; if (c) rows[ri][c] = v.trim(); });
      rows[ri].fixNote = rows[ri].zipHint = null; fixDistrict(rows[ri]);
    });
    while (rows.length < r0 + lines.length + 3) rows.push(blank());
    render(); save(); toast((lang === "th" ? "วาง " : "Pasted ") + lines.length + (lang === "th" ? " แถว" : " rows"));
  });

  /* ---------------- ปุ่ม ---------------- */
  document.getElementById("add").onclick = function () { rows.push(blank()); render(); save(); };
  document.getElementById("add10").onclick = function () { for (var k = 0; k < 10; k++) rows.push(blank()); render(); save(); };
  document.getElementById("clear").onclick = function () {
    if (!confirm(t("confirmClear"))) return;
    rows = []; for (var k = 0; k < 10; k++) rows.push(blank()); render(); save();
  };
  document.getElementById("copy").onclick = function () {
    var head = [t("hDistrict"), t("hZip"), t("hL"), t("hW"), t("hH"), t("weightCol"), t("hQty"), "จังหวัด/Province", t("hRemote"), t("hPrice"), t("hSum")];
    var out = [head.join("\t")];
    rows.forEach(function (r) {
      var o = r._o || {}; if (!COLS.some(function (c) { return String(r[c] || "").trim(); })) return;
      out.push([r.district, r.zip, r.l, r.w, r.h, r.weight, o.qty || r.qty || 1, o.prov || "", o.remote ? "Y" : "",
        o.contact ? C.contactText[lang] : (o.price != null ? o.price : ""), o.contact ? "" : (o.total != null ? o.total : "")].join("\t"));
    });
    navigator.clipboard.writeText(out.join("\n")).then(function () { toast(t("copied")); });
  };
  document.querySelectorAll(".lang button").forEach(function (b) {
    b.onclick = function () { lang = b.dataset.lang; localStorage.setItem("ship_lang", lang); applyLang(); };
  });
  function toast(s) { var x = document.getElementById("toast"); x.textContent = s; x.classList.add("show"); setTimeout(function () { x.classList.remove("show"); }, 1800); }

  function applyLang() {
    document.documentElement.lang = lang;
    document.title = t("title");
    document.querySelectorAll("[data-t]").forEach(function (el) { el.textContent = t(el.dataset.t); });
    document.querySelectorAll(".lang button").forEach(function (b) { b.classList.toggle("on", b.dataset.lang === lang); });
    document.getElementById("tips").innerHTML = t("tips", { max: C.maxSumCm, kg: C.maxWeight / 1000, contact: C.contactText[lang] });
    document.getElementById("dataflag").textContent = districts.length ? t("dataOn", { n: fmt(window.POSTAL_DATA.length) }) : t("dataOff");
    var rb = '<table class="rates"><tr><th>' + t("weightCol") + "</th><th>" + t("bkk") + "</th><th>" + t("upc") + "</th></tr>";
    var lo = 0;
    C.rates.forEach(function (x) { rb += "<tr><td>" + fmt(lo) + " – " + fmt(x.upTo) + "</td><td>" + x.bkk + "</td><td>" + x.upc + "</td></tr>"; lo = x.upTo + 1; });
    rb += "</table><ul>";
    C.distanceSurcharges.slice().sort(function (a, b) { return a.overKm - b.overKm; }).forEach(function (d) { rb += "<li>" + t("surDist", { km: d.overKm, add: d.add }) + "</li>"; });
    rb += "<li>" + t("surRemote", { add: C.remoteSurcharge }) + "</li>";
    if (C.useVolumetric) rb += "<li>" + t("volNote", { div: C.volumetricDivisor }) + "</li>";
    rb += "<li>" + t("tips", { max: C.maxSumCm, kg: C.maxWeight / 1000, contact: C.contactText[lang] }).replace(/^<b>.*?<\/b>.*?· /, "") + "</li></ul>";
    document.getElementById("ratebox").innerHTML = rb;
    rows.forEach(function (r) { r.zipHint = null; fixDistrict(r); });
    render();
  }

  load();
  applyLang();
})();
