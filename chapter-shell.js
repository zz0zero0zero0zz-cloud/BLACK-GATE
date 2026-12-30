/* shell: بيقرا الفصل رقم N من Firestore ويرسمه في صفحته */
(function () {
  var KEY = "AIzaSyCjpj2lRIoBePzU0S2kPHJ6_fHz9mNwR8c";
  var PID = "black-gate-2e247";
  var NOVEL = "البوابة السوداء";
  var MAX_PUBLIC = 27;   /* الفصول من 28 مش على الويب */
  var body = document.body;
  var n = Number(body.getAttribute("data-chapter") || 0);
  if (!n) return;
  if (n > MAX_PUBLIC) {
    document.title = "الفصل " + n + " — " + NOVEL;
    var h1 = document.getElementById("chTitle");
    if (h1) h1.textContent = "الفصل " + n;
    var body = document.getElementById("chBody");
    if (body) body.innerHTML = '<p class="ch-empty">الفصل ده مش متاح على الويب. هتلاقيه في تطبيق الرواية على أندرويد. <a href="./">ارجع لقائمة الفصول</a></p>';
    var rb = document.querySelector('meta[name="robots"]');
    if (rb) rb.setAttribute("content", "noindex,follow");
    return;
  }

  function el(id) { return document.getElementById(id); }
  function setMeta(sel, val) {
    var m = document.querySelector(sel);
    if (m) m.setAttribute("content", val);
  }
  function empty(msg) {
    var a = el("chBody");
    if (a) a.innerHTML = '<p class="ch-empty">' + msg + ' <a href="./">ارجع لقائمة الفصول</a></p>';
    var m = document.querySelector('meta[name="robots"]');
    if (m) m.setAttribute("content", "noindex,follow");
  }

  var url = "https://firestore.googleapis.com/v1/projects/" + PID +
            "/databases/(default)/documents:runQuery?key=" + KEY;
  var q = { structuredQuery: {
    from: [{ collectionId: "chapters" }],
    where: { fieldFilter: {
      field: { fieldPath: "order" }, op: "EQUAL",
      value: { integerValue: String(n) }
    } },
    limit: 1
  } };

  fetch(url, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(q) })
    .then(function (r) { return r.json(); })
    .then(function (rows) {
      var doc = null;
      if (Array.isArray(rows)) {
        for (var i = 0; i < rows.length; i++) {
          if (rows[i] && rows[i].document) { doc = rows[i].document; break; }
        }
      }
      if (!doc) return empty("الفصل ده لسه مش منشور.");
      var f = doc.fields || {};
      var title = f.title && f.title.stringValue ? f.title.stringValue : "";
      var content = f.content && f.content.stringValue ? f.content.stringValue : "";
      var type = f.type && f.type.stringValue ? f.type.stringValue : "main";
      var approved = !(f.approved && f.approved.booleanValue === false);
      if (!approved || type !== "main" || !content) return empty("الفصل ده لسه مش منشور.");

      var words = String(content).split(/\s+/).filter(function (w) { return w; }).length;
      var full = "الفصل " + n + (title ? ": " + title : "");
      document.title = full + " | " + NOVEL;
      if (el("chTitle")) el("chTitle").textContent = full;
      if (el("chCrumb")) el("chCrumb").textContent = "الفصل " + n;
      if (el("chMeta")) el("chMeta").textContent = "بقلم ZERO · " + words + " كلمة";
      setMeta('meta[property="og:title"]', full + " | " + NOVEL);
      setMeta('meta[name="twitter:title"]', full + " | " + NOVEL);
      var desc = "الفصل " + n + " من رواية " + NOVEL + " — بقلم ZERO.";
      setMeta('meta[name="description"]', desc);
      setMeta('meta[property="og:description"]', desc);
      setMeta('meta[name="twitter:description"]', desc);

      var a = el("chBody");
      if (a) {
        var lines = String(content).split(/\r?\n/), out = [];
        for (var j = 0; j < lines.length; j++) {
          var t = lines[j].replace(/\s+/g, " ").replace(/^ +| +$/g, "");
          if (t) out.push("<p>" + t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;") + "</p>");
        }
        a.innerHTML = out.join("");
      }
    })
    .catch(function () { empty("تعذر تحميل الفصل. جرّب تحديث الصفحة."); });
})();
