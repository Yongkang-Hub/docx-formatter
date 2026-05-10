(function () {
  var fileInput = document.getElementById("fileInput");
  var dropZone = document.getElementById("dropZone");
  var fileName = document.getElementById("fileName");
  var submitBtn = document.getElementById("submitBtn");
  var statusEl = document.getElementById("status");
  var customOptions = document.getElementById("customOptions");
  var loadingOverlay = document.getElementById("loadingOverlay");
  var loadingText = document.getElementById("loadingText");
  var progressBar = document.getElementById("progressBar");
  var previewColumn = document.getElementById("previewColumn");
  var previewSummary = document.getElementById("previewSummary");
  var previewDownload = document.getElementById("previewDownload");
  var previewClose = document.getElementById("previewClose");
  var mainLayout = document.getElementById("mainLayout");

  var currentJobId = null;
  var currentFilename = null;
  var currentPreviewData = null;

  // ── File input ──
  dropZone.addEventListener("click", function () {
    fileInput.value = "";  // clear so re-selecting the same file fires change
  });

  fileInput.addEventListener("change", function () {
    if (fileInput.files.length > 0) {
      fileName.textContent = fileInput.files[0].name;
    }
  });

  dropZone.addEventListener("dragover", function (e) {
    e.preventDefault();
    dropZone.classList.add("dragover");
  });

  dropZone.addEventListener("dragleave", function () {
    dropZone.classList.remove("dragover");
  });

  dropZone.addEventListener("drop", function (e) {
    e.preventDefault();
    dropZone.classList.remove("dragover");
    if (e.dataTransfer.files.length > 0) {
      var f = e.dataTransfer.files[0];
      fileInput.files = e.dataTransfer.files;
      fileName.textContent = f.name;
    }
  });

  // ── Preset toggle ──
  document.querySelectorAll("input[name='preset']").forEach(function (radio) {
    radio.addEventListener("change", function () {
      customOptions.classList.toggle("disabled", radio.value === "cn" || radio.value === "none");
    });
  });

  // ── Loading helpers ──
  function showLoading(msg) {
    loadingText.textContent = msg;
    loadingOverlay.hidden = false;
  }

  function updateLoading(msg, pct) {
    loadingText.textContent = msg;
    progressBar.style.width = pct + "%";
  }

  function hideLoading() {
    loadingOverlay.hidden = true;
    progressBar.style.width = "0%";
  }

  // ── Build Word-like page HTML ──
  function buildWordPage(previewData, formatOpts) {
    var pageInfo = previewData.page_info || {};
    var paragraphs = previewData.paragraphs || [];
    if (!paragraphs.length) {
      return '<p style="color:#999; text-align:center; padding:40px 0;">（无文本内容）</p>';
    }

    // Determine page-level CSS vars from options
    var bodyFont = formatOpts.font_name || "";
    var bodySize = formatOpts.font_size || 12;
    var lineH = formatOpts.line_spacing || 1.5;
    var indent = formatOpts.first_line_indent || null;
    var titleFont = formatOpts.title_font_name || bodyFont;
    var titleSize = formatOpts.title_font_size || bodySize;
    var headingFont = formatOpts.heading_font_name || bodyFont;
    var headingSize = formatOpts.heading_font_size || bodySize;

    var html = "";
    for (var i = 0; i < paragraphs.length; i++) {
      var p = paragraphs[i];
      var style = "";
      var cls = "";

      // First text paragraph = title
      if (i === 0) {
        if (titleFont) style += "font-family: \"" + titleFont + "\", serif; ";
        if (titleSize) style += "font-size: " + titleSize + "pt; ";
        style += "font-weight: bold; ";
        style += "text-align: center; ";
        style += "margin-bottom: 0.8em; ";
        cls = " word-title";
      } else {
        // Body text
        if (bodyFont) style += "font-family: \"" + bodyFont + "\", serif; ";
        if (bodySize) style += "font-size: " + bodySize + "pt; ";

        // Detect heading candidates (short lines, numbered sections, etc.)
        var text = p.text || "";
        var isHeading = _isHeading(text, i);
        if (isHeading) {
          if (headingFont) style += "font-family: \"" + headingFont + "\", serif; ";
          if (headingSize) style += "font-size: " + headingSize + "pt; ";
          style += "font-weight: bold; ";
          style += "margin-top: 1em; margin-bottom: 0.4em; ";
          cls = " word-heading";
        } else {
          // Normal paragraph
          if (p.alignment && p.alignment !== "JUSTIFY") {
            var align = p.alignment.toLowerCase();
            style += "text-align: " + align + "; ";
          } else {
            style += "text-align: justify; ";
          }
          // First-line indent for body paragraphs (not after headings)
          if (indent != null && indent > 0) {
            style += "text-indent: " + (indent / 0.035) + "em; ";
          }
        }
      }

      // Line height
      if (lineH) style += "line-height: " + lineH + "; ";

      html += "<p class=\"" + cls.trim() + "\" style=\"" + style + "\">" + escapeHTML(p.text) + "</p>";
    }
    return html;
  }

  function _isHeading(text, idx) {
    if (!text) return false;
    if (text.length > 120) return false;
    if (text.endsWith(".")) return false;
    if (/^[\d.I]+\.?\s+\w/.test(text)) return true;
    var headings = [
      "abstract", "introduction", "methods", "results", "discussion", "conclusion",
      "references", "acknowledgments", "acknowledgements", "appendix", "supplementary",
      "background", "related work", "methodology", "experiment", "evaluation",
      "摘要", "引言", "绪论", "前言", "方法", "研究方法", "实验方法",
      "结果", "结果与讨论", "讨论", "结论", "总结", "参考文献",
      "致谢", "附录", "背景", "相关工作", "实验", "评价", "综述", "关键词",
      "一、引言", "Abstract"
    ];
    if (headings.indexOf(text.toLowerCase()) >= 0) return true;
    if (/^[一二三四五六七八九十]、/.test(text)) return true;
    if (/^[1-9][.、]/.test(text) && text.length < 60) return true;
    return false;
  }

  function escapeHTML(s) {
    return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
  }

  function buildSummary(data) {
    var opts = data.options || {};
    var tags = [];
    if (opts.preset === "cn") tags.push("预设: 中文核心期刊");
    else if (opts.preset === "none") tags.push("预设: 无");
    else tags.push("预设: 自定义");

    if (opts.font_name) tags.push("正文: " + opts.font_name + " " + (opts.font_size || "") + "pt");
    if (opts.line_spacing) tags.push("行距: " + opts.line_spacing + "x");
    if (opts.margin_top != null) tags.push("页边距: " + opts.margin_top + "/" + opts.margin_bottom + "/" + opts.margin_left + "/" + opts.margin_right + " cm");
    if (opts.page_number_position) tags.push("页码: " + opts.page_number_position);
    if (opts.first_line_indent != null && opts.first_line_indent > 0) tags.push("缩进: " + opts.first_line_indent + "cm");
    if (opts.header_text) tags.push("页眉: " + opts.header_text);

    return tags.map(function (t) { return '<span class="summary-tag">' + t + '</span>'; }).join("");
  }

  function showPreview(data) {
    currentPreviewData = data;
    var opts = data.options || {};

    // Summary tags
    previewSummary.innerHTML = buildSummary(data);

    // Build Word-page HTML for before & after
    var beforeHTML = buildWordPage(data.before, {});  // original: no forced opts
    var afterHTML = buildWordPage(data.after, opts);   // formatted: apply opts

    document.getElementById("beforePage").innerHTML = beforeHTML;
    document.getElementById("afterPage").innerHTML = afterHTML;
    document.getElementById("beforePageSingle").innerHTML = beforeHTML;
    document.getElementById("afterPageSingle").innerHTML = afterHTML;

    // Show preview column
    previewColumn.hidden = false;
    mainLayout.classList.add("has-preview");

    // Reset tabs
    document.querySelectorAll(".preview-tab").forEach(function (t) { t.classList.remove("active"); });
    var compareTab = document.querySelector(".preview-tab[data-tab='compare']");
    if (compareTab) compareTab.classList.add("active");
    document.getElementById("viewCompare").hidden = false;
    document.getElementById("viewBefore").hidden = true;
    document.getElementById("viewAfter").hidden = true;

    // Scroll preview into view
    previewColumn.scrollIntoView({ behavior: "smooth", block: "start" });
  }

  function hidePreview() {
    previewColumn.hidden = true;
    mainLayout.classList.remove("has-preview");
  }

  // ── Tab switching ──
  document.querySelectorAll(".preview-tab").forEach(function (tab) {
    tab.addEventListener("click", function () {
      document.querySelectorAll(".preview-tab").forEach(function (t) { t.classList.remove("active"); });
      tab.classList.add("active");
      var view = tab.dataset.tab;
      document.getElementById("viewCompare").hidden = view !== "compare";
      document.getElementById("viewBefore").hidden = view !== "before";
      document.getElementById("viewAfter").hidden = view !== "after";
    });
  });

  // ── Preview actions ──
  previewDownload.addEventListener("click", function () {
    if (currentJobId) {
      window.location.href = "/download/" + currentJobId;
    }
  });

  previewClose.addEventListener("click", function () {
    hidePreview();
  });

  // ── Collect options ──
  function getOptions() {
    var preset = document.querySelector("input[name='preset']:checked").value;
    if (preset !== "custom") return { preset: preset, options: null };

    function val(id) {
      var el = document.getElementById(id);
      if (!el) return null;
      var v = el.value;
      if (v === "") return null;
      return v;
    }

    function floatVal(id) {
      var el = document.getElementById(id);
      if (!el || el.value === "") return null;
      return parseFloat(el.value);
    }

    var options = {
      font_name: val("optFont"),
      font_size: val("optFontSize") ? parseFloat(val("optFontSize")) : null,
      line_spacing: val("optLineSpacing") ? parseFloat(val("optLineSpacing")) : null,
      paper_size: val("optPaperSize"),
      page_number_position: val("optPageNumber") || null,
      title_font_name: val("optTitleFont"),
      title_font_size: val("optTitleFontSize") ? parseFloat(val("optTitleFontSize")) : null,
      heading_font_name: val("optHeadingFont"),
      heading_font_size: val("optHeadingFontSize") ? parseFloat(val("optHeadingFontSize")) : null,
      first_line_indent: val("optIndent") ? parseFloat(val("optIndent")) : null,
      heading_bold: document.getElementById("optHeadingBold").checked,
      header_text: val("optHeaderText"),
      header_position: val("optHeaderPosition"),
      header_rule: document.getElementById("optHeaderRule").checked,
      margin_top: floatVal("optMarginTop"),
      margin_bottom: floatVal("optMarginBottom"),
      margin_left: floatVal("optMarginLeft"),
      margin_right: floatVal("optMarginRight"),
    };

    return { preset: preset, options: JSON.stringify(options) };
  }

  // ── Submit ──
  submitBtn.addEventListener("click", function () {
    if (!fileInput.files.length) {
      setStatus("请先选择文件。", "error");
      return;
    }

    var file = fileInput.files[0];
    if (!file.name.toLowerCase().endsWith(".docx")) {
      setStatus("仅支持 .docx 文件。", "error");
      return;
    }

    hidePreview();
    submitBtn.disabled = true;
    setStatus("", "");

    showLoading("正在上传文件…");
    updateLoading("正在上传文件…", 10);

    var formData = new FormData();
    formData.append("file", file);
    var opts = getOptions();
    formData.append("preset", opts.preset);
    if (opts.options) {
      formData.append("options", opts.options);
    }

    var t1 = setTimeout(function () { updateLoading("正在分析文档…", 35); }, 400);
    var t2 = setTimeout(function () { updateLoading("正在应用格式…", 65); }, 900);
    var t3 = setTimeout(function () { updateLoading("正在生成预览…", 85); }, 1500);

    fetch("/format", { method: "POST", body: formData })
      .then(function (resp) { return resp.json().then(function (data) { return { ok: resp.ok, data: data }; }); })
      .then(function (result) {
        clearTimeout(t1); clearTimeout(t2); clearTimeout(t3);

        if (!result.ok) {
          hideLoading();
          setStatus(result.data.error || "处理失败。", "error");
          submitBtn.disabled = false;
          return;
        }

        updateLoading("格式化完成！", 100);

        currentJobId = result.data.job_id;
        currentFilename = result.data.filename;

        setTimeout(function () {
          hideLoading();
          setStatus("格式完成", "success");
          if (result.data.preview) {
            showPreview(result.data.preview);
          }
          // Auto download
          window.location.href = "/download/" + result.data.job_id;
          submitBtn.disabled = false;
        }, 500);
      })
      .catch(function () {
        clearTimeout(t1); clearTimeout(t2); clearTimeout(t3);
        hideLoading();
        setStatus("网络错误，请重试。", "error");
        submitBtn.disabled = false;
      });
  });

  function setStatus(msg, cls) {
    statusEl.textContent = msg;
    statusEl.className = "status " + (cls || "");
  }
})();
