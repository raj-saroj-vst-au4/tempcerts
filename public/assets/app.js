/* Certify portal UI (jQuery). Generation logic lives in core.js (CertifyCore). */
$(function () {
  "use strict";
  const C = window.CertifyCore;

  const state = {
    template: null, // { name, kind, buffer, placeholders }
    data: null, //     { name, parsed }
    font: null, //     Uint8Array
    result: null, //   { blob, fileName }
    busy: false,
    preview: { mode: "template", boxes: null },
  };
  const MIME = {
    docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    pdf: "application/pdf",
  };

  const KIND_LABEL = { docx: "Word document", pptx: "PowerPoint presentation", pdf: "Fillable PDF" };

  drawRosette(document.getElementById("rosette"));

  /* ---------- helpers ---------- */

  const esc = (s) => $("<div>").text(String(s)).html();
  const plural = (n, one, many) => `${n.toLocaleString()} ${n === 1 ? one : many || one + "s"}`;
  const baseName = (n) => n.replace(/\.[^.]+$/, "");
  const fmtSize = (b) => (b < 1024 * 1024 ? `${Math.max(1, Math.round(b / 1024))} KB` : `${(b / 1048576).toFixed(1)} MB`);

  function note(kind, html) {
    return `<div class="note note-${kind}">${html}</div>`;
  }
  function messagesHtml(err) {
    const list = (err && err.userMessages) || [err && err.message ? err.message : String(err)];
    return list.map(esc).join("<br>");
  }
  function readFile(file) {
    return new Promise((resolve, reject) => {
      const r = new FileReader();
      r.onload = () => resolve(r.result);
      r.onerror = () => reject(new Error(`Couldn’t read ${file.name}.`));
      r.readAsArrayBuffer(file);
    });
  }
  function setStepEnabled($step, on) {
    $step.attr("aria-disabled", on ? "false" : "true");
    $step.find("input, select, button").not("#btn-download").prop("disabled", !on);
  }
  function showFileInZone($zone, file, extra) {
    $zone.addClass("has-file");
    $zone.find(".dz-empty").addClass("hidden");
    $zone
      .find(".dz-file")
      .removeClass("hidden")
      .html(
        `<span class="flex flex-wrap items-baseline justify-between gap-x-4 gap-y-1">
           <span class="min-w-0 break-all font-semibold">${esc(file.name)}</span>
           <span class="text-sm text-ink-soft">${esc(extra || fmtSize(file.size))} · <span class="underline underline-offset-4">Replace</span></span>
         </span>`
      );
  }
  function resetZone($zone) {
    $zone.removeClass("has-file");
    $zone.find(".dz-empty").removeClass("hidden");
    $zone.find(".dz-file").addClass("hidden").empty();
    $zone.find("input[type=file]").val("");
  }

  // Drag & drop onto the label-based dropzones
  $(".dropzone")
    .on("dragenter dragover", function (e) {
      e.preventDefault();
      if (!$(this).find("input").prop("disabled")) $(this).addClass("is-over");
    })
    .on("dragleave drop", function (e) {
      e.preventDefault();
      $(this).removeClass("is-over");
    })
    .on("drop", function (e) {
      const input = $(this).find("input[type=file]")[0];
      const files = e.originalEvent.dataTransfer && e.originalEvent.dataTransfer.files;
      if (input.disabled || !files || !files.length) return;
      handleFile(input.id, files[0]);
    });
  // Stop the browser opening files dropped outside a zone
  $(document).on("dragover drop", (e) => e.preventDefault());

  $("#file-template, #file-data, #file-font").on("change", function () {
    if (this.files && this.files[0]) handleFile(this.id, this.files[0]);
  });

  function handleFile(id, file) {
    if (state.busy) return;
    if (id === "file-template") loadTemplate(file);
    else if (id === "file-data") loadData(file);
    else if (id === "file-font") loadFont(file);
  }

  /* ---------- Step I: template ---------- */

  async function loadTemplate(file) {
    const $out = $("#template-result");
    clearData();
    state.template = null;
    $("#preview-panel, #pdf-font").addClass("hidden");
    setStepEnabled($("#step-data"), false);
    $("#btn-excel").prop("disabled", true);
    $("#excel-columns").text("");

    if (!C.kindFromName(file.name)) {
      resetZone($("#drop-template"));
      $out.removeClass("hidden").html(note("error", `“${esc(file.name)}” isn’t a template this tool can read. Upload a .docx, .pptx, .pdf, .png or .jpg.`));
      return;
    }
    showFileInZone($("#drop-template"), file, "Reading…");
    try {
      const prepared = await C.prepareTemplate(file.name, await readFile(file));
      const kind = prepared.kind;
      state.template = {
        name: file.name,
        kind,
        buffer: prepared.buffer,
        placeholders: prepared.placeholders,
        fromImage: prepared.fromImage,
        history: [], // previous buffers, for Undo
      };
      showFileInZone($("#drop-template"), file, `${prepared.fromImage ? "Image" : KIND_LABEL[kind]}, ${fmtSize(file.size)}`);
      $("#pdf-font").toggleClass("hidden", kind !== "pdf");
      updateTemplateSummary();
      setupPreview();
      scheduleSave();
    } catch (err) {
      resetZone($("#drop-template"));
      $out.removeClass("hidden").html(note("error", `<strong>${esc(file.name)}</strong> can’t be used yet.<br>${messagesHtml(err)}`));
    }
  }

  /** Placeholder chips, Excel columns and step locks, after upload or any template edit. */
  function updateTemplateSummary() {
    const t = state.template;
    const ph = t.placeholders;
    const $out = $("#template-result").removeClass("hidden");
    if (ph.length) {
      $out.html(
        `<p class="text-sm font-semibold">Found ${plural(ph.length, "placeholder")}</p>
         <div class="mt-3 flex flex-wrap gap-2">${ph.map((p) => `<span class="chip">${esc(p)}</span>`).join("")}</div>`
      );
    } else {
      $out.html(
        note(
          "warn",
          t.kind === "pdf"
            ? "No fields yet. Drag on the certificate below to add a field for each value that changes, like the name."
            : "No placeholders yet. Select text on the certificate below, such as a sample name, to turn it into a placeholder."
        )
      );
    }
    setStepEnabled($("#step-data"), ph.length > 0);
    $("#excel-columns").text(ph.length ? `${plural(ph.length, "column")}: ${ph.join(", ")}` : "");
    setupGenerateOptions();
  }

  /** Replace the working template after an edit made with the mouse. */
  async function applyTemplateChange(buffer, selected) {
    const t = state.template;
    t.history.push(t.buffer);
    if (t.history.length > 40) t.history.shift();
    await adoptBuffer(buffer, selected);
  }

  async function adoptBuffer(buffer, selected) {
    const t = state.template;
    const values = testValues();
    t.buffer = buffer;
    t.placeholders = await C.inspectBuffer(t.kind, buffer);
    state.preview.boxes = null;
    state.preview.selected = selected || null;
    updateTemplateSummary();
    buildTestFields(values);
    reparseData();
    clearResult();
    scheduleSave();
    await refreshPreview();
  }

  /** Re-check an already uploaded spreadsheet against the edited placeholders. */
  function reparseData() {
    const d = state.data;
    if (!d || !d.raw) return;
    const $out = $("#data-result");
    try {
      d.parsed = C.parseExcel(d.raw, state.template.placeholders);
      showFileInZone($("#drop-data"), { name: d.name }, `${plural(d.parsed.rows.length, "row")} in “${d.parsed.sheetName}”`);
      $out.removeClass("hidden").html(dataSummaryHtml(d.parsed));
      setStepEnabled($("#step-generate"), true);
    } catch (err) {
      d.parsed = null;
      $out.removeClass("hidden").html(note("error", `The template changed and <strong>${esc(d.name)}</strong> no longer fits it.<br>${messagesHtml(err)} Download the Excel template again.`));
      setStepEnabled($("#step-generate"), false);
    }
  }

  /* ---------- Step II: data ---------- */

  $("#btn-excel").on("click", function () {
    const t = state.template;
    if (!t) return;
    const bytes = C.buildExcelTemplate(t.placeholders, t.name);
    saveAs(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), `${baseName(t.name)} - data.xlsx`);
  });

  function clearData() {
    state.data = null;
    resetZone($("#drop-data"));
    $("#data-result").addClass("hidden").empty();
    clearResult();
    setStepEnabled($("#step-generate"), false);
  }

  async function loadData(file) {
    const t = state.template;
    if (!t) return;
    const $out = $("#data-result");
    state.data = null;
    clearResult();
    setStepEnabled($("#step-generate"), false);
    showFileInZone($("#drop-data"), file, "Reading…");
    try {
      const parsed = C.parseExcel(await readFile(file), t.placeholders);
      state.data = { name: file.name, raw: await readFile(file), parsed };
      showFileInZone($("#drop-data"), file, `${plural(parsed.rows.length, "row")} in “${parsed.sheetName}”`);
      $out.removeClass("hidden").html(dataSummaryHtml(parsed));
      setStepEnabled($("#step-generate"), true);
      setupGenerateOptions();
      scheduleSave();
    } catch (err) {
      resetZone($("#drop-data"));
      $out.removeClass("hidden").html(note("error", `<strong>${esc(file.name)}</strong> can’t be used.<br>${messagesHtml(err)}`));
    }
  }

  function dataSummaryHtml(parsed) {
    const parts = [];
    parts.push(note("ok", `<strong>${plural(parsed.rows.length, "certificate")}</strong> ready to generate.`));
    if (parsed.missing.length) {
      parts.push(
        note(
          "warn",
          `These placeholders have no matching column, so they will be left blank: <strong>${parsed.missing.map(esc).join(", ")}</strong>.
           Add the column to the first row of the sheet, or download the Excel template again.`
        )
      );
    }
    const blanks = Object.entries(parsed.blanks);
    if (blanks.length) {
      parts.push(
        note("warn", `Some cells are empty and will print blank: ${blanks.map(([k, n]) => `${esc(k)} (${plural(n, "row")})`).join(", ")}.`)
      );
    }
    if (parsed.extra.length) {
      parts.push(`<p class="text-sm text-ink-soft">Ignored columns not in the template: ${parsed.extra.map(esc).join(", ")}.</p>`);
    }

    const cols = parsed.matched;
    const shown = parsed.rows.slice(0, 5);
    parts.push(`
      <div class="overflow-x-auto rounded-md border border-rule bg-surface">
        <table class="w-full min-w-max text-left text-sm">
          <caption class="px-4 pb-1 pt-3 text-left text-xs text-ink-soft">
            ${shown.length < parsed.rows.length ? `First ${shown.length} of ${parsed.rows.length.toLocaleString()} rows` : "All rows"}
          </caption>
          <thead><tr class="border-b border-rule">
            <th class="px-4 py-2 font-semibold text-ink-soft">Row</th>
            ${cols.map((c) => `<th class="px-4 py-2 font-semibold">${esc(c)}</th>`).join("")}
            <th class="px-4 py-2"><span class="sr-only">Preview</span></th>
          </tr></thead>
          <tbody>
            ${shown
              .map(
                (r, i) => `<tr class="border-b border-rule/60 last:border-0">
                  <td class="px-4 py-2 tabular-nums text-ink-soft">${r.excelRow}</td>
                  ${cols.map((c) => `<td class="max-w-[22rem] truncate px-4 py-2 font-serif">${r.values[c] ? esc(r.values[c]) : '<span class="font-sans text-xs text-guilloche">empty</span>'}</td>`).join("")}
                  <td class="px-4 py-1.5 text-right"><button type="button" class="row-preview rounded px-2 py-1 text-sm font-semibold text-ink underline decoration-guilloche underline-offset-4 hover:decoration-ink" data-row="${i}">Preview</button></td>
                </tr>`
              )
              .join("")}
          </tbody>
        </table>
      </div>`);
    return parts.join("");
  }

  /* ---------- Step III: generate ---------- */

  function setupGenerateOptions() {
    const t = state.template;
    if (!t) return;
    const $sel = $("#name-column");
    const current = $sel.val();
    const options = t.placeholders.map((p) => `<option value="${esc(p)}">${esc(p)}</option>`);
    options.push(`<option value="">Numbers only (certificate-001, …)</option>`);
    $sel.html(options.join(""));
    const preferred = t.placeholders.includes(current) ? current : t.placeholders.find((p) => /name/i.test(p)) || t.placeholders[0];
    $sel.val(preferred);

    $("#output-format-text").text(
      t.kind === "pdf"
        ? "One PDF per row, filled from your fillable PDF."
        : `One ${t.kind === "docx" ? "Word (.docx)" : "PowerPoint (.pptx)"} file per row, same layout as your template. Open in ${t.kind === "docx" ? "Word" : "PowerPoint"} and use Save as PDF if you need PDFs.`
    );
    $("#pdf-options").toggleClass("hidden", t.kind !== "pdf");
  }

  async function loadFont(file) {
    state.font = null;
    $("#font-hint").text(`Using ${file.name} for the filled-in text.`);
    try {
      const bytes = new Uint8Array(await readFile(file));
      // Validate early so a bad font fails here, not halfway through generation
      const probe = await PDFLib.PDFDocument.create();
      probe.registerFontkit(window.fontkit);
      await probe.embedFont(bytes);
      state.font = bytes;
      state.fontName = file.name;
      clearResult();
      scheduleSave();
      if (state.preview.mode === "test") refreshPreview();
    } catch (e) {
      $("#file-font").val("");
      $("#font-hint").html(`<span class="text-seal-dark">“${esc(file.name)}” isn’t a font this tool can use. Upload a .ttf or .otf file.</span>`);
      return;
    }
  }
  $("#opt-flatten, #opt-combined, #name-column").on("change", function () {
    clearResult();
    scheduleSave();
  });

  function clearResult() {
    state.result = null;
    $("#btn-download").addClass("hidden");
    $("#generate-result").addClass("hidden").empty();
    $("#progress").addClass("hidden");
  }

  function setProgress(label, done, total, pct) {
    $("#progress").removeClass("hidden");
    $("#progress-label").text(label);
    $("#progress-count").text(total ? `${done.toLocaleString()} of ${total.toLocaleString()}` : "");
    $("#progress-fill").css("width", `${pct}%`);
    $("#progress-bar").attr("aria-valuenow", Math.round(pct));
  }

  $("#btn-generate").on("click", async function () {
    const t = state.template;
    const d = state.data;
    if (!t || !d || !d.parsed || state.busy) return;
    state.busy = true;
    clearResult();
    const $btn = $(this).prop("disabled", true).text("Generating…");
    $("#step-template, #step-data").find("input, button, select").prop("disabled", true);
    const total = d.parsed.rows.length;

    try {
      const res = await C.generate({
        kind: t.kind,
        template: t.buffer,
        templateName: t.name,
        rows: d.parsed.rows,
        nameColumn: $("#name-column").val() || null,
        fontBytes: t.kind === "pdf" ? state.font : null,
        flatten: $("#opt-flatten").is(":checked"),
        combined: $("#opt-combined").is(":checked"),
        onProgress(phase, done, of) {
          if (phase === "render") setProgress("Filling in certificates", done, of, (done / of) * 90);
          else setProgress("Packing the zip file", total, total, 90 + done / 10);
        },
      });

      const fileName = `${baseName(t.name)} - certificates.zip`;
      state.result = { blob: res.zip, fileName };
      setProgress(res.count ? "Done" : "Nothing generated", res.count, total, 100);

      const msgs = [];
      if (res.count) {
        msgs.push(
          note(
            "ok",
            `<strong>${plural(res.count, "certificate")}</strong> generated (${fmtSize(res.zip.size)}). Your download has started; if it didn’t, use <em>Download zip again</em>.`
          )
        );
        saveAs(res.zip, fileName);
        $("#btn-download").removeClass("hidden");
      }
      if (res.failures.length) {
        const shown = res.failures.slice(0, 8);
        msgs.push(
          note(
            res.count ? "warn" : "error",
            `<strong>${plural(res.failures.length, "row")} couldn’t be generated</strong>${res.count ? " (listed in _errors.txt inside the zip)" : ""}:
             <ul class="mt-2 list-disc space-y-1 pl-5">${shown.map((f) => `<li>Excel row ${f.excelRow}, ${esc(f.name)}: ${esc(f.message)}</li>`).join("")}</ul>
             ${res.failures.length > shown.length ? `<p class="mt-1">…and ${res.failures.length - shown.length} more.</p>` : ""}`
          )
        );
      }
      $("#generate-result").removeClass("hidden").html(msgs.join(""));
    } catch (err) {
      $("#progress").addClass("hidden");
      $("#generate-result").removeClass("hidden").html(note("error", `Generation stopped: ${messagesHtml(err)}`));
    } finally {
      state.busy = false;
      $btn.text("Generate certificates");
      $("#step-template").find("input, button").prop("disabled", false);
      setStepEnabled($("#step-data"), true);
      setStepEnabled($("#step-generate"), true);
    }
  });

  $("#btn-download").on("click", function () {
    if (state.result) saveAs(state.result.blob, state.result.fileName);
  });


  /* ---------- Preview and pilot test ---------- */

  function setupPreview() {
    state.preview = { mode: "template", boxes: null, selected: null, lastStyle: { fontKey: "serif", color: "#000000" } };
    buildTestFields({});
    $("#preview-stage").empty().css("height", "");
    $("#preview-panel").removeClass("hidden");
    setMode("template");
  }

  /** One input per placeholder, keeping values already typed for placeholders that still exist. */
  function buildTestFields(values) {
    const t = state.template;
    if (!t.placeholders.length) {
      $("#test-fields").html(`<p class="text-sm text-ink-soft sm:col-span-2">Test fields appear here once the template has a placeholder.</p>`);
      return;
    }
    $("#test-fields").html(
      t.placeholders
        .map(
          (p, i) => `<div>
            <label class="field-label" for="tf-${i}">${esc(p)}</label>
            <input class="field-input" id="tf-${i}" type="text" data-ph="${esc(p)}" placeholder="e.g. ${esc(C.exampleValue(p))}" value="${esc(values[p] || "")}">
          </div>`
        )
        .join("")
    );
  }

  function testValues() {
    const values = {};
    $("#test-fields input").each(function () {
      values[$(this).attr("data-ph")] = this.value.trim();
    });
    return values;
  }

  function setMode(mode) {
    state.preview.mode = mode;
    $(".seg-btn").each(function () {
      $(this).attr("aria-pressed", String($(this).data("mode") === mode));
    });
    hidePopover();
    refreshPreview();
  }

  let previewToken = 0;
  let previewTimer = null;
  function schedulePreview(delay) {
    clearTimeout(previewTimer);
    previewTimer = setTimeout(refreshPreview, delay == null ? 350 : delay);
  }

  async function refreshPreview() {
    clearTimeout(previewTimer);
    const t = state.template;
    if (!t) return;
    const token = ++previewToken;
    const stage = document.getElementById("preview-stage");
    const mode = state.preview.mode;
    $("#preview-caption").text(
      mode === "template"
        ? t.kind === "pdf"
          ? "Blank template. Dashed boxes are the fields that get filled."
          : "Blank template. Placeholders are highlighted."
        : "Finished certificate with your test values"
    );
    updateEditorBar();
    $("#preview-status").text("Rendering…");
    stage.classList.add("is-busy");
    try {
      const opts = { kind: t.kind };
      if (mode === "template") {
        opts.bytes = t.buffer;
        if (t.kind === "pdf") opts.fieldBoxes = state.preview.boxes || (state.preview.boxes = await C.pdfFieldBoxes(t.buffer));
        else opts.highlight = true;
      } else {
        opts.bytes = await C.renderSingle({ kind: t.kind, template: t.buffer, values: testValues(), fontBytes: state.font, flatten: true });
      }
      const noteText = await CertifyPreview.render(stage, opts);
      if (token !== previewToken || noteText === null) return;
      $("#preview-note").text(noteText);
      stage.classList.toggle("is-editable", mode === "template" && t.kind === "pdf");
      stage.classList.toggle("is-text-editable", mode === "template" && t.kind !== "pdf");
      markSelected();
      updateEditorBar();
    } catch (err) {
      if (token !== previewToken) return;
      CertifyPreview.showError(stage, C.describeError(err, t.kind, { fontBytes: state.font }));
      $("#preview-note").text("");
    } finally {
      if (token === previewToken) {
        stage.classList.remove("is-busy");
        $("#preview-status").text("");
      }
    }
  }

  $(".seg-btn").on("click", function () {
    setMode($(this).data("mode"));
  });
  $("#test-form").on("submit", (e) => e.preventDefault());
  $("#test-fields").on("input", "input", function () {
    scheduleSave();
    if (state.preview.mode !== "test") setMode("test");
    else schedulePreview();
  });
  $("#btn-test-example").on("click", function () {
    $("#test-fields input").each(function () {
      this.value = C.exampleValue($(this).attr("data-ph"));
    });
    setMode("test");
  });
  $("#btn-test-clear").on("click", function () {
    $("#test-fields input").val("");
    if (state.preview.mode === "test") refreshPreview();
    $("#test-fields input").first().trigger("focus");
  });
  $("#btn-test-download").on("click", async function () {
    const t = state.template;
    if (!t) return;
    const values = testValues();
    try {
      const bytes = await C.renderSingle({ kind: t.kind, template: t.buffer, values, fontBytes: state.font, flatten: true });
      const nameKey = t.placeholders.find((p) => /name/i.test(p) && values[p]);
      const base = (nameKey && C.safeFileName(values[nameKey])) || "test-certificate";
      saveAs(new Blob([bytes], { type: MIME[t.kind] }), `${base} (test).${t.kind}`);
    } catch (err) {
      CertifyPreview.showError(document.getElementById("preview-stage"), C.describeError(err, t.kind, { fontBytes: state.font }));
    }
  });

  // "Preview" on a data row loads that row into the test fields
  $("#data-result").on("click", ".row-preview", function () {
    const row = state.data && state.data.parsed && state.data.parsed.rows[Number($(this).data("row"))];
    if (!row) return;
    $("#test-fields input").each(function () {
      const v = row.values[$(this).attr("data-ph")];
      this.value = v == null ? "" : v;
    });
    setMode("test");
    document.getElementById("preview-panel").scrollIntoView({ behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth", block: "start" });
  });

  // Re-fit the preview when the stage width changes
  let lastStageWidth = 0;
  $(window).on("resize", function () {
    const w = $("#preview-stage").width();
    if (!state.template || !w || Math.abs(w - lastStageWidth) < 24) return;
    lastStageWidth = w;
    schedulePreview(250);
  });


  /* ---------- Template editor: add placeholders with the mouse ---------- */

  const stageEl = document.getElementById("preview-stage");
  const editingPdf = () => state.template && state.template.kind === "pdf" && state.preview.mode === "template";
  const editingOffice = () => state.template && state.template.kind !== "pdf" && state.preview.mode === "template";
  const SUGGESTED = ["Name", "Course", "Date", "Certificate No", "Organisation", "Event", "Grade"];

  function suggestName() {
    const used = new Set(state.template.placeholders.map(C.norm));
    const free = SUGGESTED.find((n) => !used.has(C.norm(n)));
    if (free) return free;
    let i = state.template.placeholders.length + 1;
    while (used.has(C.norm(`Field ${i}`))) i++;
    return `Field ${i}`;
  }

  let editChain = Promise.resolve();
  function queueEdit(fn) {
    editChain = editChain.then(fn).catch((err) => editorMessage(messagesHtml(err), true));
    return editChain;
  }

  function editorMessage(html, isError) {
    $("#editor-hint").html(isError ? `<span class="text-seal-dark">${html}</span>` : html);
    clearTimeout(editorMessage.timer);
    editorMessage.timer = setTimeout(() => updateEditorBar(true), isError ? 6000 : 3500);
  }

  function updateEditorBar(resetHint) {
    const t = state.template;
    const show = !!t && state.preview.mode === "template";
    $("#editor-bar").toggleClass("hidden", !show);
    if (!show) return;
    if (resetHint !== false) {
      $("#editor-hint").text(
        t.kind === "pdf"
          ? "Drag on the certificate to add a field. Drag a field to move it, drag its corner to resize, or click it to rename or style it. Text is always centered in its field."
          : "Select any text on the certificate, such as a sample name, to turn it into a placeholder. Lines with a placeholder are always centered."
      );
    }
    $("#btn-undo").prop("disabled", !t.history.length);
    $("#btn-download-template").toggleClass("hidden", !t.history.length);

    const box = t.kind === "pdf" && state.preview.selected && (state.preview.boxes || []).find((b) => b.name === state.preview.selected);
    $("#field-settings").toggleClass("hidden", !box).toggleClass("grid", !!box);
    if (box) {
      if (document.activeElement !== $("#fs-name")[0]) $("#fs-name").val(box.name);
      $("#fs-font").val(box.fontKey);
      $("#fs-size").val(box.fontSize);
      $("#fs-color").val(box.color);
    }
  }

  function markSelected() {
    $("#preview-stage .field-box").each(function () {
      $(this).toggleClass("is-selected", this.dataset.name === state.preview.selected);
    });
  }

  function selectField(name) {
    state.preview.selected = name;
    markSelected();
    updateEditorBar(false);
  }

  // Pixel box inside a rendered page → PDF points from the page's bottom-left
  function toPoints(wrap, left, top, width, height) {
    const k = Number(wrap.dataset.scale);
    const H = Number(wrap.dataset.pageHeight);
    return { page: Number(wrap.dataset.page), x: left / k, y: H - (top + height) / k, width: width / k, height: height / k };
  }
  function placeBox(el, left, top, width, height) {
    Object.assign(el.style, { left: `${left}px`, top: `${top}px`, width: `${width}px`, height: `${height}px` });
  }
  const clamp = (v, lo, hi) => Math.min(Math.max(v, lo), hi);

  let drag = null;
  stageEl.addEventListener("pointerdown", (e) => {
    if (!editingPdf() || e.button !== 0) return;
    const wrap = e.target.closest(".page-wrap");
    if (!wrap) return;
    e.preventDefault();
    const r = wrap.getBoundingClientRect();
    const x = e.clientX - r.left;
    const y = e.clientY - r.top;
    const box = e.target.closest(".field-box");
    if (box) {
      selectField(box.dataset.name);
      drag = {
        mode: e.target.classList.contains("handle") ? "resize" : "move",
        wrap, box, x, y, moved: false,
        orig: { left: box.offsetLeft, top: box.offsetTop, width: box.offsetWidth, height: box.offsetHeight },
      };
    } else {
      const el = document.createElement("div");
      el.className = "field-box is-drawing";
      wrap.appendChild(el);
      placeBox(el, x, y, 0, 0);
      drag = { mode: "draw", wrap, box: el, x, y, moved: false };
    }
    stageEl.setPointerCapture(e.pointerId);
  });

  stageEl.addEventListener("pointermove", (e) => {
    if (!drag) return;
    const r = drag.wrap.getBoundingClientRect();
    const W = r.width;
    const H = r.height;
    const x = clamp(e.clientX - r.left, 0, W);
    const y = clamp(e.clientY - r.top, 0, H);
    const dx = x - drag.x;
    const dy = y - drag.y;
    if (Math.abs(dx) + Math.abs(dy) > 3) drag.moved = true;
    const o = drag.orig;
    if (drag.mode === "move") placeBox(drag.box, clamp(o.left + dx, 0, W - o.width), clamp(o.top + dy, 0, H - o.height), o.width, o.height);
    else if (drag.mode === "resize") placeBox(drag.box, o.left, o.top, clamp(o.width + dx, 12, W - o.left), clamp(o.height + dy, 10, H - o.top));
    else placeBox(drag.box, Math.min(x, drag.x), Math.min(y, drag.y), Math.abs(dx), Math.abs(dy));
  });

  function endDrag() {
    if (!drag) return;
    const d = drag;
    drag = null;
    const b = d.box;
    const pt = toPoints(d.wrap, b.offsetLeft, b.offsetTop, b.offsetWidth, b.offsetHeight);
    if (d.mode === "draw") {
      if (!d.moved || b.offsetWidth < 12 || b.offsetHeight < 8) {
        b.remove();
        selectField(null);
        return;
      }
      const style = state.preview.lastStyle;
      const fontSize = clamp(Math.round(pt.height * 0.62), 6, 96);
      queueEdit(async () => {
        const res = await C.pdfEditField(state.template.buffer, Object.assign({ type: "add", name: suggestName(), fontSize }, style, pt));
        await applyTemplateChange(res.buffer, res.name);
        $("#fs-name").trigger("focus").trigger("select");
        editorMessage(`Added “${esc(res.name)}”. Type a different name above if needed.`);
      });
    } else if (d.moved) {
      const name = b.dataset.name;
      queueEdit(async () => {
        const res = await C.pdfEditField(state.template.buffer, Object.assign({ type: "update", name }, pt));
        await applyTemplateChange(res.buffer, res.name);
      });
    }
  }
  stageEl.addEventListener("pointerup", endDrag);
  stageEl.addEventListener("pointercancel", endDrag);

  function updateSelected(changes) {
    const name = state.preview.selected;
    if (!name) return;
    queueEdit(async () => {
      const res = await C.pdfEditField(state.template.buffer, Object.assign({ type: "update", name }, changes));
      await applyTemplateChange(res.buffer, res.name);
    });
  }
  $("#fs-name")
    .on("change", function () {
      const v = this.value.trim();
      if (v && v !== state.preview.selected) updateSelected({ newName: v });
      else this.value = state.preview.selected || "";
    })
    .on("keydown", function (e) {
      if (e.key === "Enter") {
        e.preventDefault();
        this.blur();
      }
    });
  $("#fs-font").on("change", function () {
    state.preview.lastStyle.fontKey = this.value;
    updateSelected({ fontKey: this.value });
  });
  $("#fs-size").on("change", function () {
    const v = Math.max(0, Number(this.value) || 0);
    updateSelected({ fontSize: v });
  });
  $("#fs-color").on("change", function () {
    state.preview.lastStyle.color = this.value;
    updateSelected({ color: this.value });
  });
  function deleteSelected() {
    const name = state.preview.selected;
    if (!name) return;
    queueEdit(async () => {
      const res = await C.pdfEditField(state.template.buffer, { type: "remove", name });
      await applyTemplateChange(res.buffer, null);
      editorMessage(`Deleted “${esc(name)}”. Use Undo to bring it back.`);
    });
  }
  $("#fs-delete").on("click", deleteSelected);
  $(document).on("keydown", function (e) {
    if (!editingPdf() || !state.preview.selected) return;
    if (/^(INPUT|SELECT|TEXTAREA)$/.test(document.activeElement.tagName)) return;
    if (e.key === "Delete" || e.key === "Backspace") {
      e.preventDefault();
      deleteSelected();
    } else if (e.key === "Escape") selectField(null);
  });

  // Word / PowerPoint: select text in the preview → make it a placeholder
  function hidePopover() {
    $("#ph-popover").addClass("hidden");
    $("#ph-error").addClass("hidden").text("");
    state.preview && (state.preview.pendingText = null);
  }
  function guessName(text) {
    if (/\b\d{1,2}[\s/.-]+(\w+|\d{1,2})[\s/.-]+\d{2,4}\b/.test(text) || /\b(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\b.*\d{4}/i.test(text)) return "Date";
    if (/^[A-Z]{2,}[-/ ]?\d+|^\d{3,}$/.test(text)) return "Certificate No";
    return suggestName();
  }
  $(stageEl).on("mouseup", function () {
    if (!editingOffice()) return;
    setTimeout(() => {
      const sel = window.getSelection();
      const text = sel && sel.rangeCount ? sel.toString().replace(/\s+/g, " ").trim() : "";
      if (!text || !stageEl.contains(sel.anchorNode)) return;
      const r = sel.getRangeAt(0).getBoundingClientRect();
      const wrapR = document.getElementById("stage-wrap").getBoundingClientRect();
      const $pop = $("#ph-popover").removeClass("hidden");
      const popW = $pop.outerWidth();
      $pop.css({
        left: clamp(r.left - wrapR.left, 8, wrapR.width - popW - 8),
        top: clamp(r.bottom - wrapR.top + 10, 8, wrapR.height - 8),
      });
      state.preview.pendingText = text;
      $("#ph-selected").text(text.length > 48 ? text.slice(0, 46) + "…" : text);
      $("#ph-error").addClass("hidden");
      $("#ph-name").val(guessName(text)).trigger("focus").trigger("select");
    }, 0);
  });
  $("#ph-popover").on("submit", function (e) {
    e.preventDefault();
    const text = state.preview.pendingText;
    const name = $("#ph-name").val();
    if (!text) return hidePopover();
    queueEdit(async () => {
      try {
        const res = C.officeMakePlaceholder(state.template.buffer, state.template.kind, text, name);
        hidePopover();
        window.getSelection().removeAllRanges();
        await applyTemplateChange(res.buffer, null);
        editorMessage(`Replaced ${res.count === 1 ? "it" : `${res.count} places`} with <strong>{{${esc(name.trim())}}}</strong>.`);
      } catch (err) {
        $("#ph-error").removeClass("hidden").html(messagesHtml(err));
      }
    });
  });
  $("#ph-cancel").on("click", hidePopover);
  $("#ph-popover").on("keydown", (e) => e.key === "Escape" && hidePopover());
  $(document).on("mousedown", function (e) {
    if (!$(e.target).closest("#ph-popover, #preview-stage").length) hidePopover();
  });

  $("#btn-undo").on("click", function () {
    const t = state.template;
    if (!t || !t.history.length) return;
    queueEdit(async () => {
      const prev = t.history.pop();
      await adoptBuffer(prev, null);
      editorMessage("Undone.");
    });
  });
  $("#btn-download-template").on("click", function () {
    const t = state.template;
    if (!t) return;
    saveAs(new Blob([t.buffer], { type: MIME[t.kind] }), `${baseName(t.name)} (with placeholders).${t.kind}`);
  });


  /* ---------- Session: keep work in this browser for 15 minutes ---------- */

  const S = window.CertifySession;
  let saveTimer = null;
  function scheduleSave() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveNow, 400);
  }
  function saveNow() {
    const t = state.template;
    if (!t) return S.clear();
    return S.save({
      template: { name: t.name, kind: t.kind, buffer: t.buffer, fromImage: !!t.fromImage, history: t.history.slice(-10) },
      data: state.data && state.data.raw ? { name: state.data.name, raw: state.data.raw } : null,
      font: state.font ? { name: state.fontName || "font", bytes: state.font } : null,
      testValues: testValues(),
      mode: state.preview.mode,
      options: { nameColumn: $("#name-column").val(), flatten: $("#opt-flatten").is(":checked"), combined: $("#opt-combined").is(":checked") },
    });
  }
  // Drop the stored copy once it is older than 15 minutes, even while this tab stays open.
  setInterval(() => S.expireIfStale(), 60 * 1000);

  async function restoreSession() {
    const rec = await S.load();
    if (!rec || !rec.template || state.template) return;
    const r = rec.template;
    try {
      state.template = {
        name: r.name,
        kind: r.kind,
        buffer: r.buffer,
        placeholders: await C.inspectBuffer(r.kind, r.buffer),
        fromImage: r.fromImage,
        history: r.history || [],
      };
    } catch (e) {
      state.template = null;
      return S.clear();
    }
    const t = state.template;
    showFileInZone($("#drop-template"), { name: t.name }, `${t.fromImage ? "Image" : KIND_LABEL[t.kind]}, ${fmtSize(t.buffer.byteLength)}`);
    $("#pdf-font").toggleClass("hidden", t.kind !== "pdf");
    if (rec.font) {
      state.font = rec.font.bytes;
      state.fontName = rec.font.name;
      $("#font-hint").text(`Using ${rec.font.name} for the filled-in text.`);
    }
    updateTemplateSummary();
    setupPreview();
    buildTestFields(rec.testValues || {});
    if (rec.data) {
      state.data = { name: rec.data.name, raw: rec.data.raw, parsed: null };
      reparseData();
    }
    const o = rec.options || {};
    if (o.nameColumn != null && $(`#name-column option[value="${CSS.escape(o.nameColumn)}"]`).length) $("#name-column").val(o.nameColumn);
    if (o.flatten != null) $("#opt-flatten").prop("checked", o.flatten);
    if (o.combined != null) $("#opt-combined").prop("checked", o.combined);
    if (rec.mode === "test") setMode("test");

    const mins = Math.max(0, Math.round((Date.now() - rec.savedAt) / 60000));
    const left = Math.max(1, Math.round((S.TTL_MS - (Date.now() - rec.savedAt)) / 60000));
    $("#restore-text").html(
      `Restored your work from ${mins < 1 ? "less than a minute" : plural(mins, "minute")} ago${rec.data ? ", including the spreadsheet" : ""}. It stays saved in this browser for 15 minutes after each change (${plural(left, "minute")} left now).`
    );
    $("#restore-banner").removeClass("hidden").addClass("flex");
  }

  $("#btn-start-over").on("click", async function () {
    await S.clear();
    location.reload();
  });

  restoreSession();

  /* ---------- Rosette (guilloché, as on banknotes and certificates) ---------- */

  function drawRosette(svg) {
    if (!svg) return;
    const NS = "http://www.w3.org/2000/svg";
    // Each band: base radius, wave amplitude, petals, number of interleaved lines
    const bands = [
      { r: 86, a: 8, n: 24, lines: 5, w: 0.55 },
      { r: 62, a: 12, n: 15, lines: 6, w: 0.5 },
      { r: 38, a: 10, n: 10, lines: 6, w: 0.5 },
      { r: 16, a: 6, n: 6, lines: 4, w: 0.45 },
    ];
    let delay = 0;
    bands.forEach((b) => {
      for (let j = 0; j < b.lines; j++) {
        const phase = (j / b.lines) * ((2 * Math.PI) / b.n);
        let d = "";
        for (let i = 0; i <= 720; i++) {
          const th = (i / 720) * 2 * Math.PI;
          const rr = b.r + b.a * Math.sin(b.n * th + phase * b.n) + (b.a / 3) * Math.cos(2 * b.n * th);
          d += `${i ? "L" : "M"}${(rr * Math.cos(th)).toFixed(2)} ${(rr * Math.sin(th)).toFixed(2)}`;
        }
        const path = document.createElementNS(NS, "path");
        path.setAttribute("d", d + "Z");
        path.setAttribute("fill", "none");
        path.setAttribute("stroke", "currentColor");
        path.setAttribute("stroke-width", b.w);
        svg.appendChild(path);
        path.style.setProperty("--len", Math.ceil(path.getTotalLength()));
        path.style.animationDelay = `${delay}ms`;
        delay += 35;
      }
    });
    // The seal at the centre, in the one accent colour
    const seal = document.createElementNS(NS, "circle");
    seal.setAttribute("r", "7");
    seal.setAttribute("fill", "#9e2b25");
    svg.appendChild(seal);
  }
});
