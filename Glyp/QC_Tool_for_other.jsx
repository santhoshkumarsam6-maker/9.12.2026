function main() {

    // ============================================================
    // DOCUMENT CHECK
    // ============================================================

    if (app.documents.length === 0) {
        alert("No document open.");
        return;
    }

    var doc = app.activeDocument;

    if (!doc.saved) {
        alert("Please save the document before running QC.");
        return;
    }

    // ============================================================
    // PROGRESS BAR
    // ============================================================

    var progressWin = null;
    var progressBar = null;
    var progressText = null;

    function startProgress() {

        try {

            progressWin =
                new Window(
                    "palette",
                    "Bloomsbury QC - Progress"
                );

            progressWin.orientation = "column";
            progressWin.alignChildren = "fill";
            progressWin.spacing = 10;
            progressWin.margins = 15;

            progressText =
                progressWin.add(
                    "statictext",
                    undefined,
                    "Starting QC..."
                );

            progressBar =
                progressWin.add(
                    "progressbar",
                    undefined,
                    0,
                    100
                );

            progressBar.preferredSize =
                [420, 20];

            progressWin.show();

            try {
                progressWin.update();
            } catch (e) {}

        } catch (e) {

            progressWin = null;
            progressBar = null;
            progressText = null;
        }
    }

    function updateProgress(
        percent,
        message
    ) {

        try {

            if (!progressWin) {
                return;
            }

            progressBar.value =
                percent;

            progressText.text =
                message || "";

            try {
                progressWin.update();
            } catch (e) {}

            try {
                app.processIdleTasks();
            } catch (e) {}

        } catch (e) {}
    }

    function closeProgress() {

        try {

            if (progressWin) {
                progressWin.close();
            }

        } catch (e) {}

        progressWin = null;
        progressBar = null;
        progressText = null;
    }

    startProgress();

    updateProgress(
        5,
        "Preparing QC..."
    );

    // ============================================================
    // SAVE APPLICATION STATE
    // ============================================================

    var oldRedraw = true;

    try {
        oldRedraw =
            app.scriptPreferences.enableRedraw;

        app.scriptPreferences.enableRedraw =
            false;

    } catch (e) {}

    // ============================================================
    // PATHS
    // ============================================================

    var basePath =
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Composing_Tools";

    var paragraphFile =
        File(
            basePath +
            "/Paragraph_style_names.txt"
        );

    var qcFunctionPath =
        basePath +
        "/qc_funtion";

    var qcRulesFile =
        File(
            qcFunctionPath +
            "/QC_Rules.txt"
        );

    // Styles listed in this file (one style name per line) are never
    // reported under WORD IMPORTED STYLES.
    var wordStyleIgnoreFile =
        File(
            qcFunctionPath +
            "/Word style ignor.txt"
        );

    var wordStyleIgnoreMap = {};

    var jobOptionsPath =
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Joboption";

    // ============================================================
    // PITSTOP PDF OUTPUT PATHS
    // ============================================================

    var PDF_OUTPUT_PATHS = {

        "Academic": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "Adult": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "Kids": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "HOZ": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "HART": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "Osprey": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        }
    };

    // ============================================================
    // IMAGE SETTINGS
    // ============================================================

    var REQUIRED_IMAGE_SCALE = 100;
    var SCALE_TOLERANCE = 0.01;

    var MINIMUM_IMAGE_PPI = 300;

    // ============================================================
    // TEXT CHARACTER SKEW SETTINGS
    // ============================================================

    var TEXT_SKEW_TOLERANCE = 0.001;

    // ============================================================
    // BOOK TYPES
    // ============================================================

    var BOOK_TYPES = [
        "Academic",
        "Adult",
        "Kids",
        "HOZ",
        "HART",
        "Osprey"
    ];

    // ============================================================
    // SELECTION VARIABLES
    // ============================================================

    var selectedBookType = null;
    var selectedColorMode = null;
    var selectedPDFPath = null;

    // ============================================================
    // LOG VARIABLES (document-specific QC log + errors-only log)
    // ============================================================

    var documentBaseName = String(doc.name).replace(/\.indd$/i, "");
    documentBaseName = documentBaseName.replace(/[\\\/:*?"<>|]/g, "_");

    var logFolder;

    try {

        var documentFolder = doc.fullName.parent;
        logFolder = Folder(documentFolder.fsName + "/QC_Logs");

        // Reuse one QC_Logs folder for every INDD file in this folder.
        // Create it only when it does not already exist.
        if (!logFolder.exists) {
            if (!logFolder.create()) {
                throw new Error("Could not create QC_Logs folder: " + logFolder.fsName);
            }
        }

    } catch (e) {

        logFolder = Folder(Folder.desktop.fsName + "/QC_Logs");
        if (!logFolder.exists) {
            logFolder.create();
        }
    }


    // HTML QC log only (no separate error log).
    var htmlLogFile = File(logFolder.fsName + "/" + documentBaseName + "_QC_Log.html");

    var logBuffer = [];
    var errorLogBuffer = [];

    // Collect QC failures and script/runtime errors only for the QC summary count.
    function log(msg) {
        var line = String(msg);
        logBuffer.push(line);

        // Summary must count only actionable failures/errors.
        // Do not include empty section headings such as [OVERSET TEXT],
        // [MISSING FONTS], [MISSING GLYPHS], [MISSING IMAGES],
        // [UNWANTED IMAGES], or informational notes.
        var isSectionHeading = /^\s*\[[A-Z][A-Z0-9 _-]*\]\s*$/.test(line);
        var isInfoLine = /^\s*INFO\b/i.test(line);
        var isPassLine = /^\s*PASS\b/i.test(line);

        if (!isSectionHeading && !isInfoLine && !isPassLine &&
            /\b(ERROR|FATAL|EXCEPTION|FAIL|MISSING|OVERSET|WRONG|UNWANTED|INVALID|EXTRA|NOT FOUND|FAILED)\b/i.test(line)) {
            errorLogBuffer.push(line);
        }
    }

    // Keep successful QC sections concise: show the section heading and PASS
    // only. Failed/warning sections retain their full details for troubleshooting.
    function getConciseQCLog(sourceLines) {

        var output = [];
        var i = 0;
        var separator = "============================================================";

        while (i < sourceLines.length) {
            var line = String(sourceLines[i]);

            if (/^\[[A-Z][A-Z0-9 _-]*\]$/.test(line)) {
                var start = i;
                var end = i + 1;
                while (end < sourceLines.length && !/^\[[A-Z][A-Z0-9 _-]*\]$/.test(String(sourceLines[end]))) {
                    end++;
                }

                var block = sourceLines.slice(start, end);
                var statusLine = "";
                for (var b = 0; b < block.length; b++) {
                    if (/^(PASS|FAIL|WARNING|INFO)\s*-/i.test(String(block[b]))) {
                        statusLine = String(block[b]);
                        break;
                    }
                }

                if (/^PASS\s*-/i.test(statusLine) && line !== "[USED COLORS]") {
                    output.push(separator);
                    output.push(line);
                    output.push(separator);
                    output.push(statusLine);
                } else {
                    for (var k = 0; k < block.length; k++) output.push(block[k]);
                }
                i = end;
                continue;
            }

            output.push(line);
            i++;
        }

        // Normalize every section heading in the final saved log.
        // Format: two blank lines, separator, heading, optional QC Rule,
        // separator, then the section result. This also removes duplicate
        // separators/blank lines created by older individual log calls.
        var normalizedOutput = [];
        var n = 0;
        while (n < output.length) {
            var currentLine = String(output[n]);
            if (/^\[[A-Z][A-Z0-9 _-]*\]$/.test(currentLine)) {
                // Remove existing blanks/separators immediately before heading.
                while (normalizedOutput.length > 0) {
                    var lastLine = String(normalizedOutput[normalizedOutput.length - 1]);
                    if (lastLine === "" || lastLine === separator) {
                        normalizedOutput.pop();
                    } else {
                        break;
                    }
                }

                normalizedOutput.push("");
                normalizedOutput.push("");
                normalizedOutput.push(separator);
                normalizedOutput.push(currentLine);
                n++;

                // Keep QC Rule directly under the heading when this section uses it.
                if (n < output.length && /^QC Rule:/i.test(String(output[n]))) {
                    normalizedOutput.push(String(output[n]));
                    n++;
                }

                normalizedOutput.push(separator);

                // Remove repeated separators/blanks immediately after the heading.
                while (n < output.length) {
                    var nextLine = String(output[n]);
                    if (nextLine === "" || nextLine === separator) {
                        n++;
                    } else {
                        break;
                    }
                }
                continue;
            }

            normalizedOutput.push(output[n]);
            n++;
        }

        return normalizedOutput;
    }

    // ============================================================
    // HTML LOG BUILDER
    // ============================================================

    function escapeHtml(s) {
        return String(s)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;");
    }

    // Classify a log line so it can be colour-coded in the HTML log.
    function htmlLineClass(line) {
        var t = String(line);
        if (/^\s*PASS\b/i.test(t) || /^\s*QC PASSED\b/i.test(t)) return "pass";
        if (/^\s*WARNING\b/i.test(t)) return "warn";
        if (/^\s*INFO\b/i.test(t)) return "info";
        if (/^\s*QC FAILED\b/i.test(t) ||
            /\b(ERROR|FATAL|EXCEPTION|FAIL|MISSING|OVERSET|WRONG|UNWANTED|INVALID|EXTRA|NOT FOUND|FAILED)\b/i.test(t)) return "fail";
        return "";
    }

    function htmlPageStart(title, subtitle, overallClass, overallText) {
        var h = [];
        h.push("<!DOCTYPE html>");
        h.push("<html lang=\"en\"><head><meta charset=\"utf-8\">");
        h.push("<meta name=\"viewport\" content=\"width=device-width, initial-scale=1\">");
        h.push("<title>" + escapeHtml(title) + "</title>");
        h.push("<style>");
        h.push("body{font-family:Segoe UI,Arial,sans-serif;background:#f3f4f6;color:#1f2937;margin:0;padding:24px;line-height:1.45}");
        h.push(".wrap{max-width:1000px;margin:0 auto}");
        h.push("h1{font-size:22px;margin:0 0 4px}");
        h.push(".sub{color:#6b7280;font-size:13px;margin-bottom:16px}");
        h.push(".badge{display:inline-block;padding:4px 12px;border-radius:999px;font-weight:700;font-size:13px;color:#fff}");
        h.push(".b-pass{background:#16a34a}.b-fail{background:#dc2626}.b-warn{background:#d97706}.b-info{background:#2563eb}");
        h.push(".card{background:#fff;border:1px solid #e5e7eb;border-left:6px solid #9ca3af;border-radius:8px;margin:14px 0;padding:12px 16px}");
        h.push(".card.pass{border-left-color:#16a34a}.card.fail{border-left-color:#dc2626}.card.warn{border-left-color:#d97706}");
        h.push(".card h2{font-size:15px;margin:0 0 6px;display:flex;justify-content:space-between;align-items:center;gap:8px}");
        h.push(".rule{font-size:12px;color:#6b7280;margin-bottom:6px}");
        h.push(".ln{font-family:Consolas,Menlo,monospace;font-size:12.5px;white-space:pre-wrap;word-break:break-word;padding:1px 0}");
        h.push(".ln.pass{color:#15803d;font-weight:600}.ln.fail{color:#b91c1c}.ln.warn{color:#b45309}.ln.info{color:#1d4ed8}");
        h.push(".summary{border-left-color:#dc2626}.summary.ok{border-left-color:#16a34a}");
        h.push("@media print{body{background:#fff;padding:0}.card{break-inside:avoid}}");
        h.push("</style></head><body><div class=\"wrap\">");
        h.push("<h1>" + escapeHtml(title) + "</h1>");
        h.push("<div class=\"sub\">" + escapeHtml(subtitle) + "</div>");
        if (overallText) {
            h.push("<p><span class=\"badge b-" + overallClass + "\">" + escapeHtml(overallText) + "</span></p>");
        }
        return h;
    }

    function htmlPageEnd(h) {
        h.push("</div></body></html>");
        return h.join("\n");
    }

    // Full QC log as HTML: error summary card first, then one card per section.
    function buildHtmlQCLog(conciseLines) {

        var sepRe = /^=+$/;
        var headRe = /^\[[A-Z][A-Z0-9 _-]*\]$/;

        // Split the concise log into a preamble and sections.
        var preamble = [];
        var sections = [];
        var cur = null;

        for (var i = 0; i < conciseLines.length; i++) {
            var line = String(conciseLines[i]);
            if (headRe.test(line)) {
                cur = { title: line.replace(/^\[|\]$/g, ""), rule: "", lines: [] };
                sections.push(cur);
                continue;
            }
            if (sepRe.test(line)) continue;
            if (cur === null) {
                if (line !== "") preamble.push(line);
            } else if (/^QC Rule:/i.test(line) && cur.rule === "" && cur.lines.length === 0) {
                cur.rule = line;
            } else {
                cur.lines.push(line);
            }
        }

        var failCount = errorLogBuffer.length;
        var overallClass = failCount === 0 ? "pass" : "fail";
        var overallText = failCount === 0 ? "NO QC OR SCRIPT ERRORS" : (failCount + " ERROR LINE(S) FOUND");

        var h = htmlPageStart(
            "QC Log - " + doc.name,
            "Generated " + (new Date()).toString(),
            overallClass,
            overallText
        );

        // Error summary
        h.push("<div class=\"card summary" + (failCount === 0 ? " ok" : "") + "\"><h2>QC SUMMARY</h2>");
        if (failCount === 0) {
            h.push("<div class=\"ln pass\">No QC or script errors detected.</div>");
        } else {
            for (var e = 0; e < errorLogBuffer.length; e++) {
                h.push("<div class=\"ln fail\">" + escapeHtml(errorLogBuffer[e]) + "</div>");
            }
        }
        h.push("</div>");

        // Preamble (document, book type, colour mode ...)
        if (preamble.length > 0) {
            h.push("<div class=\"card\"><h2>QC LOG</h2>");
            for (var p = 0; p < preamble.length; p++) {
                h.push("<div class=\"ln\">" + escapeHtml(preamble[p]) + "</div>");
            }
            h.push("</div>");
        }

        // Sections
        for (var s = 0; s < sections.length; s++) {
            var sec = sections[s];
            var secClass = "";
            for (var l = 0; l < sec.lines.length; l++) {
                var c = htmlLineClass(sec.lines[l]);
                if (c === "fail") { secClass = "fail"; break; }
                if (c === "warn" && secClass !== "fail") secClass = "warn";
                if (c === "pass" && secClass === "") secClass = "pass";
            }
            var badge = secClass === "fail" ? "FAIL" : (secClass === "warn" ? "WARNING" : (secClass === "pass" ? "PASS" : ""));
            h.push("<div class=\"card " + secClass + "\"><h2><span>" + escapeHtml(sec.title) + "</span>" +
                (badge !== "" ? "<span class=\"badge b-" + secClass + "\">" + badge + "</span>" : "") + "</h2>");
            if (sec.rule !== "") {
                h.push("<div class=\"rule\">" + escapeHtml(sec.rule) + "</div>");
            }
            for (var m = 0; m < sec.lines.length; m++) {
                if (sec.lines[m] === "") continue;
                h.push("<div class=\"ln " + htmlLineClass(sec.lines[m]) + "\">" + escapeHtml(sec.lines[m]) + "</div>");
            }
            h.push("</div>");
        }

        return htmlPageEnd(h);
    }

    function flushLog() {

        // Logs are saved as HTML only (no TXT logs)
        try {
            htmlLogFile.encoding = "UTF-8";
            htmlLogFile.open("w");
            htmlLogFile.write(buildHtmlQCLog(getConciseQCLog(logBuffer)));
            htmlLogFile.close();
        } catch (e) {}

    }

    // ============================================================
    // NORMALIZE
    // ============================================================

    function normalize(str) {

        if (!str) {
            return "";
        }

        return String(str)
            .replace(/^\uFEFF/, "")
            .replace(/\u200B/g, "")
            .replace(/\u00A0/g, " ")
            .replace(/\u2013|\u2014/g, "-")
            .replace(/\s+/g, " ")
            .replace(/^\s+|\s+$/g, "");
    }

    // ============================================================
    // SELECTION DIALOG
    // ============================================================

    function showSelectionDialog() {

        var dialog =
            new Window(
                "dialog",
                "Bloomsbury QC / PDF Export (Created by Santhosh)"
            );

        dialog.orientation = "column";
        dialog.alignChildren = "fill";
        dialog.spacing = 12;
        dialog.margins = 20;

        var title =
            dialog.add(
                "statictext",
                undefined,
                "Select Book Type and PDF Color"
            );

        try {

            title.graphics.font =
                ScriptUI.newFont(
                    "dialog",
                    "BOLD",
                    14
                );

        } catch (e) {}

        var bookGroup =
            dialog.add("group");

        bookGroup.orientation = "row";

        bookGroup.add(
            "statictext",
            undefined,
            "Book Type:"
        );

        var bookDropdown =
            bookGroup.add(
                "dropdownlist",
                undefined,
                BOOK_TYPES
            );

        bookDropdown.preferredSize =
            [180, 28];

        bookDropdown.selection = 0;

        var colorGroup =
            dialog.add("group");

        colorGroup.orientation = "row";

        colorGroup.add(
            "statictext",
            undefined,
            "PDF Color Setting:"
        );

        var colorDropdown =
            colorGroup.add(
                "dropdownlist",
                undefined,
                [
                    "1 Color",
                    "4 Color"
                ]
            );

        colorDropdown.preferredSize =
            [180, 28];

        colorDropdown.selection = 0;

        var info =
            dialog.add(
                "statictext",
                undefined,
                "PDF preset and PitStop output will be selected automatically."
            );

        info.alignment = "center";

        var buttonGroup =
            dialog.add("group");

        buttonGroup.alignment =
            "center";

        var okButton =
            buttonGroup.add(
                "button",
                undefined,
                "OK"
            );

        var cancelButton =
            buttonGroup.add(
                "button",
                undefined,
                "Cancel"
            );

        okButton.preferredSize =
            [110, 35];

        cancelButton.preferredSize =
            [110, 35];

        okButton.onClick =
            function () {

                if (!bookDropdown.selection) {

                    alert(
                        "Please select a Book Type."
                    );

                    return;
                }

                if (!colorDropdown.selection) {

                    alert(
                        "Please select PDF Color."
                    );

                    return;
                }

                selectedBookType =
                    String(
                        bookDropdown.selection.text
                    );

                selectedColorMode =
                    String(
                        colorDropdown.selection.text
                    );

                if (
                    !PDF_OUTPUT_PATHS[selectedBookType] ||
                    !PDF_OUTPUT_PATHS[selectedBookType][selectedColorMode]
                ) {

                    alert(
                        "PDF output path is not defined for:\n\n" +
                        selectedBookType +
                        "\n" +
                        selectedColorMode
                    );

                    return;
                }

                selectedPDFPath =
                    PDF_OUTPUT_PATHS[
                        selectedBookType
                    ][
                        selectedColorMode
                    ];

                dialog.close(1);
            };

        cancelButton.onClick =
            function () {

                dialog.close(0);
            };

        dialog.defaultElement =
            okButton;

        dialog.cancelElement =
            cancelButton;

        var result =
            dialog.show();

        if (
            result !== 1 ||
            selectedBookType === null ||
            selectedColorMode === null
        ) {

            alert(
                "Selection cancelled."
            );

            return false;
        }

        return true;
    }

    // ============================================================
    // SELECTION
    // ============================================================

    if (!showSelectionDialog()) {

        closeProgress();

        try {

            app.scriptPreferences.enableRedraw =
                oldRedraw;

        } catch (e) {}

        return;
    }

    updateProgress(
        7,
        "Selection completed..."
    );

    // ============================================================
    // INITIAL LOG
    // ============================================================

    function initLog() {

        logBuffer = [];

        log(
            "============================================================"
        );

        log("QC LOG");

        log(
            "============================================================"
        );

        log(
            "Document: " +
            doc.name
        );

        log(
            "Book Type: " +
            selectedBookType
        );

        log(
            "Color Mode: " +
            selectedColorMode
        );

        log(
            "PDF Output Path: " +
            selectedPDFPath
        );

        log(
            "============================================================"
        );

        log("");
    }

    initLog();

    // ============================================================
    // READ TEXT FILE
    // ============================================================

    function readList(file) {

        if (!file.exists) {

            throw new Error(
                "Required file not found:\n\n" +
                file.fsName
            );
        }

        var arr = [];

        try {

            file.open("r");

            while (!file.eof) {

                var line =
                    normalize(
                        file.readln()
                    );

                if (line !== "") {
                    arr.push(line);
                }
            }

        } finally {

            try {
                file.close();
            } catch (e) {}
        }

        return arr;
    }

    // ============================================================
    // ARRAY TO MAP
    // ============================================================

    function toMap(arr) {

        var map = {};

        for (
            var i = 0;
            i < arr.length;
            i++
        ) {

            map[arr[i]] = true;
        }

        return map;
    }

    // ============================================================
    // READ QC RULES
    // ============================================================

    function readQCRules(file) {

        if (!file.exists) {

            throw new Error(
                "QC_Rules.txt not found:\n\n" +
                file.fsName
            );
        }

        var rules = {};
        var currentBook = null;

        try {

            file.open("r");

            while (!file.eof) {

                var line =
                    normalize(
                        file.readln()
                    );

                if (
                    line === "" ||
                    line.charAt(0) === "#"
                ) {
                    continue;
                }

                if (
                    line.charAt(0) === "[" &&
                    line.charAt(line.length - 1) === "]"
                ) {

                    currentBook =
                        normalize(
                            line.substring(
                                1,
                                line.length - 1
                            )
                        );

                    rules[currentBook] = {};

                    continue;
                }

                if (!currentBook) {
                    continue;
                }

                var separator =
                    line.indexOf("|");

                if (separator === -1) {
                    continue;
                }

                var functionName =
                    normalize(
                        line.substring(
                            0,
                            separator
                        )
                    );

                var behavior =
                    normalize(
                        line.substring(
                            separator + 1
                        )
                    ).toUpperCase();

                if (
                    functionName !== ""
                ) {

                    rules[currentBook][
                        functionName
                    ] = behavior;
                }
            }

        } finally {

            try {
                file.close();
            } catch (e) {}
        }

        return rules;
    }

    // ============================================================
    // GET RULE
    // ============================================================

    function getRule(
        rules,
        book,
        functionName
    ) {

        if (
            rules[book] &&
            rules[book][functionName]
        ) {

            return rules[book][functionName];
        }

        return "PASSFAIL";
    }

    // ============================================================
    // GET USED PARAGRAPH STYLES
    // ============================================================

    function getUsedParagraphStyles(doc) {

        var result = [];
        var seen = {};

        var stories =
            doc.stories
                .everyItem()
                .getElements();

        for (
            var i = 0;
            i < stories.length;
            i++
        ) {

            var paragraphs;

            try {

                paragraphs =
                    stories[i]
                        .paragraphs
                        .everyItem()
                        .getElements();

            } catch (e) {
                continue;
            }

            for (
                var j = 0;
                j < paragraphs.length;
                j++
            ) {

                try {

                    var style =
                        paragraphs[j]
                            .appliedParagraphStyle;

                    if (
                        !style ||
                        !style.isValid
                    ) {
                        continue;
                    }

                    var name =
                        normalize(style.name);

                    if (
                        name !== "" &&
                        name !== "[No paragraph style]" &&
                        name !== "[Basic Paragraph]" &&
                        !seen[name]
                    ) {

                        seen[name] = true;
                        result.push(name);
                    }

                } catch (e) {}
            }
        }

        result.sort();

        return result;
    }

    // ============================================================
    // EXTRA PARAGRAPH STYLES
    // ============================================================

    function findExtra(
        allowedMap,
        usedItems
    ) {

        var extra = [];
        var seen = {};

        for (
            var i = 0;
            i < usedItems.length;
            i++
        ) {

            var name =
                usedItems[i];

            if (
                !allowedMap[name] &&
                !seen[name]
            ) {

                seen[name] = true;
                extra.push(name);
            }
        }

        return extra;
    }

    // ============================================================
    // MICROSOFT WORD IMPORTED STYLES
    // ============================================================

    // Reads "Word style ignor.txt" (if present) into a lowercase lookup map.
    function loadWordStyleIgnoreList() {

        var map = {};

        try {

            if (!wordStyleIgnoreFile.exists) {
                return map;
            }

            wordStyleIgnoreFile.encoding = "UTF-8";
            wordStyleIgnoreFile.open("r");

            while (!wordStyleIgnoreFile.eof) {

                var line =
                    String(wordStyleIgnoreFile.readln())
                        .replace(/^\uFEFF/, "")
                        .replace(/\u200B/g, "")
                        .replace(/\u00A0/g, " ")
                        .replace(/\s+/g, " ")
                        .replace(/^\s+|\s+$/g, "");

                if (line !== "") {
                    map[line.toLowerCase()] = true;
                }
            }

        } catch (e) {

        } finally {

            try {
                wordStyleIgnoreFile.close();
            } catch (e2) {}
        }

        return map;
    }

    function getWordImportedStyles(doc) {

        var result = [];
        var seen = {};

        function cleanStyleName(name) {

            if (!name) {
                return "";
            }

            return String(name)
                .replace(/^\uFEFF/, "")
                .replace(/\u200B/g, "")
                .replace(/\u00A0/g, " ")
                .replace(/\s+/g, " ")
                .replace(/^\s+|\s+$/g, "");
        }

        function addResult(
            type,
            name,
            reason
        ) {

            name =
                cleanStyleName(name);

            if (
                name === "" ||
                name === "[None]" ||
                name === "[No paragraph style]" ||
                name === "[Basic Paragraph]"
            ) {
                return;
            }

            // Style listed in "Word style ignor.txt" - do not report.
            if (wordStyleIgnoreMap[name.toLowerCase()]) {
                return;
            }

            var key =
                type.toUpperCase() +
                "|" +
                name.toLowerCase();

            if (seen[key]) {
                return;
            }

            seen[key] = true;

            result.push({

                type:
                    type,

                name:
                    name,

                reason:
                    reason ||
                    "Possible Microsoft Word imported style"

            });
        }

        function isWordParagraphStyle(name) {

            var n =
                cleanStyleName(name)
                    .toLowerCase();

            if (n === "") {
                return false;
            }

            var exact = {

                "normal": true,
                "normal 0": true,
                "normal1": true,

                "title": true,
                "subtitle": true,

                "heading 1": true,
                "heading 2": true,
                "heading 3": true,
                "heading 4": true,
                "heading 5": true,
                "heading 6": true,
                "heading 7": true,
                "heading 8": true,
                "heading 9": true,

                "body text": true,
                "body text 1": true,
                "body text 2": true,
                "body text 3": true,

                "list paragraph": true,

                "quote": true,
                "intense quote": true,

                "no spacing": true,

                "caption": true,

                "footnote text": true,
                "endnote text": true,

                "header": true,
                "footer": true,

                "bibliography": true,

                "toc 1": true,
                "toc 2": true,
                "toc 3": true,
                "toc 4": true,
                "toc 5": true,
                "toc 6": true,

                "index 1": true,
                "index 2": true,
                "index 3": true
            };

            if (exact[n]) {
                return true;
            }

            if (
                /^heading\s+[1-9]\d*$/i.test(n)
            ) {
                return true;
            }

            if (
                /^toc\s+[1-9]\d*$/i.test(n)
            ) {
                return true;
            }

            if (
                /^index\s+[1-9]\d*$/i.test(n)
            ) {
                return true;
            }

            if (
                /^body\s+text(\s+[1-9]\d*)?$/i.test(n)
            ) {
                return true;
            }

            return false;
        }

        function isWordCharacterStyle(name) {

            var n =
                cleanStyleName(name)
                    .toLowerCase();

            if (n === "") {
                return false;
            }

            var exact = {

                "default paragraph font": true,

                "emphasis": true,
                "strong": true,

                "intense emphasis": true,
                "subtle emphasis": true,

                "intense reference": true,
                "subtle reference": true,

                "hyperlink": true,
                "followedhyperlink": true,
                "followed hyperlink": true,

                "footnote reference": true,
                "endnote reference": true,

                "annotation reference": true,

                "book title": true
            };

            if (exact[n]) {
                return true;
            }

            if (
                n.indexOf("hyperlink") !== -1
            ) {
                return true;
            }

            if (
                n.indexOf("followedhyperlink") !== -1
            ) {
                return true;
            }

            if (
                /^emphasis(\s+\d+)?$/i.test(n)
            ) {
                return true;
            }

            if (
                /^strong(\s+\d+)?$/i.test(n)
            ) {
                return true;
            }

            if (
                /^intense\s+emphasis(\s+\d+)?$/i.test(n)
            ) {
                return true;
            }

            if (
                /^subtle\s+emphasis(\s+\d+)?$/i.test(n)
            ) {
                return true;
            }

            if (
                /^default\s+paragraph\s+font(\s+\d+)?$/i.test(n)
            ) {
                return true;
            }

            if (
                /^character\s+\d+$/i.test(n)
            ) {
                return true;
            }

            if (
                /^char\s+\d+$/i.test(n)
            ) {
                return true;
            }

            // InDesign may rename imported Word character styles with numbered suffixes.
            if (
                /^(character\s+style|char\s+style)\s+\d+$/i.test(n) ||
                /^(word\s+)?(character|char)\s+\d+$/i.test(n)
            ) {
                return true;
            }

            return false;
        }

        try {

            var paragraphStyles =
                doc.paragraphStyles
                    .everyItem()
                    .getElements();

            for (
                var p = 0;
                p < paragraphStyles.length;
                p++
            ) {

                try {

                    var paragraphStyle =
                        paragraphStyles[p];

                    if (
                        !paragraphStyle ||
                        !paragraphStyle.isValid
                    ) {
                        continue;
                    }

                    var paragraphName =
                        cleanStyleName(
                            paragraphStyle.name
                        );

                    if (
                        paragraphName === "" ||
                        paragraphName === "[No paragraph style]" ||
                        paragraphName === "[Basic Paragraph]"
                    ) {
                        continue;
                    }

                    if (
                        isWordParagraphStyle(
                            paragraphName
                        )
                    ) {

                        addResult(
                            "Paragraph Style",
                            paragraphName,
                            "Microsoft Word paragraph style name/pattern"
                        );
                    }

                } catch (e) {

                    log(
                        "WORD PARAGRAPH STYLE CHECK ERROR: " +
                        e.toString()
                    );
                }
            }

        } catch (e) {

            log(
                "WORD PARAGRAPH STYLE COLLECTION ERROR: " +
                e.toString()
            );
        }

        try {

            var characterStyles =
                doc.characterStyles
                    .everyItem()
                    .getElements();

            for (
                var c = 0;
                c < characterStyles.length;
                c++
            ) {

                try {

                    var characterStyle =
                        characterStyles[c];

                    if (
                        !characterStyle ||
                        !characterStyle.isValid
                    ) {
                        continue;
                    }

                    var characterName =
                        cleanStyleName(
                            characterStyle.name
                        );

                    if (
                        characterName === "" ||
                        characterName === "[None]"
                    ) {
                        continue;
                    }

                    if (
                        isWordCharacterStyle(
                            characterName
                        )
                    ) {

                        addResult(
                            "Character Style",
                            characterName,
                            "Microsoft Word character style name/pattern"
                        );
                    }

                } catch (e) {

                    log(
                        "WORD CHARACTER STYLE CHECK ERROR: " +
                        e.toString()
                    );
                }
            }

        } catch (e) {

            log(
                "WORD CHARACTER STYLE COLLECTION ERROR: " +
                e.toString()
            );
        }

        try {

            var stories =
                doc.stories
                    .everyItem()
                    .getElements();

            for (
                var s = 0;
                s < stories.length;
                s++
            ) {

                try {

                    var ranges =
                        stories[s]
                            .textStyleRanges
                            .everyItem()
                            .getElements();

                    for (
                        var r = 0;
                        r < ranges.length;
                        r++
                    ) {

                        try {

                            var range =
                                ranges[r];

                            if (
                                !range ||
                                !range.isValid
                            ) {
                                continue;
                            }

                            var appliedCharacterStyle =
                                null;

                            try {

                                appliedCharacterStyle =
                                    range.appliedCharacterStyle;

                            } catch (e) {

                                appliedCharacterStyle =
                                    null;
                            }

                            if (
                                !appliedCharacterStyle ||
                                !appliedCharacterStyle.isValid
                            ) {
                                continue;
                            }

                            var appliedName =
                                cleanStyleName(
                                    appliedCharacterStyle.name
                                );

                            if (
                                appliedName === "" ||
                                appliedName === "[None]"
                            ) {
                                continue;
                            }

                            if (
                                isWordCharacterStyle(
                                    appliedName
                                )
                            ) {

                                addResult(
                                    "Character Style",
                                    appliedName,
                                    "Microsoft Word character style actually applied to text"
                                );
                            }

                        } catch (e) {

                            log(
                                "WORD APPLIED CHARACTER STYLE ERROR: " +
                                e.toString()
                            );
                        }
                    }

                } catch (e) {

                    log(
                        "WORD CHARACTER STYLE STORY ERROR: " +
                        e.toString()
                    );
                }
            }

        } catch (e) {

            log(
                "WORD CHARACTER STYLE USAGE COLLECTION ERROR: " +
                e.toString()
            );
        }

        result.sort(
            function(a, b) {

                var aText =
                    a.type +
                    "|" +
                    a.name;

                var bText =
                    b.type +
                    "|" +
                    b.name;

                return aText
                    .toLowerCase()
                    .localeCompare(
                        bText.toLowerCase()
                    );
            }
        );

        return result;
    }

    // ============================================================
    // PASTEBOARD ITEMS (IGNORE SLUG AREA)
    // ============================================================

    function getPasteboardItems(doc) {

        var result = [];
        var allItems = [];
        var pages = [];
        var prefs = null;
        var seenItems = {};

        // Collect document page items first. Some InDesign versions do not
        // expose every pasteboard object reliably through doc.allPageItems,
        // so also collect items from each spread below.
        try {
            var documentItems = doc.allPageItems.everyItem().getElements();
            for (var di = 0; di < documentItems.length; di++) {
                try {
                    var documentItem = documentItems[di];
                    var documentKey = String(documentItem.id);
                    if (!seenItems[documentKey]) {
                        seenItems[documentKey] = true;
                        allItems.push(documentItem);
                    }
                } catch (e) {
                    allItems.push(documentItems[di]);
                }
            }
        } catch (e) {}

        // Spread-level pageItems includes objects placed on the pasteboard.
        try {
            var spreads = doc.spreads.everyItem().getElements();
            for (var si = 0; si < spreads.length; si++) {
                try {
                    var spreadItems = spreads[si].pageItems.everyItem().getElements();
                    for (var sj = 0; sj < spreadItems.length; sj++) {
                        try {
                            var spreadItem = spreadItems[sj];
                            var spreadKey = String(spreadItem.id);
                            if (!seenItems[spreadKey]) {
                                seenItems[spreadKey] = true;
                                allItems.push(spreadItem);
                            }
                        } catch (e) {
                            allItems.push(spreadItems[sj]);
                        }
                    }
                } catch (e) {}
            }
        } catch (e) {}

        try {
            pages = doc.pages.everyItem().getElements();
        } catch (e) {
            pages = [];
        }

        try {
            prefs = doc.documentPreferences;
        } catch (e) {
            prefs = null;
        }

        function safeOffset(propertyName) {
            try {
                var value = Number(prefs[propertyName]);
                if (!isNaN(value) && value > 0) return value;
            } catch (e) {}
            return 0;
        }

        // InDesign slug offsets are used as an exclusion zone around pages.
        var slugTop = safeOffset("slugTopOffset");
        var slugBottom = safeOffset("slugBottomOffset");
        var slugSide = safeOffset("slugInsideOrOutsideOffset");

        function getBounds(item) {
            try {
                var b = item.geometricBounds;
                if (b && b.length >= 4) {
                    return [
                        Number(b[0]), Number(b[1]),
                        Number(b[2]), Number(b[3])
                    ];
                }
            } catch (e) {}
            return null;
        }

        function isInsideSlugArea(bounds) {
            if (!bounds) return false;

            var top = bounds[0], left = bounds[1];
            var bottom = bounds[2], right = bounds[3];

            for (var p = 0; p < pages.length; p++) {
                try {
                    var pb = pages[p].bounds;
                    var pageTop = Number(pb[0]);
                    var pageLeft = Number(pb[1]);
                    var pageBottom = Number(pb[2]);
                    var pageRight = Number(pb[3]);

                    // Slug above or below the page.
                    if (slugTop > 0 &&
                        top >= pageTop - slugTop && bottom <= pageTop) {
                        return true;
                    }
                    if (slugBottom > 0 &&
                        top >= pageBottom && bottom <= pageBottom + slugBottom) {
                        return true;
                    }

                    // Slug on either side of a page. Only treat it as slug
                    // when the object is wholly in the configured side zone.
                    if (slugSide > 0 &&
                        left >= pageRight && right <= pageRight + slugSide &&
                        bottom > pageTop && top < pageBottom) {
                        return true;
                    }
                    if (slugSide > 0 &&
                        right <= pageLeft && left >= pageLeft - slugSide &&
                        bottom > pageTop && top < pageBottom) {
                        return true;
                    }
                } catch (e) {}
            }

            return false;
        }

        function getItemName(item, index) {
            try {
                if (item.name && String(item.name) !== "") return String(item.name);
            } catch (e) {}
            try {
                return String(item.constructor.name) + " #" + (index + 1);
            } catch (e) {}
            return "Page item #" + (index + 1);
        }

        for (var i = 0; i < allItems.length; i++) {
            try {
                var item = allItems[i];
                if (!item || !item.isValid) continue;

                // Ignore items attached to a page. Pasteboard items collected
                // from the spread-level collection normally have no parentPage.
                var page = null;
                try { page = item.parentPage; } catch (e) { page = null; }
                if (page !== null && page !== undefined) {
                    try {
                        if (page.isValid) continue;
                    } catch (e) {
                        continue;
                    }
                }

                var bounds = getBounds(item);
                if (!bounds) continue;

                // Ignore objects in the configured slug area.
                if (isInsideSlugArea(bounds)) continue;

                var typeName = "Page Item";
                try { typeName = String(item.constructor.name); } catch (e) {}

                result.push({
                    name: getItemName(item, i),
                    type: typeName,
                    bounds: bounds
                });
            } catch (e) {}
        }

        return result;
    }

    // ============================================================
    // OVERSSET TEXT
    // ============================================================

    function getOversetText(doc) {

        var result = [];
        var seen = {};

        var textFrames;

        try {

            textFrames =
                doc.textFrames
                    .everyItem()
                    .getElements();

        } catch (e) {
            textFrames = [];
        }

        for (
            var i = 0;
            i < textFrames.length;
            i++
        ) {

            try {

                var frame =
                    textFrames[i];

                if (
                    !frame ||
                    !frame.isValid ||
                    !frame.overflows
                ) {
                    continue;
                }

                var pageName = "Unknown";

                try {

                    if (
                        frame.parentPage &&
                        frame.parentPage.isValid
                    ) {

                        pageName =
                            String(
                                frame.parentPage.name
                            );
                    }

                } catch (e) {}

                var key =
                    frame.id +
                    "|" +
                    pageName;

                if (seen[key]) {
                    continue;
                }

                seen[key] = true;

                result.push({
                    page: pageName,
                    name:
                        "Text Frame " +
                        frame.id
                });

            } catch (e) {

                log(
                    "OVERSET TEXT CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // MISSING FONTS
    // ============================================================

    function getMissingFonts(doc) {

        var result = [];
        var seen = {};

        var fonts;

        try {

            fonts =
                doc.fonts
                    .everyItem()
                    .getElements();

        } catch (e) {
            fonts = [];
        }

        for (
            var i = 0;
            i < fonts.length;
            i++
        ) {

            try {

                var font =
                    fonts[i];

                if (
                    !font ||
                    !font.isValid
                ) {
                    continue;
                }

                var missing = false;

                try {

                    if (
                        font.status ===
                        FontStatus.MISSING
                    ) {
                        missing = true;
                    }

                } catch (e) {

                    try {

                        if (
                            String(font.status)
                                .toLowerCase()
                                .indexOf("missing") !== -1
                        ) {
                            missing = true;
                        }

                    } catch (e2) {}
                }

                if (!missing) {
                    continue;
                }

                var family = "Unknown";

                try {
                    family =
                        String(font.fontFamily);
                } catch (e) {

                    try {
                        family =
                            String(font.name);
                    } catch (e2) {}
                }

                if (!seen[family]) {

                    seen[family] = true;

                    result.push({
                        family: family,
                        name: family
                    });
                }

            } catch (e) {

                log(
                    "MISSING FONT CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // FONT TYPE
    // ============================================================

    function getFontType(font) {

        try {

            var value =
                Number(font.fontType);

            switch (value) {

                case 1718898502:
                    return "OpenType CFF";

                case 1718898505:
                    return "OpenType CID";

                case 1718898516:
                    return "OpenType TT";

                case 1718899796:
                    return "TrueType";

                case 1718899761:
                    return "Type 1";

                case 1718895433:
                    return "CID";

                case 1718894932:
                    return "ATC";

                case 1718895209:
                    return "Bitmap";

                case 1718898499:
                    return "OCF";
            }

        } catch (e) {}

        try {

            var typeText =
                String(font.fontType);

            if (
                typeText
                    .toLowerCase()
                    .indexOf("opentype") !== -1
            ) {
                return "OpenType";
            }

            return typeText;

        } catch (e) {

            return "Unknown";
        }
    }

    // ============================================================
    // USED FONT
    // ============================================================

    function getUsedFonts(doc) {

        var result = [];
        var seen = {};

        var fonts;

        try {

            fonts =
                doc.fonts
                    .everyItem()
                    .getElements();

        } catch (e) {
            fonts = [];
        }

        for (
            var i = 0;
            i < fonts.length;
            i++
        ) {

            try {

                var font =
                    fonts[i];

                if (
                    !font ||
                    !font.isValid
                ) {
                    continue;
                }

                try {

                    if (
                        font.status ===
                        FontStatus.MISSING
                    ) {
                        continue;
                    }

                } catch (e) {}

                var fontType =
                    getFontType(font);

                var typeLower =
                    String(fontType)
                        .toLowerCase();

                if (
                    typeLower.indexOf(
                        "opentype"
                    ) !== -1
                ) {
                    continue;
                }

                var family = "Unknown";

                try {
                    family =
                        String(font.fontFamily);
                } catch (e) {

                    try {
                        family =
                            String(font.name);
                    } catch (e2) {}
                }

                var key =
                    family +
                    "|" +
                    fontType;

                if (!seen[key]) {

                    seen[key] = true;

                    result.push({
                        family: family,
                        type: fontType,
                        name:
                            family +
                            " | " +
                            fontType
                    });
                }

            } catch (e) {

                log(
                    "USED FONT CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // MISSING GLYPHS
    // ============================================================

    function getGlyphPage(item) {

        try {

            var frames =
                item.parentTextFrames;

            if (
                frames &&
                frames.length
            ) {

                for (
                    var i = 0;
                    i < frames.length;
                    i++
                ) {

                    try {

                        if (
                            frames[i].parentPage &&
                            frames[i].parentPage.isValid
                        ) {

                            return String(
                                frames[i].parentPage.name
                            );
                        }

                    } catch (e) {}
                }
            }

        } catch (e) {}

        return "Unknown";
    }

    function getMissingGlyphs(doc) {

        var result = [];
        var seen = {};

        var fonts;

        try {

            fonts =
                doc.fonts
                    .everyItem()
                    .getElements();

        } catch (e) {
            fonts = [];
        }

        for (
            var f = 0;
            f < fonts.length;
            f++
        ) {

            try {

                var font =
                    fonts[f];

                if (
                    !font ||
                    !font.isValid
                ) {
                    continue;
                }

                app.findGlyphPreferences =
                    NothingEnum.nothing;

                app.findGlyphPreferences.glyphID =
                    0;

                try {
                    app.findGlyphPreferences.appliedFont =
                        font;
                } catch (e) {}

                var found = [];

                try {
                    found = doc.findGlyph();
                } catch (e) {
                    found = [];
                }

                for (
                    var i = 0;
                    i < found.length;
                    i++
                ) {

                    try {

                        var item =
                            found[i];

                        if (
                            !item ||
                            !item.isValid
                        ) {
                            continue;
                        }

                        var storyID = "UNKNOWN";
                        var index = "UNKNOWN";

                        try {
                            storyID =
                                item.parentStory.id;
                        } catch (e) {}

                        try {
                            index =
                                item.index;
                        } catch (e) {}

                        var key =
                            storyID +
                            "|" +
                            index;

                        if (seen[key]) {
                            continue;
                        }

                        seen[key] = true;

                        result.push({
                            page:
                                getGlyphPage(item)
                        });

                    } catch (e) {}
                }

            } catch (e) {}
        }

        try {
            app.findGlyphPreferences =
                NothingEnum.nothing;
        } catch (e) {}

        return result;
    }

    // ============================================================
    // MISSING IMAGES
    // ============================================================

    function getMissingImages(doc) {

        var result = [];
        var seen = {};

        var links;

        try {

            links =
                doc.links
                    .everyItem()
                    .getElements();

        } catch (e) {
            links = [];
        }

        for (
            var i = 0;
            i < links.length;
            i++
        ) {

            try {

                var link =
                    links[i];

                if (
                    link.status ===
                    LinkStatus.LINK_MISSING
                ) {

                    var key =
                        link.name +
                        "|" +
                        link.index;

                    if (!seen[key]) {

                        seen[key] = true;

                        result.push({
                            name: link.name
                        });
                    }
                }

            } catch (e) {}
        }

        return result;
    }

    // ============================================================
    // MODIFIED / OUT-OF-DATE LINKS
    // ============================================================

    function getModifiedLinks(doc) {

        var result = [];
        var seen = {};

        var links;

        try {

            links =
                doc.links
                    .everyItem()
                    .getElements();

        } catch (e) {
            links = [];
        }

        for (
            var i = 0;
            i < links.length;
            i++
        ) {

            try {

                var link =
                    links[i];

                var modified = false;

                try {

                    if (
                        link.status ===
                        LinkStatus.LINK_OUT_OF_DATE
                    ) {
                        modified = true;
                    }

                } catch (e) {}

                if (!modified) {

                    try {

                        var statusText =
                            String(
                                link.status
                            ).toLowerCase();

                        if (
                            statusText.indexOf(
                                "out_of_date"
                            ) !== -1 ||
                            statusText.indexOf(
                                "out of date"
                            ) !== -1 ||
                            statusText.indexOf(
                                "modified"
                            ) !== -1
                        ) {
                            modified = true;
                        }

                    } catch (e) {}
                }

                if (!modified) {
                    continue;
                }

                var key =
                    link.name +
                    "|" +
                    link.index;

                if (!seen[key]) {

                    seen[key] = true;

                    result.push({
                        name: link.name
                    });
                }

            } catch (e) {

                log(
                    "MODIFIED LINK CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // IMAGE FOLDER / UNWANTED IMAGE HELPERS
    // ============================================================

    function isImageFile(file) {

        if (!file || !file.exists) {
            return false;
        }

        try {

            var name =
                String(file.name).toLowerCase();

            return (
                /\.jpg$/i.test(name) ||
                /\.jpeg$/i.test(name) ||
                /\.jpe$/i.test(name) ||
                /\.png$/i.test(name) ||
                /\.tif$/i.test(name) ||
                /\.tiff$/i.test(name) ||
                /\.psd$/i.test(name) ||
                /\.psb$/i.test(name) ||
                /\.eps$/i.test(name) ||
                /\.ai$/i.test(name) ||
                /\.bmp$/i.test(name) ||
                /\.gif$/i.test(name) ||
                /\.jp2$/i.test(name) ||
                /\.j2k$/i.test(name) ||
                /\.webp$/i.test(name)
            );

        } catch (e) {

            return false;
        }
    }

    // ============================================================
    // NORMALIZE FILE PATH
    // ============================================================

    function normalizeFilePath(path) {

        if (!path) {
            return "";
        }

        return String(path)
            .replace(/\\/g, "/")
            .toLowerCase();
    }

    // ============================================================
    // GET LINK FILE PATH
    // ============================================================

    function getLinkFilePath(link) {

        try {

            if (
                link &&
                link.isValid &&
                link.status !== LinkStatus.LINK_MISSING
            ) {

                var filePath =
                    link.filePath;

                if (filePath) {
                    return normalizeFilePath(
                        filePath
                    );
                }
            }

        } catch (e) {}

        return "";
    }

    // ============================================================
    // GET IMAGE FOLDERS
    // ============================================================

    function getImageFolders(doc) {

        var folders = [];
        var folderMap = {};

        var linkedFiles = [];
        var linkedFileMap = {};

        var embeddedCount = 0;

        var links;

        try {

            links =
                doc.links
                    .everyItem()
                    .getElements();

        } catch (e) {

            links = [];
        }

        for (
            var i = 0;
            i < links.length;
            i++
        ) {

            try {

                var link =
                    links[i];

                if (
                    !link ||
                    !link.isValid
                ) {
                    continue;
                }

                try {

                    if (
                        link.status ===
                        LinkStatus.LINK_MISSING
                    ) {
                        continue;
                    }

                } catch (e) {}

                var filePath =
                    getLinkFilePath(link);

                if (filePath !== "") {

                    var file =
                        File(filePath);

                    if (!file.exists) {
                        continue;
                    }

                    if (
                        !isImageFile(file)
                    ) {
                        continue;
                    }

                    var normalizedFile =
                        normalizeFilePath(
                            file.fsName
                        );

                    if (
                        !linkedFileMap[
                            normalizedFile
                        ]
                    ) {

                        linkedFileMap[
                            normalizedFile
                        ] = true;

                        linkedFiles.push(
                            normalizedFile
                        );
                    }

                    var parentFolder =
                        file.parent;

                    if (
                        parentFolder &&
                        parentFolder.exists
                    ) {

                        var folderPath =
                            normalizeFilePath(
                                parentFolder.fsName
                            );

                        if (
                            !folderMap[folderPath]
                        ) {

                            folderMap[folderPath] =
                                true;

                            folders.push(
                                folderPath
                            );
                        }
                    }

                } else {

                    try {

                        if (
                            link.parent &&
                            link.parent.isValid
                        ) {

                            embeddedCount++;
                        }

                    } catch (e) {}
                }

            } catch (e) {

                log(
                    "IMAGE FOLDER CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        folders.sort();
        linkedFiles.sort();

        return {

            folders: folders,

            linkedFiles: linkedFiles,

            embeddedCount:
                embeddedCount
        };
    }

    // ============================================================
    // IMAGE FOLDER QC
    // ============================================================

    function getImageFolderQC(doc) {

        var data =
            getImageFolders(doc);

        var pass = true;

        var reason = "";

        if (
            data.folders.length === 0 &&
            data.embeddedCount === 0
        ) {

            return {

                pass: true,

                folders: [],

                linkedFiles: [],

                embeddedCount: 0,

                reason:
                    "No linked images found."
            };
        }

        if (
            data.embeddedCount > 0
        ) {

            pass = false;

            reason =
                data.embeddedCount +
                " embedded image(s) found. Images must be linked from a common folder.";
        }

        if (
            data.folders.length > 1
        ) {

            pass = false;

            reason =
                "Images are linked from multiple folders.";

        }

        return {

            pass: pass,

            folders:
                data.folders,

            linkedFiles:
                data.linkedFiles,

            embeddedCount:
                data.embeddedCount,

            reason:
                reason
        };
    }

    // ============================================================
    // UNWANTED IMAGES
    // ============================================================

    function getUnwantedImages(
        imageFolderQC
    ) {

        var result = [];

        if (
            !imageFolderQC ||
            imageFolderQC.folders.length !== 1
        ) {

            return result;
        }

        var folderPath =
            imageFolderQC.folders[0];

        var folder =
            Folder(folderPath);

        if (
            !folder.exists
        ) {

            return result;
        }

        var usedImageMap = {};

        for (
            var i = 0;
            i < imageFolderQC.linkedFiles.length;
            i++
        ) {

            var usedPath =
                normalizeFilePath(
                    imageFolderQC.linkedFiles[i]
                );

            usedImageMap[
                usedPath
            ] = true;
        }

        var files;

        try {

            files =
                folder.getFiles();

        } catch (e) {

            log(
                "UNWANTED IMAGE CHECK ERROR: " +
                e.toString()
            );

            return result;
        }

        for (
            var f = 0;
            f < files.length;
            f++
        ) {

            try {

                var file =
                    files[f];

                if (
                    !(file instanceof File)
                ) {
                    continue;
                }

                if (
                    !file.exists
                ) {
                    continue;
                }

                if (
                    !isImageFile(file)
                ) {
                    continue;
                }

                var filePath =
                    normalizeFilePath(
                        file.fsName
                    );

                if (
                    !usedImageMap[filePath]
                ) {

                    result.push({

                        name:
                            String(file.name),

                        path:
                            String(file.fsName),

                        folder:
                            String(folder.fsName)
                    });
                }

            } catch (e) {

                log(
                    "UNWANTED IMAGE FILE CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        result.sort(
            function(a, b) {

                return a.path
                    .toLowerCase()
                    .localeCompare(
                        b.path.toLowerCase()
                    );
            }
        );

        return result;
    }

    // ============================================================
    // GRAPHIC PAGE
    // ============================================================

    function getGraphicPage(graphic) {

        try {

            if (
                graphic.parentPage &&
                graphic.parentPage.isValid
            ) {

                return String(
                    graphic.parentPage.name
                );
            }

        } catch (e) {}

        try {

            var parent =
                graphic.parent;

            if (
                parent &&
                parent.parentPage &&
                parent.parentPage.isValid
            ) {

                return String(
                    parent.parentPage.name
                );
            }

        } catch (e) {}

        return "Unknown";
    }

    // ============================================================
    // GRAPHIC NAME
    // ============================================================

    function getGraphicName(graphic) {

        try {

            if (graphic.itemLink) {

                return String(
                    graphic.itemLink.name
                );
            }

        } catch (e) {}

        return "Embedded / Unlinked Image";
    }

    // ============================================================
    // IMAGE SCALING
    // ============================================================

    function getWrongImageScaling(doc) {

        var result = [];

        var graphics;

        try {
            graphics = doc.allGraphics;
        } catch (e) {
            graphics = [];
        }

        for (
            var i = 0;
            i < graphics.length;
            i++
        ) {

            try {

                var graphic =
                    graphics[i];

                if (
                    !graphic ||
                    !graphic.isValid
                ) {
                    continue;
                }

                var hScale =
                    Number(
                        graphic.absoluteHorizontalScale
                    );

                var vScale =
                    Number(
                        graphic.absoluteVerticalScale
                    );

                if (
                    isNaN(hScale) ||
                    isNaN(vScale)
                ) {

                    result.push({
                        page:
                            getGraphicPage(graphic),
                        name:
                            getGraphicName(graphic),
                        horizontal:
                            hScale,
                        vertical:
                            vScale,
                        reason:
                            "Unable to determine graphic scale"
                    });

                    continue;
                }

                if (
                    Math.abs(
                        hScale -
                        REQUIRED_IMAGE_SCALE
                    ) > SCALE_TOLERANCE ||
                    Math.abs(
                        vScale -
                        REQUIRED_IMAGE_SCALE
                    ) > SCALE_TOLERANCE
                ) {

                    result.push({
                        page:
                            getGraphicPage(graphic),
                        name:
                            getGraphicName(graphic),
                        horizontal:
                            hScale,
                        vertical:
                            vScale,
                        reason:
                            "Graphic is not 100% / 100%"
                    });
                }

            } catch (e) {}
        }

        return result;
    }

    // ============================================================
    // IMAGE PPI
    // ============================================================

    // PPI is checked only for these file formats (true = check, false = pass).
    var PPI_CHECK_BY_FORMAT = {
        "ai": false,
        "eps": false,
        "tif": true,
        "tiff": true,
        "jpg": true,
        "jpeg": true,
        "png": true,
        "pdf": false
    };

    function getGraphicExtension(graphic) {

        var name = "";

        try {
            if (graphic.itemLink) {
                name = String(graphic.itemLink.name);
            }
        } catch (e) {}

        var m = /\.([A-Za-z0-9]+)\s*$/.exec(name);

        return m ? m[1].toLowerCase() : "";
    }

    function shouldCheckPPI(graphic) {

        var ext = getGraphicExtension(graphic);

        if (PPI_CHECK_BY_FORMAT.hasOwnProperty(ext)) {
            return PPI_CHECK_BY_FORMAT[ext];
        }

        // Formats not in the table keep the normal PPI check.
        return true;
    }

    function getWrongImagePPI(doc) {

        var result = [];

        var graphics;

        try {
            graphics = doc.allGraphics;
        } catch (e) {
            graphics = [];
        }

        for (
            var i = 0;
            i < graphics.length;
            i++
        ) {

            try {

                var graphic =
                    graphics[i];

                if (
                    !graphic ||
                    !graphic.isValid
                ) {
                    continue;
                }

                // AI / EPS / PDF: no PPI check - always pass.
                if (!shouldCheckPPI(graphic)) {
                    continue;
                }

                var effectivePPIH = null;
                var effectivePPIV = null;
                var actualPPIH = null;
                var actualPPIV = null;

                try {

                    var effective =
                        graphic.effectivePpi;

                    if (
                        effective &&
                        effective.length >= 2
                    ) {

                        effectivePPIH =
                            Number(effective[0]);

                        effectivePPIV =
                            Number(effective[1]);
                    }

                } catch (e) {}

                try {

                    var actual =
                        graphic.actualPpi;

                    if (
                        actual &&
                        actual.length >= 2
                    ) {

                        actualPPIH =
                            Number(actual[0]);

                        actualPPIV =
                            Number(actual[1]);
                    }

                } catch (e) {}

                var wrong = false;
                var reason = "";

                if (
                    effectivePPIH === null ||
                    effectivePPIV === null ||
                    isNaN(effectivePPIH) ||
                    isNaN(effectivePPIV)
                ) {

                    wrong = true;

                    reason =
                        "Unable to determine effective PPI";

                } else if (
                    effectivePPIH < MINIMUM_IMAGE_PPI ||
                    effectivePPIV < MINIMUM_IMAGE_PPI
                ) {

                    wrong = true;

                    reason =
                        "Effective PPI is below " +
                        MINIMUM_IMAGE_PPI +
                        " PPI";
                }

                if (wrong) {

                    result.push({

                        page:
                            getGraphicPage(graphic),

                        name:
                            getGraphicName(graphic),

                        effectivePPIH:
                            effectivePPIH,

                        effectivePPIV:
                            effectivePPIV,

                        actualPPIH:
                            actualPPIH,

                        actualPPIV:
                            actualPPIV,

                        reason:
                            reason
                    });
                }

            } catch (e) {}
        }

        return result;
    }

    // ============================================================
    // USED COLORS
    // ============================================================

    function getUsedColors(doc) {

        var result = [];
        var seen = {};

        function addColor(color) {

            try {

                if (
                    !color ||
                    !color.isValid
                ) {
                    return;
                }

                var name =
                    normalize(color.name);

                if (
                    name === "" ||
                    name === "[None]" ||
                    name === "None"
                ) {
                    return;
                }

                if (!seen[name]) {

                    seen[name] = true;
                    result.push(name);
                }

            } catch (e) {}
        }

        function addPropertyColor(
            object,
            propertyName
        ) {

            try {

                var value =
                    object[propertyName];

                if (
                    value !== undefined
                ) {
                    addColor(value);
                }

            } catch (e) {}
        }

        var pageItems = [];

        try {

            pageItems =
                doc.allPageItems;

        } catch (e) {}

        for (
            var i = 0;
            i < pageItems.length;
            i++
        ) {

            var item =
                pageItems[i];

            addPropertyColor(item, "fillColor");
            addPropertyColor(item, "strokeColor");
            addPropertyColor(item, "topEdgeStrokeColor");
            addPropertyColor(item, "bottomEdgeStrokeColor");
            addPropertyColor(item, "leftEdgeStrokeColor");
            addPropertyColor(item, "rightEdgeStrokeColor");
            addPropertyColor(item, "diagonalLineStrokeColor");
        }

        var stories = [];

        try {

            stories =
                doc.stories
                    .everyItem()
                    .getElements();

        } catch (e) {}

        for (
            var s = 0;
            s < stories.length;
            s++
        ) {

            try {

                var ranges =
                    stories[s]
                        .textStyleRanges
                        .everyItem()
                        .getElements();

                for (
                    var r = 0;
                    r < ranges.length;
                    r++
                ) {

                    addPropertyColor(
                        ranges[r],
                        "fillColor"
                    );

                    addPropertyColor(
                        ranges[r],
                        "strokeColor"
                    );
                }

            } catch (e) {}

            try {

                var tables =
                    stories[s]
                        .tables
                        .everyItem()
                        .getElements();

                for (
                    var t = 0;
                    t < tables.length;
                    t++
                ) {

                    var table =
                        tables[t];

                    addPropertyColor(table, "fillColor");
                    addPropertyColor(table, "strokeColor");

                    var cells =
                        table.cells
                            .everyItem()
                            .getElements();

                    for (
                        var c = 0;
                        c < cells.length;
                        c++
                    ) {

                        var cell =
                            cells[c];

                        addPropertyColor(cell, "fillColor");
                        addPropertyColor(cell, "strokeColor");
                        addPropertyColor(cell, "topEdgeStrokeColor");
                        addPropertyColor(cell, "bottomEdgeStrokeColor");
                        addPropertyColor(cell, "leftEdgeStrokeColor");
                        addPropertyColor(cell, "rightEdgeStrokeColor");
                    }
                }

            } catch (e) {}
        }

        try {

            var gradients =
                doc.gradients
                    .everyItem()
                    .getElements();

            for (
                var g = 0;
                g < gradients.length;
                g++
            ) {

                try {

                    var stops =
                        gradients[g]
                            .gradientStops
                            .everyItem()
                            .getElements();

                    for (
                        var gs = 0;
                        gs < stops.length;
                        gs++
                    ) {

                        addPropertyColor(
                            stops[gs],
                            "stopColor"
                        );
                    }

                } catch (e) {}
            }

        } catch (e) {}

        var allSwatches = [];
        var swatchDetails = {};
        var swatchValues = {};

        // Raw color space + values (tints resolve to their base color)
        function getRawValues(sw) {
            try {
                var src = sw;
                try {
                    if (src.baseColor && src.baseColor.isValid) { src = src.baseColor; }
                } catch (e0) {}
                var sp = String(src.space);
                var vv = src.colorValue;
                if (vv && vv.length > 0) {
                    return { space: sp, values: vv };
                }
            } catch (e) {}
            return null;
        }

        // Describe a swatch: color space, model and values (e.g. CMYK Process: C=0 M=0 Y=0 K=100)
        function describeSwatch(sw) {

            try {

                var spaceName = "";
                var modelName = "";
                var vals = [];

                try { spaceName = String(sw.space).replace(/^ColorSpace\./i, ""); } catch (e1) {}
                try { modelName = String(sw.model).replace(/^ColorModel\./i, ""); } catch (e2) {}
                try { vals = sw.colorValue; } catch (e3) {}

                if (!vals || vals.length === 0) {
                    return "";
                }

                function r(n) { return Math.round(Number(n) * 100) / 100; }

                var labels = [];
                if (/CMYK/i.test(spaceName) && vals.length === 4) {
                    labels = ["C", "M", "Y", "K"];
                } else if (/RGB/i.test(spaceName) && vals.length === 3) {
                    labels = ["R", "G", "B"];
                } else if (/LAB/i.test(spaceName) && vals.length === 3) {
                    labels = ["L", "a", "b"];
                }

                var parts = [];
                for (var v = 0; v < vals.length; v++) {
                    parts.push((labels[v] ? labels[v] + "=" : "") + r(vals[v]));
                }

                var head = spaceName;
                if (modelName !== "") {
                    head += (head !== "" ? " " : "") + modelName;
                }

                return head + ": " + parts.join(" ");

            } catch (e) {
                return "";
            }
        }

        try {

            var swatches =
                doc.swatches
                    .everyItem()
                    .getElements();

            for (
                var sw = 0;
                sw < swatches.length;
                sw++
            ) {

                try {

                    var swatchName =
                        normalize(
                            swatches[sw].name
                        );

                    if (
                        swatchName !== "" &&
                        swatchName !== "[None]" &&
                        swatchName !== "None"
                    ) {

                        allSwatches.push(
                            swatchName
                        );

                        swatchDetails[swatchName] =
                            describeSwatch(swatches[sw]);

                        swatchValues[swatchName] =
                            getRawValues(swatches[sw]);
                    }

                } catch (e) {}
            }

        } catch (e) {}

        result.sort();
        allSwatches.sort();

        return {
            used: result,
            swatches: allSwatches,
            details: swatchDetails,
            rawValues: swatchValues
        };
    }

    // ============================================================
    // COLOR QC
    // ============================================================

    function getColorQCResult(colorData) {

        var used =
            colorData.used;

        var allowed = true;
        var invalidColors = [];
        var TOL = 0.01;

        if (
            selectedColorMode ===
            "1 Color"
        ) {

            for (
                var i = 0;
                i < used.length;
                i++
            ) {

                var colorName =
                    normalize(
                        used[i]
                    ).toLowerCase();

                // Paper is always allowed.
                if (colorName === "paper") {
                    continue;
                }

                // Black is always allowed.
                if (colorName === "black") {
                    continue;
                }

                // Any other color: allowed only if CMYK with C=M=Y=0
                // (any K value, e.g. C=0 M=0 Y=0 K=60 passes).
                var raw = null;
                try {
                    raw = colorData.rawValues[used[i]];
                } catch (e) {}

                var okColor = false;
                var reason = "";

                if (raw && /CMYK/i.test(raw.space) && raw.values.length === 4) {
                    var c = Number(raw.values[0]);
                    var m = Number(raw.values[1]);
                    var y = Number(raw.values[2]);
                    if (c <= TOL && m <= TOL && y <= TOL) {
                        okColor = true;
                    } else {
                        var bad = [];
                        if (c > TOL) { bad.push("C=" + (Math.round(c * 100) / 100)); }
                        if (m > TOL) { bad.push("M=" + (Math.round(m * 100) / 100)); }
                        if (y > TOL) { bad.push("Y=" + (Math.round(y * 100) / 100)); }
                        reason = "has " + bad.join(" ") + " (only K allowed)";
                    }
                } else if (raw) {
                    reason = "is not a CMYK K-only color";
                } else {
                    reason = "color values could not be read";
                }

                if (!okColor) {
                    allowed = false;
                    invalidColors.push(
                        used[i] + " - " + reason
                    );
                }
            }
        }

        return {
            pass: allowed,
            invalid: invalidColors
        };
    }

    // ============================================================
    // HIDDEN FRAME ONLY
    // ============================================================

    function getHiddenTextFrames(doc) {

        var result = [];
        var seen = {};

        function getFramePage(frame) {

            try {

                if (
                    frame.parentPage &&
                    frame.parentPage.isValid
                ) {

                    return String(
                        frame.parentPage.name
                    );
                }

            } catch (e) {}

            return "Unknown";
        }

        function getFrameName(frame) {

            var frameID =
                "Unknown";

            try {

                frameID =
                    String(frame.id);

            } catch (e) {}

            var label = "";

            try {

                if (
                    frame.label &&
                    String(frame.label) !== ""
                ) {

                    label =
                        " | Label: " +
                        String(frame.label);
                }

            } catch (e) {}

            return (
                "Text Frame | ID: " +
                frameID +
                label
            );
        }

        var textFrames = [];

        try {

            textFrames =
                doc.textFrames
                    .everyItem()
                    .getElements();

        } catch (e) {

            log(
                "HIDDEN FRAME COLLECTION ERROR: " +
                e.toString()
            );

            return result;
        }

        for (
            var i = 0;
            i < textFrames.length;
            i++
        ) {

            try {

                var frame =
                    textFrames[i];

                if (
                    !frame ||
                    !frame.isValid
                ) {
                    continue;
                }

                var hidden =
                    false;

                try {

                    if (
                        frame.visible === false
                    ) {

                        hidden = true;
                    }

                } catch (e) {}

                if (!hidden) {
                    continue;
                }

                var frameID =
                    "UNKNOWN";

                try {

                    frameID =
                        String(frame.id);

                } catch (e) {}

                var key =
                    "HIDDEN_FRAME|" +
                    frameID;

                if (seen[key]) {
                    continue;
                }

                seen[key] = true;

                result.push({

                    type:
                        "HIDDEN FRAME",

                    page:
                        getFramePage(frame),

                    name:
                        getFrameName(frame),

                    reason:
                        "Text frame visibility is OFF"
                });

            } catch (e) {

                log(
                    "HIDDEN FRAME CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // TEXT CHARACTER SKEW
    // ============================================================

    function getTextCharacterSkew(doc) {

        var result = [];
        var seen = {};

        var stories = [];

        try {

            stories =
                doc.stories
                    .everyItem()
                    .getElements();

        } catch (e) {

            stories = [];
        }

        for (
            var s = 0;
            s < stories.length;
            s++
        ) {

            try {

                var ranges =
                    stories[s]
                        .textStyleRanges
                        .everyItem()
                        .getElements();

                for (
                    var r = 0;
                    r < ranges.length;
                    r++
                ) {

                    try {

                        var range =
                            ranges[r];

                        if (
                            !range ||
                            !range.isValid
                        ) {
                            continue;
                        }

                        var skew = null;

                        try {

                            skew =
                                Number(
                                    range.skew
                                );

                        } catch (e) {

                            skew = null;
                        }

                        if (
                            skew === null ||
                            isNaN(skew)
                        ) {

                            continue;
                        }

                        if (
                            Math.abs(skew) <=
                            TEXT_SKEW_TOLERANCE
                        ) {

                            continue;
                        }

                        var page =
                            "Unknown";

                        try {

                            var frames =
                                range.parentTextFrames;

                            if (
                                frames &&
                                frames.length
                            ) {

                                for (
                                    var f = 0;
                                    f < frames.length;
                                    f++
                                ) {

                                    try {

                                        if (
                                            frames[f].parentPage &&
                                            frames[f].parentPage.isValid
                                        ) {

                                            page =
                                                String(
                                                    frames[f].parentPage.name
                                                );

                                            break;
                                        }

                                    } catch (e) {}
                                }
                            }

                        } catch (e) {}

                        var textContent =
                            "";

                        try {

                            textContent =
                                String(
                                    range.contents
                                )
                                .replace(
                                    /\r/g,
                                    "¶"
                                )
                                .replace(
                                    /\n/g,
                                    "↵"
                                );

                        } catch (e) {}

                        if (
                            textContent.length > 80
                        ) {

                            textContent =
                                textContent.substring(
                                    0,
                                    80
                                ) +
                                "...";
                        }

                        var fontName =
                            "Unknown";

                        try {

                            fontName =
                                String(
                                    range.appliedFont.name
                                );

                        } catch (e) {}

                        var startIndex =
                            "Unknown";

                        var endIndex =
                            "Unknown";

                        try {

                            startIndex =
                                range.index;

                            endIndex =
                                range.index +
                                range.characters.length -
                                1;

                        } catch (e) {}

                        var key =
                            s +
                            "|" +
                            r +
                            "|" +
                            page +
                            "|" +
                            skew +
                            "|" +
                            startIndex;

                        if (seen[key]) {
                            continue;
                        }

                        seen[key] = true;

                        result.push({

                            page:
                                page,

                            skew:
                                skew,

                            text:
                                textContent,

                            font:
                                fontName,

                            startIndex:
                                startIndex,

                            endIndex:
                                endIndex

                        });

                    } catch (e) {

                        log(
                            "TEXT CHARACTER SKEW RANGE ERROR: " +
                            e.toString()
                        );
                    }
                }

            } catch (e) {

                log(
                    "TEXT CHARACTER SKEW STORY ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // LOG RESULT HEADER
    // ============================================================

    function logResultHeader(
        title,
        behavior
    ) {

        log(
            "============================================================"
        );

        log(
            "[" +
            title +
            "]"
        );

        log(
            "QC Rule: " +
            behavior
        );

        log(
            "============================================================"
        );
    }

    // ============================================================
    // GENERIC RESULT STATUS
    // ============================================================

    function resultWord(
        count,
        behavior
    ) {

        if (count === 0) {
            return "PASS";
        }

        if (
            behavior ===
            "WARNING"
        ) {
            return "WARNING";
        }

        if (
            behavior ===
            "INFO"
        ) {
            return "INFO";
        }

        return "FAIL";
    }

    // ============================================================
    // LOG FUNCTIONS
    // ============================================================

    function logParagraphStyles(items, behavior) {

        logResultHeader(
            "PARAGRAPH STYLES",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No extra paragraph styles found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " extra paragraph style(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i]
                );
            }
        }

        log("");
    }

    // ============================================================
    // LOG WORD IMPORTED STYLES
    // ============================================================

    function logWordImportedStyles(
        items,
        behavior
    ) {

        logResultHeader(
            "WORD IMPORTED STYLES",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No Microsoft Word imported style patterns found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " possible Microsoft Word imported style(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].type +
                    ": " +
                    items[i].name +
                    " | " +
                    items[i].reason
                );
            }
        }

        log("");
    }

    function logOverset(items, behavior) {

        logResultHeader(
            "OVERSET TEXT",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No overset text found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " overset text frame(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].name +
                    " | Page: " +
                    items[i].page
                );
            }
        }

        log("");
    }

    function logMissingFonts(items, behavior) {

        logResultHeader(
            "MISSING FONTS",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No missing fonts found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " missing font(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].name
                );
            }
        }

        log("");
    }

    function logUsedFonts(items, behavior) {

        logResultHeader(
            "USED FONT",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - All used fonts are OpenType."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " non-OpenType font(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].name
                );
            }
        }

        log("");
    }

    function logMissingGlyphs(items, behavior) {

        logResultHeader(
            "MISSING GLYPHS",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No missing glyphs found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " missing glyph(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- Page: " +
                    items[i].page
                );
            }
        }

        log("");
    }

    function logMissingImages(items, behavior) {

        logResultHeader(
            "MISSING IMAGES",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No missing images found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " missing image(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].name
                );
            }
        }

        log("");
    }

    function logModifiedLinks(items, behavior) {

        logResultHeader(
            "MODIFIED LINKS",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No modified / out-of-date links found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " modified / out-of-date link(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].name
                );
            }
        }

        log("");
    }

    // ============================================================
    // LOG IMAGE FOLDER
    // ============================================================

    function logImageFolder(
        imageFolderQC,
        behavior
    ) {

        logResultHeader(
            "IMAGE FOLDER",
            behavior
        );

        if (
            imageFolderQC.folders.length === 0 &&
            imageFolderQC.embeddedCount === 0
        ) {

            log(
                "PASS - No linked images found."
            );

            log("");

            return;
        }

        log(
            "Image folder(s) detected:"
        );

        if (
            imageFolderQC.folders.length === 0
        ) {

            log(
                "- No external image folder found."
            );

        } else {

            for (
                var i = 0;
                i < imageFolderQC.folders.length;
                i++
            ) {

                log(
                    "- " +
                    imageFolderQC.folders[i]
                );
            }
        }

        log("");

        if (
            imageFolderQC.embeddedCount > 0
        ) {

            log(
                "- Embedded images: " +
                imageFolderQC.embeddedCount
            );

            log("");
        }

        if (
            imageFolderQC.pass
        ) {

            log(
                "PASS - All linked images are located in the same folder."
            );

        } else {

            log(
                resultWord(
                    imageFolderQC.folders.length +
                    imageFolderQC.embeddedCount,
                    behavior
                ) +
                " - " +
                imageFolderQC.reason
            );
        }

        log("");

        if (
            imageFolderQC.linkedFiles.length > 0
        ) {

            log(
                "Linked image paths:"
            );

            for (
                var l = 0;
                l < imageFolderQC.linkedFiles.length;
                l++
            ) {

                log(
                    "- " +
                    imageFolderQC.linkedFiles[l]
                );
            }

            log("");
        }
    }

    // ============================================================
    // LOG UNWANTED IMAGES
    // ============================================================

    function logUnwantedImages(
        items,
        imageFolderQC,
        behavior
    ) {

        logResultHeader(
            "UNWANTED IMAGES",
            behavior
        );

        if (
            imageFolderQC.folders.length === 0
        ) {

            log(
                "INFO - No common external image folder available for unwanted-image checking."
            );

            log("");

            return;
        }

        if (
            imageFolderQC.folders.length > 1
        ) {

            log(
                "INFO - Unwanted image check skipped because images are located in multiple folders."
            );

            log("");

            return;
        }

        log(
            "Image folder scanned:"
        );

        log(
            "- " +
            imageFolderQC.folders[0]
        );

        log("");

        if (
            items.length === 0
        ) {

            log(
                "PASS - No unwanted images found in the image folder."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " unwanted image(s) found in the image folder."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].name
                );

                log(
                    "  Path: " +
                    items[i].path
                );
            }
        }

        log("");
    }

    // ============================================================
    // LOG IMAGE SCALING
    // ============================================================

    function logImageScaling(items, behavior) {

        logResultHeader(
            "IMAGE SCALING",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - All images are at 100% / 100%."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " image(s) are not at 100% / 100%."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- Page: " +
                    items[i].page +
                    " | " +
                    items[i].name +
                    " | H: " +
                    Number(
                        items[i].horizontal
                    ).toFixed(2) +
                    "% | V: " +
                    Number(
                        items[i].vertical
                    ).toFixed(2) +
                    "%"
                );
            }
        }

        log("");
    }

    // ============================================================
    // LOG IMAGE PPI
    // ============================================================

    function logImagePPI(items, behavior) {

        logResultHeader(
            "IMAGE PPI",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - All images are at least " +
                MINIMUM_IMAGE_PPI +
                " x " +
                MINIMUM_IMAGE_PPI +
                " PPI effective resolution."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " image(s) are below " +
                MINIMUM_IMAGE_PPI +
                " PPI effective resolution."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                var eh =
                    items[i].effectivePPIH;

                var ev =
                    items[i].effectivePPIV;

                var effective =
                    (
                        eh === null ||
                        ev === null ||
                        isNaN(eh) ||
                        isNaN(ev)
                    )
                    ?
                    "UNKNOWN"
                    :
                    Number(eh).toFixed(2) +
                    " x " +
                    Number(ev).toFixed(2);

                log(
                    "- Page: " +
                    items[i].page +
                    " | " +
                    items[i].name +
                    " | Effective PPI: " +
                    effective +
                    " | " +
                    items[i].reason
                );
            }
        }

        log("");
    }

    // ============================================================
    // LOG COLORS
    // ============================================================

    function logColors(
        colorData,
        behavior,
        colorQC
    ) {

        logResultHeader(
            "USED COLORS",
            behavior
        );

        log("Document Swatches:");

        if (colorData.swatches.length === 0) {

            log(
                "- No swatches found."
            );

        } else {

            for (
                var i = 0;
                i < colorData.swatches.length;
                i++
            ) {

                log(
                    "- " +
                    colorData.swatches[i] +
                    (colorData.details && colorData.details[colorData.swatches[i]]
                        ? "  (" + colorData.details[colorData.swatches[i]] + ")"
                        : "")
                );
            }
        }

        log("");

        if (
            selectedColorMode ===
            "1 Color"
        ) {

            if (colorQC.pass) {

                log(
                    "PASS - 1 Color selected and only K-only colors (C=0 M=0 Y=0, any K), Black and Paper are used."
                );

            } else {

                log(
                    "FAIL - 1 Color selected, but color(s) with C/M/Y values are used (only K allowed)."
                );

                for (
                    var b = 0;
                    b < colorQC.invalid.length;
                    b++
                ) {

                    log(
                        "FAIL - Not allowed in 1 Color: " +
                        colorQC.invalid[b]
                    );
                }
            }

        } else {

            log(
                "PASS - 4 Color selected. All document colors are allowed."
            );
        }

        log("");
    }

    // ============================================================
    // LOG HIDDEN FRAME
    // ============================================================

    function logHiddenTextFrames(
        items,
        behavior
    ) {

        logResultHeader(
            "HIDDEN FRAME",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No hidden text frames found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " hidden text frame(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].type +
                    " | Page: " +
                    items[i].page +
                    " | " +
                    items[i].name +
                    " | Reason: " +
                    items[i].reason
                );
            }
        }

        log("");
    }

    // ============================================================
    // LOG PASTEBOARD ITEMS
    // ============================================================

    function logPasteboardItems(items) {

        logResultHeader(
            "PASTEBOARD ITEMS",
            "PASSFAIL"
        );

        if (items.length === 0) {
            log("PASS - No pasteboard items found outside the slug area.");
        } else {
            log("FAIL - " + items.length + " pasteboard item(s) found outside the slug area.");

            for (var i = 0; i < items.length; i++) {
                var b = items[i].bounds;
                log(
                    "- " + items[i].type +
                    " | Name: " + items[i].name +
                    " | Bounds: [" +
                    b[0] + ", " + b[1] + ", " + b[2] + ", " + b[3] + "]"
                );
            }
        }

        log("");
    }

    // ============================================================
    // LOG TEXT CHARACTER SKEW
    // ============================================================

    function logTextCharacterSkew(
        items,
        behavior
    ) {

        logResultHeader(
            "TEXT CHARACTER SKEW",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No text character skew found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " text range(s) with non-zero skew found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- Page: " +
                    items[i].page +
                    " | Skew: " +
                    Number(
                        items[i].skew
                    ).toFixed(2) +
                    "° | Font: " +
                    items[i].font +
                    " | Text: " +
                    items[i].text
                );
            }
        }

        log("");
    }

    // ============================================================
    // BLOCKING CHECK
    // ============================================================

    function isBlocking(
        count,
        behavior
    ) {

        if (count === 0) {
            return false;
        }

        return (
            behavior ===
            "PASSFAIL"
        );
    }

    // ============================================================
    // JOBOPTIONS NAME
    // ============================================================

    function getJobOptionsName() {

        var colorCode =
            selectedColorMode === "1 Color"
            ?
            "1C"
            :
            "4C";

        return (
            "Bloomsbury_NON-XEP_" +
            selectedBookType +
            "_" +
            colorCode +
            "_Print.joboptions"
        );
    }

    // ============================================================
    // GET PDF PRESET
    // ============================================================

    function getBloomsburyPDFPreset() {

        var jobOptionsName =
            getJobOptionsName();

        var jobOptionsFile =
            File(
                jobOptionsPath +
                "/" +
                jobOptionsName
            );

        log(
            "Expected PDF joboptions:"
        );

        log(
            jobOptionsFile.fsName
        );

        if (!jobOptionsFile.exists) {

            throw new Error(
                "PDF joboptions file not found.\n\n" +
                "Book Type: " +
                selectedBookType +
                "\n" +
                "Color: " +
                selectedColorMode +
                "\n\n" +
                "Expected file:\n" +
                jobOptionsFile.fsName
            );
        }

        var preset = null;

        var presetName =
            jobOptionsName.replace(
                /\.joboptions$/i,
                ""
            );

        try {

            preset =
                app.pdfExportPresets.itemByName(
                    presetName
                );

            if (
                !preset ||
                !preset.isValid
            ) {
                preset = null;
            }

        } catch (e) {

            preset = null;
        }

        if (!preset) {

            try {

                app.importFile(
                    ExportPresetFormat.PDF_EXPORT_PRESETS_FORMAT,
                    jobOptionsFile
                );

            } catch (e) {

                throw new Error(
                    "Unable to import PDF joboptions.\n\n" +
                    jobOptionsFile.fsName +
                    "\n\n" +
                    e.toString()
                );
            }
        }

        try {

            preset =
                app.pdfExportPresets.itemByName(
                    presetName
                );

            if (
                !preset ||
                !preset.isValid
            ) {

                throw new Error(
                    "Preset not found after import."
                );
            }

        } catch (e) {

            throw new Error(
                "PDF preset verification failed.\n\n" +
                "Preset: " +
                presetName +
                "\n\n" +
                e.toString()
            );
        }

        log(
            "PDF preset ready: " +
            preset.name
        );

        return preset;
    }

    // ============================================================
    // MAIN QC
    // ============================================================

    try {

        // --------------------------------------------------------
        // READ QC RULES
        // --------------------------------------------------------

        updateProgress(
            10,
            "Reading QC rules..."
        );

        var qcRules =
            readQCRules(
                qcRulesFile
            );

        log(
            "QC Rules File: " +
            qcRulesFile.fsName
        );

        log("");

        if (!qcRules[selectedBookType]) {

            throw new Error(
                "No QC rules found for Book Type:\n\n" +
                selectedBookType +
                "\n\nAdd [" +
                selectedBookType +
                "] to:\n" +
                qcRulesFile.fsName
            );
        }

        // --------------------------------------------------------
        // PARAGRAPH STYLES
        // --------------------------------------------------------

        updateProgress(
            15,
            "Checking paragraph styles..."
        );

        var allowedPara =
            toMap(
                readList(
                    paragraphFile
                )
            );

        var paraUsed =
            getUsedParagraphStyles(
                doc
            );

        var paraExtra =
            findExtra(
                allowedPara,
                paraUsed
            );

        // --------------------------------------------------------
        // WORD IMPORTED STYLES
        // --------------------------------------------------------

        updateProgress(
            25,
            "Checking Word imported styles..."
        );

        wordStyleIgnoreMap =
            loadWordStyleIgnoreList();

        var wordImportedStyles =
            getWordImportedStyles(doc);

        // --------------------------------------------------------
        // ALL QC DATA
        // --------------------------------------------------------

        updateProgress(
            32,
            "Checking overset text..."
        );

        var oversetText =
            getOversetText(doc);

        updateProgress(
            35,
            "Checking pasteboard items..."
        );

        var pasteboardItems =
            getPasteboardItems(doc);

        updateProgress(
            38,
            "Checking fonts..."
        );

        var missingFonts =
            getMissingFonts(doc);

        var usedFonts =
            getUsedFonts(doc);

        updateProgress(
            45,
            "Checking glyphs..."
        );

        var missingGlyphs =
            getMissingGlyphs(doc);

        updateProgress(
            50,
            "Checking image links..."
        );

        var missingImages =
            getMissingImages(doc);

        var modifiedLinks =
            getModifiedLinks(doc);

        // --------------------------------------------------------
        // IMAGE FOLDER / UNWANTED IMAGES
        // --------------------------------------------------------

        updateProgress(
            58,
            "Checking image folders..."
        );

        var imageFolderQC =
            getImageFolderQC(doc);

        var unwantedImages =
            getUnwantedImages(
                imageFolderQC
            );

        updateProgress(
            65,
            "Checking image scaling..."
        );

        var wrongImageScaling =
            getWrongImageScaling(doc);

        updateProgress(
            72,
            "Checking image resolution..."
        );

        var wrongImagePPI =
            getWrongImagePPI(doc);

        // --------------------------------------------------------
        // COLORS
        // --------------------------------------------------------

        updateProgress(
            78,
            "Checking document colors..."
        );

        var colorsData =
            getUsedColors(doc);

        var colorQC =
            getColorQCResult(
                colorsData
            );

        // --------------------------------------------------------
        // HIDDEN FRAME
        // --------------------------------------------------------

        updateProgress(
            84,
            "Checking hidden text frames..."
        );

        var hiddenTextFrames =
            getHiddenTextFrames(doc);

        // --------------------------------------------------------
        // TEXT CHARACTER SKEW
        // --------------------------------------------------------

        updateProgress(
            89,
            "Checking text character skew..."
        );

        var textCharacterSkew =
            getTextCharacterSkew(doc);

        // --------------------------------------------------------
        // RULES
        // --------------------------------------------------------

        updateProgress(
            91,
            "Loading QC rules..."
        );

        var rulePara =
            getRule(
                qcRules,
                selectedBookType,
                "PARAGRAPH STYLES"
            );

        var ruleWordImportedStyles =
            getRule(
                qcRules,
                selectedBookType,
                "WORD IMPORTED STYLES"
            );

        var ruleOverset =
            getRule(
                qcRules,
                selectedBookType,
                "OVERSET TEXT"
            );

        var ruleMissingFonts =
            getRule(
                qcRules,
                selectedBookType,
                "MISSING FONTS"
            );

        var ruleUsedFont =
            getRule(
                qcRules,
                selectedBookType,
                "USED FONT"
            );

        var ruleGlyphs =
            getRule(
                qcRules,
                selectedBookType,
                "MISSING GLYPHS"
            );

        var ruleImages =
            getRule(
                qcRules,
                selectedBookType,
                "MISSING IMAGES"
            );

        var ruleModified =
            getRule(
                qcRules,
                selectedBookType,
                "MODIFIED LINKS"
            );

        var ruleImageFolder =
            getRule(
                qcRules,
                selectedBookType,
                "IMAGE FOLDER"
            );

        var ruleUnwantedImages =
            getRule(
                qcRules,
                selectedBookType,
                "UNWANTED IMAGES"
            );

        var ruleScaling =
            getRule(
                qcRules,
                selectedBookType,
                "IMAGE SCALING"
            );

        var rulePPI =
            getRule(
                qcRules,
                selectedBookType,
                "IMAGE PPI"
            );

        var ruleColors =
            getRule(
                qcRules,
                selectedBookType,
                "USED COLORS"
            );

        var ruleHidden =
            getRule(
                qcRules,
                selectedBookType,
                "HIDDEN TEXT / FRAME"
            );

        var ruleTextCharacterSkew =
            getRule(
                qcRules,
                selectedBookType,
                "TEXT CHARACTER SKEW"
            );

        // --------------------------------------------------------
        // LOG
        // --------------------------------------------------------

        updateProgress(
            93,
            "Writing QC results..."
        );

        logParagraphStyles(
            paraExtra,
            rulePara
        );

        logWordImportedStyles(
            wordImportedStyles,
            ruleWordImportedStyles
        );

        logOverset(
            oversetText,
            ruleOverset
        );

        logPasteboardItems(
            pasteboardItems
        );

        logMissingFonts(
            missingFonts,
            ruleMissingFonts
        );

        logUsedFonts(
            usedFonts,
            ruleUsedFont
        );

        logMissingGlyphs(
            missingGlyphs,
            ruleGlyphs
        );

        logMissingImages(
            missingImages,
            ruleImages
        );

        logModifiedLinks(
            modifiedLinks,
            ruleModified
        );

        logImageFolder(
            imageFolderQC,
            ruleImageFolder
        );

        logUnwantedImages(
            unwantedImages,
            imageFolderQC,
            ruleUnwantedImages
        );

        logImageScaling(
            wrongImageScaling,
            ruleScaling
        );

        logImagePPI(
            wrongImagePPI,
            rulePPI
        );

        logColors(
            colorsData,
            ruleColors,
            colorQC
        );

        logHiddenTextFrames(
            hiddenTextFrames,
            ruleHidden
        );

        logTextCharacterSkew(
            textCharacterSkew,
            ruleTextCharacterSkew
        );

        // --------------------------------------------------------
        // BLOCKING FAILURES
        // --------------------------------------------------------

        var blockingFailures = [];

        if (
            isBlocking(
                paraExtra.length,
                rulePara
            )
        ) {
            blockingFailures.push(
                "PARAGRAPH STYLES"
            );
        }

        if (
            isBlocking(
                wordImportedStyles.length,
                ruleWordImportedStyles
            )
        ) {
            blockingFailures.push(
                "WORD IMPORTED STYLES"
            );
        }

        if (
            isBlocking(
                oversetText.length,
                ruleOverset
            )
        ) {
            blockingFailures.push(
                "OVERSET TEXT"
            );
        }

        if (pasteboardItems.length > 0) {
            blockingFailures.push(
                "PASTEBOARD ITEMS"
            );
        }

        if (
            isBlocking(
                missingFonts.length,
                ruleMissingFonts
            )
        ) {
            blockingFailures.push(
                "MISSING FONTS"
            );
        }

        if (
            isBlocking(
                usedFonts.length,
                ruleUsedFont
            )
        ) {
            blockingFailures.push(
                "USED FONT"
            );
        }

        if (
            isBlocking(
                missingGlyphs.length,
                ruleGlyphs
            )
        ) {
            blockingFailures.push(
                "MISSING GLYPHS"
            );
        }

        if (
            isBlocking(
                missingImages.length,
                ruleImages
            )
        ) {
            blockingFailures.push(
                "MISSING IMAGES"
            );
        }

        if (
            isBlocking(
                modifiedLinks.length,
                ruleModified
            )
        ) {
            blockingFailures.push(
                "MODIFIED LINKS"
            );
        }

        if (
            !imageFolderQC.pass &&
            ruleImageFolder === "PASSFAIL"
        ) {

            blockingFailures.push(
                "IMAGE FOLDER"
            );
        }

        if (
            isBlocking(
                unwantedImages.length,
                ruleUnwantedImages
            )
        ) {

            blockingFailures.push(
                "UNWANTED IMAGES"
            );
        }

        if (
            isBlocking(
                wrongImageScaling.length,
                ruleScaling
            )
        ) {
            blockingFailures.push(
                "IMAGE SCALING"
            );
        }

        if (
            isBlocking(
                wrongImagePPI.length,
                rulePPI
            )
        ) {
            blockingFailures.push(
                "IMAGE PPI"
            );
        }

        if (
            colorQC.invalid.length > 0 &&
            ruleColors === "PASSFAIL"
        ) {

            blockingFailures.push(
                "USED COLORS"
            );
        }

        if (
            isBlocking(
                hiddenTextFrames.length,
                ruleHidden
            )
        ) {

            blockingFailures.push(
                "HIDDEN FRAME"
            );
        }

        if (
            isBlocking(
                textCharacterSkew.length,
                ruleTextCharacterSkew
            )
        ) {

            blockingFailures.push(
                "TEXT CHARACTER SKEW"
            );
        }

        // --------------------------------------------------------
        // STATUS
        // --------------------------------------------------------

        var status =
            blockingFailures.length === 0
            ?
            "PASS"
            :
            "FAIL";

        log(
            "============================================================"
        );

        log(
            "[QC STATUS]"
        );

        log(
            "============================================================"
        );

        log(
            "Book Type: " +
            selectedBookType
        );

        log(
            "Color Mode: " +
            selectedColorMode
        );

        if (
            status === "PASS"
        ) {

            log(
                "QC PASSED"
            );

        } else {

            log(
                "QC FAILED"
            );

            log("");

            log(
                "Blocking QC functions:"
            );

            for (
                var b = 0;
                b < blockingFailures.length;
                b++
            ) {

                log(
                    "- " +
                    blockingFailures[b]
                );
            }
        }

        log("");

        flushLog();

        // --------------------------------------------------------
        // QC FAIL
        // --------------------------------------------------------

        if (
            status === "FAIL"
        ) {

            updateProgress(
                100,
                "QC failed. PDF export skipped."
            );

            log(
                "PDF EXPORT SKIPPED (QC FAIL)"
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            closeProgress();

            alert(
                "QC STATUS: FAIL\n\n" +
                "Book Type: " +
                selectedBookType +
                "\n\n" +
                "Blocking QC:\n" +
                blockingFailures.join("\n") +
                "\n\n" +
                "PDF export skipped.\n\n" +
                "Check QC_Logs folder for the document-specific QC log"
            );

            return;
        }

        // --------------------------------------------------------
        // PDF OUTPUT FOLDER
        // --------------------------------------------------------

        updateProgress(
            95,
            "QC passed. Preparing PDF export..."
        );

        var pdfFolder =
            Folder(
                selectedPDFPath
            );

        if (
            !pdfFolder.exists
        ) {

            log(
                "PDF OUTPUT FOLDER NOT FOUND:"
            );

            log(
                selectedPDFPath
            );

            log(
                "PDF EXPORT SKIPPED"
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            closeProgress();

            alert(
                "PDF EXPORT ERROR\n\n" +
                "Output folder not found:\n\n" +
                selectedPDFPath
            );

            return;
        }

        // --------------------------------------------------------
        // JOBOPTIONS
        // --------------------------------------------------------

        updateProgress(
            96,
            "Loading PDF preset..."
        );

        var preset;

        try {

            preset =
                getBloomsburyPDFPreset();

        } catch (e) {

            log(
                "PDF PRESET ERROR:"
            );

            log(
                e.toString()
            );

            log(
                "PDF EXPORT SKIPPED"
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            closeProgress();

            alert(
                "PDF EXPORT ERROR\n\n" +
                e.toString()
            );

            return;
        }

        // --------------------------------------------------------
        // PDF FILE
        // --------------------------------------------------------

        var pdfFile =
            File(
                selectedPDFPath +
                "/" +
                doc.name.replace(
                    /\.indd$/i,
                    ""
                ) +
                ".pdf"
            );

        // --------------------------------------------------------
        // EXPORT
        // --------------------------------------------------------

        try {

            updateProgress(
                98,
                "Exporting PDF..."
            );

            log(
                "============================================================"
            );

            log(
                "[PDF EXPORT]"
            );

            log(
                "============================================================"
            );

            log(
                "Book Type: " +
                selectedBookType
            );

            log(
                "Color Mode: " +
                selectedColorMode
            );

            log(
                "PDF Preset: " +
                preset.name
            );

            log(
                "PDF Output: " +
                pdfFile.fsName
            );

            flushLog();

            doc.exportFile(
                ExportFormat.PDF_TYPE,
                pdfFile,
                false,
                preset
            );

            if (
                !pdfFile.exists
            ) {

                throw new Error(
                    "PDF export completed but PDF file was not found:\n\n" +
                    pdfFile.fsName
                );
            }

            updateProgress(
                100,
                "PDF created successfully."
            );

            log(
                "PDF created successfully."
            );

            log(
                "PDF: " +
                pdfFile.fsName
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            closeProgress();

            alert(
                "QC STATUS: PASS\n\n" +
                "PDF CREATED\n\n" +
                "Book Type: " +
                selectedBookType +
                "\n\n" +
                "Color: " +
                selectedColorMode +
                "\n\n" +
                pdfFile.fsName
            );

        } catch (e) {

            log(
                "EXPORT ERROR: " +
                e.toString()
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            closeProgress();

            alert(
                "PDF EXPORT FAILED\n\n" +
                e.toString()
            );
        }

    } catch (e) {

        log(
            "FATAL ERROR: " +
            e.toString()
        );

        log(
            "===== QC END ====="
        );

        flushLog();

        closeProgress();

        alert(
            "QC FAILED\n\n" +
            e.toString()
        );

    } finally {

        closeProgress();

        try {

            app.scriptPreferences.enableRedraw =
                oldRedraw;

        } catch (e) {}
    }
}

main();