#target "InDesign"

(function () {

    // ---------------------------------------------------------
    // TOOL FOLDER
    // ---------------------------------------------------------
    var inputPath =
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\FLOW\\js\\once";

    var toolFolder = new Folder(inputPath);

    if (!toolFolder.exists) {
        alert("FLOW folder not found:\r\r" + toolFolder.fsName);
        return;
    }

    // ---------------------------------------------------------
    // TOOL LIST - order of execution (files are NOT modified)
    // ---------------------------------------------------------
    var TOOLS = [
        { name: "Tag Converter",             file: "01_TagConverter.jsx" },
        { name: "Character Style Mapping",   file: "02_CharStyleMapping.jsx" },
        { name: "Paragraph/Char Mapping",    file: "03_ParaCharMapping.jsx" },
        { name: "Table Formatting",          file: "04_TableFormatting.jsx" },
        { name: "Delete Unused Styles",      file: "05_StylesToDelete.jsx" },
        { name: "List Style Conversion",     file: "07_ListStyle.jsx" },
        { name: "Staghead Style Change",     file: "08_Staghead.jsx" },
        { name: "Fig/Table Space",           file: "09_FigTableSpace.jsx" },
        { name: "Character Style Changer",   file: "10_CharStyleChanger.jsx" },
        { name: "Master Page Apply",         file: "11_MasterPage.jsx" },
        { name: "Baseline Alignment",        file: "12_Baseline.jsx" }
    ];

    var cancelled = false;
    var errors = [];

    // ---------------------------------------------------------
    // PALETTE (non-modal) WITH PROGRESS BAR + CANCEL
    // ---------------------------------------------------------
    var win = new Window("palette", "My Tools");
    win.orientation = "column";
    win.alignChildren = "fill";
    win.margins = 15;
    win.spacing = 10;

    var statusText = win.add("statictext", undefined, "Ready");
    statusText.preferredSize.width = 400;

    var bar = win.add("progressbar", undefined, 0, TOOLS.length);
    bar.preferredSize.width = 400;

    var percentText = win.add("statictext", undefined, "0%");
    percentText.alignment = "center";

    var cancelBtn = win.add("button", undefined, "Cancel");

    cancelBtn.onClick = function () {
        cancelled = true;
        statusText.text = "Cancelling... (current tool will finish first)";
        win.update();
    };

    // ---------------------------------------------------------
    // POSITION: TOP CENTER OF SCREEN
    // ---------------------------------------------------------
    function placeAtTop() {
        try {
            win.layout.layout(true);

            var scr = $.screens[0];
            var screenWidth = scr.right - scr.left;
            var winWidth = win.frameSize.width;

            win.location = [
                scr.left + Math.round((screenWidth - winWidth) / 2),
                scr.top + 20          // small gap from the top edge
            ];
        } catch (e) {}
    }

    function setProgress(done, message) {
        bar.value = done;
        percentText.text = Math.round(done / TOOLS.length * 100) + "%";
        statusText.text = message;
        win.update();
    }

    function checkCancel() {
        win.update();
        try {
            if (ScriptUI.environment.keyboardState.keyName === "Escape") {
                cancelled = true;
            }
        } catch (e) {}
        return cancelled;
    }

    // ---------------------------------------------------------
    // RUN
    // ---------------------------------------------------------
    placeAtTop();
    win.show();
    placeAtTop();   // re-apply after show in case the layout changed

    var doneCount = 0;

    for (var i = 0; i < TOOLS.length; i++) {

        if (checkCancel()) break;

        var tool = TOOLS[i];
        var f = new File(toolFolder.fsName + "\\" + tool.file);

        setProgress(doneCount, "Running " + (i + 1) + " of " + TOOLS.length + ": " + tool.name);

        if (!f.exists) {
            errors.push(tool.name + " - file not found: " + tool.file);
            doneCount++;
            continue;
        }

        try {
            $.evalFile(f);            // tool code runs exactly as written
        } catch (e) {
            errors.push(tool.name + " - " + e.message);
        }

        doneCount++;
        setProgress(doneCount, "Finished: " + tool.name);
    }

    // ---------------------------------------------------------
    // FINISH
    // ---------------------------------------------------------
    var msg = cancelled
        ? "Cancelled after " + doneCount + " of " + TOOLS.length + " tools."
        : "All " + TOOLS.length + " tools completed.";

    setProgress(doneCount, msg);
    $.sleep(300);
    win.close();

    if (errors.length) {
        msg += "\r\rIssues:\r" + errors.join("\r");
    }
    alert(msg);

})();