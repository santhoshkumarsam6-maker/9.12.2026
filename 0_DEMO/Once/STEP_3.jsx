#target "InDesign"

(function () {

    // ---------------------------------------------------------
    // LIST FILE
    // ---------------------------------------------------------
    var inputPath =
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\FLOW\\js\\once\\TEXT.txt";

    var listFile = new File(inputPath);

    if (!listFile.exists) {
        alert("TEXT.txt not found:\r\r" + listFile.fsName);
        return;
    }

    var baseFolder = listFile.parent;

    // ---------------------------------------------------------
    // READ LIST (one JS file per line)
    //  - blank lines and lines starting with # are ignored
    //  - ".jsx" is added if the extension is missing
    //  - a name alone is looked up in the same folder as TEXT.txt
    //  - a full path also works
    //  - a file listed twice runs only once
    // ---------------------------------------------------------
    listFile.encoding = "UTF-8";

    if (!listFile.open("r")) {
        alert("Cannot open:\r\r" + listFile.fsName);
        return;
    }

    var content = listFile.read();
    listFile.close();

    content = content.replace(/^\uFEFF/, "");
    var lines = content.split(/\r\n|\r|\n/);

    var tools = [];
    var seen = {};
    var errors = [];

    for (var i = 0; i < lines.length; i++) {

        var line = lines[i].replace(/^\s+|\s+$/g, "");

        if (line === "" || line.charAt(0) === "#") continue;

        if (!/\.(jsx|js|jsxbin)$/i.test(line)) {
            line += ".jsx";
        }

        var isFullPath = /^(\\\\|[A-Za-z]:[\\\/]|\/)/.test(line);
        var f = isFullPath
            ? new File(line)
            : new File(baseFolder.fsName + "\\" + line);

        var key = f.fsName.toLowerCase();
        if (seen[key]) continue;
        seen[key] = true;

        if (!f.exists) {
            errors.push("File not found: " + f.fsName);
            continue;
        }

        tools.push(f);
    }

    if (tools.length === 0) {
        alert(
            "No valid JS files found in TEXT.txt." +
            (errors.length ? "\r\r" + errors.join("\r") : "")
        );
        return;
    }

    // ---------------------------------------------------------
    // STATE
    // ---------------------------------------------------------
    var cancelled = false;

    // ---------------------------------------------------------
    // WINDOW (palette) WITH PROGRESS, CANCEL AND CLOSE
    // ---------------------------------------------------------
    var win = new Window("palette", "My Tools", undefined, { closeButton: true });
    win.orientation = "column";
    win.alignChildren = "fill";
    win.margins = 15;
    win.spacing = 10;

    var statusText = win.add("statictext", undefined, "Ready");
    statusText.preferredSize.width = 400;

    var bar = win.add("progressbar", undefined, 0, tools.length);
    bar.preferredSize.width = 400;

    var percentText = win.add("statictext", undefined, "0%");
    percentText.alignment = "center";

    var btnGroup = win.add("group");
    btnGroup.orientation = "row";
    btnGroup.alignment = "center";

    var cancelBtn = btnGroup.add("button", undefined, "Cancel");
    var closeBtn  = btnGroup.add("button", undefined, "Close");

    cancelBtn.onClick = function () {
        cancelled = true;
        statusText.text = "Cancelling... (current tool will finish first)";
        win.update();
    };

    closeBtn.onClick = function () {
        cancelled = true;
        win.close();
    };

    win.onClose = function () {
        cancelled = true;
        return true;
    };

    // ---------------------------------------------------------
    // POSITION: TOP CENTER
    // ---------------------------------------------------------
    function placeAtTop() {
        try {
            win.layout.layout(true);
            var scr = $.screens[0];
            var screenWidth = scr.right - scr.left;
            win.location = [
                scr.left + Math.round((screenWidth - win.frameSize.width) / 2),
                scr.top + 20
            ];
        } catch (e) {}
    }

    function setProgress(done, message) {
        try {
            bar.value = done;
            percentText.text = Math.round(done / tools.length * 100) + "%";
            statusText.text = message;
            win.update();
        } catch (e) {}
    }

    function checkCancel() {
        try { win.update(); } catch (e) {}
        try {
            if (ScriptUI.environment.keyboardState.keyName === "Escape") {
                cancelled = true;
            }
        } catch (e2) {}
        return cancelled;
    }

    // ---------------------------------------------------------
    // RUN - in TEXT.txt order, each file ONCE
    // ---------------------------------------------------------
    placeAtTop();
    win.show();
    placeAtTop();

    var doneCount = 0;

    for (var t = 0; t < tools.length; t++) {

        if (checkCancel()) break;

        var toolFile = tools[t];

        setProgress(doneCount,
            "Running " + (t + 1) + " of " + tools.length + ": " + toolFile.name);

        try {
            app.doScript(toolFile, ScriptLanguage.JAVASCRIPT);
        } catch (err) {
            errors.push(toolFile.name + " - " + err.message);
        }

        doneCount++;
        setProgress(doneCount, "Finished: " + toolFile.name);
    }

    // ---------------------------------------------------------
    // FINISH
    // ---------------------------------------------------------
    var msg = cancelled
        ? "Stopped after " + doneCount + " of " + tools.length + " tools."
        : "All " + tools.length + " tools completed.";

    setProgress(doneCount, msg);
    $.sleep(300);

    try { win.onClose = null; win.close(); } catch (e3) {}

    if (errors.length) {
        msg += "\r\rIssues:\r" + errors.join("\r");
    }
    alert(msg);

})();