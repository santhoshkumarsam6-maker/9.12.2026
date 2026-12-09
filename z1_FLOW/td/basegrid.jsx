#target "InDesign"

(function () {

var inputPath =
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\grid\\grid.txt";

var inputFile = new File(inputPath);

if (!inputFile.exists) {
    alert("Input TXT not found:\n\n" + inputPath);
    return;
}

if (!inputFile.open("r")) {
    alert("Cannot open TXT file.");
    return;
}

var text = inputFile.read();
inputFile.close();

var lines = text.split(/\r\n|\r|\n/);

var total = 0;
var success = 0;
var failed = 0;

// ================================================
// CONFIRM BEFORE STARTING
// ================================================

var startDialog = new Window("dialog", "Run Scripts");

startDialog.orientation = "column";
startDialog.alignChildren = "fill";
startDialog.spacing = 10;
startDialog.margins = 15;

var message = startDialog.add(
    "statictext",
    undefined,
    "Ready to run scripts from grid.txt.\n\nMaximum 4 valid JSX / JSXBIN files will be run."
);

message.alignment = "left";

var buttonGroup = startDialog.add(
    "group"
);

buttonGroup.alignment = "center";

var startButton = buttonGroup.add(
    "button",
    undefined,
    "Start"
);

var cancelButton = buttonGroup.add(
    "button",
    undefined,
    "Cancel"
);

startButton.preferredSize = [100, 30];
cancelButton.preferredSize = [100, 30];

// Cancel
cancelButton.onClick = function () {
    startDialog.close(0);
};

// Start
startButton.onClick = function () {
    startDialog.close(1);
};

var result = startDialog.show();

// ================================================
// CANCELLED BY USER
// ================================================

if (result != 1) {

    alert(
        "Script execution cancelled.\n\n" +
        "No scripts were run."
    );

    return;
}

// ================================================
// RUN EXACTLY 4 VALID JSX / JSXBIN ENTRIES
// ================================================

for (var i = 0; i < lines.length; i++) {

    var filePath = lines[i];

    // Remove spaces
    filePath = filePath.replace(/^\s+|\s+$/g, "");

    // Remove surrounding quotes
    filePath = filePath.replace(/^["']|["']$/g, "");

    // Skip blank lines
    if (filePath == "") {
        continue;
    }

    var scriptFile = new File(filePath);

    // ============================================
    // FILE NOT FOUND
    // Does NOT count toward the 4 valid entries
    // ============================================

    if (!scriptFile.exists) {

        $.writeln(
            "FILE NOT FOUND: " +
            filePath
        );

        failed++;

        continue;
    }

    // ============================================
    // CHECK FILE TYPE
    // Only JSX / JSXBIN are valid
    // ============================================

    var isValidScript =
        /\.jsx$/i.test(scriptFile.name) ||
        /\.jsxbin$/i.test(scriptFile.name);

    if (!isValidScript) {

        $.writeln(
            "UNSUPPORTED FILE: " +
            scriptFile.name
        );

        failed++;

        continue;
    }

    // ============================================
    // VALID SCRIPT
    // This counts toward the 4-script limit
    // ============================================

    total++;

    $.writeln(
        "===================================="
    );

    $.writeln(
        "Running " + total + ": " +
        scriptFile.name
    );

    try {

        app.doScript(
            scriptFile,
            ScriptLanguage.JAVASCRIPT
        );

        success++;

        $.writeln(
            "FINISHED: " +
            scriptFile.name
        );

    }
    catch (e) {

        failed++;

        alert(
            "ERROR while running:\n\n" +
            scriptFile.name +
            "\n\nError:\n" +
            e.toString()
        );

        // Continue looking for the next valid script
    }

    // ============================================
    // STOP AFTER 4 VALID ENTRIES
    // ============================================

    if (total == 4) {
        break;
    }
}

// ================================================
// FINAL REPORT
// ================================================

alert(
    "SCRIPTS PROCESSED\n\n" +
    "Valid Scripts : " + total +
    "\nSuccess       : " + success +
    "\nFailed        : " + failed
);

})();
