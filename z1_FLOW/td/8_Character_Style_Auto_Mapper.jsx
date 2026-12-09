#target "InDesign"

(function () {

// =========================================================
// CHECK DOCUMENT
// =========================================================

if (app.documents.length === 0) {
    alert("Please open an InDesign document.");
    return;
}

var doc = app.activeDocument;
var indesignFileName = doc.name;

// =========================================================
// FIND 13-DIGIT NUMBER IN FILE NAME
// =========================================================

var isbnMatch = indesignFileName.match(/\d{13}/);

if (!isbnMatch) {
    alert(
        "13-digit number not found in InDesign file name.\n\n" +
        "File:\n" +
        indesignFileName +
        "\n\nScript stopped."
    );
    return;
}

var isbn13 = isbnMatch[0];

// =========================================================
// STYLEMAP ROOT
// =========================================================

var styleMapRoot = new Folder(
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
);

if (!styleMapRoot.exists) {
    alert(
        "STYLEMAP folder not found:\n\n" +
        styleMapRoot.fsName +
        "\n\nScript stopped."
    );
    return;
}

// =========================================================
// ISBN FOLDER
// =========================================================

var isbnFolder = new Folder(
    styleMapRoot.fsName + "/" + isbn13
);

if (!isbnFolder.exists) {
    alert(
        "Matching STYLEMAP folder not found.\n\n" +
        "13-digit number:\n" +
        isbn13 +
        "\n\nExpected folder:\n" +
        isbnFolder.fsName +
        "\n\nScript stopped."
    );
    return;
}

// =========================================================
// MAPPING FILE
// =========================================================

var file = new File(
    isbnFolder.fsName + "/charector style changer.txt"
);

if (!file.exists) {
    alert(
        "Style Mapping File not found.\n\n" +
        "Expected file:\n" +
        file.fsName +
        "\n\nScript stopped."
    );
    return;
}

// =========================================================
// LOG FILE
// =========================================================

var logFile;

try {
    logFile = new File(
        doc.filePath + "/StyleErrorLog.txt"
    );
}
catch (e) {
    alert(
        "Unable to determine the InDesign document folder.\n\n" +
        "Please save the InDesign document first."
    );
    return;
}

// =========================================================
// LOG BUFFER
// =========================================================

var logBuffer = [];

function addLog(message) {
    logBuffer.push(message);

    // Flush periodically so memory does not grow forever.
    if (logBuffer.length >= 500) {
        flushLog();
    }
}

function flushLog() {

    if (logBuffer.length === 0) {
        return;
    }

    try {

        if (logFile.open("a")) {

            for (var i = 0; i < logBuffer.length; i++) {
                logFile.writeln(logBuffer[i]);
            }

            logFile.close();

        }

        logBuffer = [];

    }
    catch (e) {
        $.writeln("Log error: " + e);
    }
}

// =========================================================
// CREATE LOG
// =========================================================

try {

    if (logFile.open("w")) {

        logFile.writeln("Style Change Log");
        logFile.writeln("----------------");
        logFile.writeln(
            "InDesign File : " +
            indesignFileName
        );
        logFile.writeln(
            "13-Digit Number : " +
            isbn13
        );
        logFile.writeln(
            "Mapping Folder : " +
            isbnFolder.fsName
        );
        logFile.writeln(
            "Mapping File : " +
            file.fsName
        );
        logFile.writeln("");

        logFile.close();

    }

}
catch (e) {

    alert(
        "Unable to create log file:\n\n" +
        logFile.fsName +
        "\n\n" +
        e
    );

    return;
}

// =========================================================
// READ MAPPING FILE
// =========================================================

file.encoding = "UTF-8";

if (!file.open("r")) {

    alert(
        "Cannot open mapping file:\n\n" +
        file.fsName
    );

    addLog(
        "Unable to open mapping file : " +
        file.fsName
    );

    flushLog();
    return;
}

var content = file.read();

file.close();

content = content.replace(/\r\n/g, "\n");
content = content.replace(/\r/g, "\n");

var lines = content.split("\n");

// =========================================================
// READ MAPPINGS
// =========================================================

var mappings = {};
var currentParaStyle = null;

for (var i = 0; i < lines.length; i++) {

    var line = lines[i].replace(
        /^\s+|\s+$/g,
        ""
    );

    if (line === "") {
        continue;
    }

    if (line.charAt(0) === "#") {
        continue;
    }

    // -----------------------------------------------------
    // Paragraph style
    // -----------------------------------------------------

    if (line.indexOf("|") === -1) {

        currentParaStyle = line;

        if (!mappings[currentParaStyle]) {
            mappings[currentParaStyle] = {};
        }

        continue;
    }

    // -----------------------------------------------------
    // Character mapping
    // -----------------------------------------------------

    if (currentParaStyle !== null) {

        var parts = line.split("|");

        if (parts.length >= 2) {

            var oldStyle =
                parts[0].replace(
                    /^\s+|\s+$/g,
                    ""
                );

            var newStyle =
                parts[1].replace(
                    /^\s+|\s+$/g,
                    ""
                );

            mappings[currentParaStyle][oldStyle] =
                newStyle;

        }
        else {

            addLog(
                "Invalid mapping line : " +
                line
            );

        }

    }
    else {

        addLog(
            "Mapping found before paragraph style : " +
            line
        );

    }
}

// =========================================================
// CHARACTER STYLE CACHE
// =========================================================

var characterStyleCache = {};

function getCharacterStyle(styleName) {

    if (characterStyleCache[styleName] !== undefined) {
        return characterStyleCache[styleName];
    }

    try {

        var style =
            doc.characterStyles.itemByName(
                styleName
            );

        if (style.isValid) {

            characterStyleCache[styleName] = style;
            return style;

        }

    }
    catch (e) {}

    characterStyleCache[styleName] = null;

    return null;
}

// =========================================================
// NONE STYLE
// =========================================================

var noneStyle = null;

try {

    noneStyle =
        doc.characterStyles.itemByName("[None]");

}
catch (e) {

    noneStyle = null;

}

// =========================================================
// COUNTERS
// =========================================================

var paragraphCount = 0;
var overridesCleared = 0;
var characterStylesChanged = 0;
var changedToNone = 0;
var missingStyles = 0;
var errors = 0;

// =========================================================
// PROGRESS WINDOW
// =========================================================

var progressWindow = new Window(
    "palette",
    "Style Mapping"
);

progressWindow.orientation = "column";
progressWindow.alignChildren = ["fill", "top"];

var statusText = progressWindow.add(
    "statictext",
    undefined,
    "Preparing..."
);

var progressBar = progressWindow.add(
    "progressbar",
    undefined,
    0,
    100
);

progressBar.preferredSize.width = 400;

var stopButton = progressWindow.add(
    "button",
    undefined,
    "Stop"
);

var stopped = false;

stopButton.onClick = function () {
    stopped = true;
    stopButton.enabled = false;
    statusText.text = "Stopping safely...";
};

progressWindow.show();

// =========================================================
// COUNT TOTAL STORIES/PARAGRAPHS
// =========================================================

var totalParagraphs = 0;

for (var ts = 0; ts < doc.stories.length; ts++) {

    if (stopped) {
        break;
    }

    try {

        var storyForCount = doc.stories[ts];

        for (
            var tp = 0;
            tp < storyForCount.paragraphs.length;
            tp++
        ) {

            var countPara =
                storyForCount.paragraphs[tp];

            var countStyle = "";

            try {

                countStyle =
                    countPara.appliedParagraphStyle.name;

            }
            catch (e) {
                continue;
            }

            if (mappings[countStyle]) {
                totalParagraphs++;
            }
        }

    }
    catch (e) {}

}

if (totalParagraphs === 0) {

    progressWindow.close();

    alert(
        "No matching paragraph styles were found.\n\n" +
        "Nothing was changed."
    );

    return;
}

// =========================================================
// PROCESS STORIES
// =========================================================

var processedParagraphs = 0;

for (
    var s = 0;
    s < doc.stories.length;
    s++
) {

    if (stopped) {
        break;
    }

    var story = doc.stories[s];

    var paragraphs;

    try {
        paragraphs = story.paragraphs;
    }
    catch (e) {
        addLog(
            "Could not access story paragraphs : " +
            e
        );
        errors++;
        continue;
    }

    for (
        var p = 0;
        p < paragraphs.length;
        p++
    ) {

        if (stopped) {
            break;
        }

        var para = paragraphs[p];

        var paraStyleName = "";

        try {

            paraStyleName =
                para.appliedParagraphStyle.name;

        }
        catch (e) {
            continue;
        }

        // -------------------------------------------------
        // Only mapped paragraph styles
        // -------------------------------------------------

        if (!mappings[paraStyleName]) {
            continue;
        }

        paragraphCount++;
        processedParagraphs++;

        // -------------------------------------------------
        // Update progress
        // -------------------------------------------------

        var percent =
            Math.round(
                (processedParagraphs /
                    totalParagraphs) * 100
            );

        progressBar.value = percent;

        statusText.text =
            "Processing: " +
            paraStyleName +
            " (" +
            processedParagraphs +
            "/" +
            totalParagraphs +
            ")";

        progressWindow.update();

        // =================================================
        // STEP 1
        // CLEAR PARAGRAPH OVERRIDES
        // =================================================

        try {

            var paraStyle =
                doc.paragraphStyles.itemByName(
                    paraStyleName
                );

            if (paraStyle.isValid) {

                para.applyParagraphStyle(
                    paraStyle,
                    true
                );

                overridesCleared++;
            }

        }
        catch (e) {

            errors++;

            addLog(
                "Could not clear overrides for : " +
                paraStyleName +
                " | Error : " +
                e
            );

        }

        // =================================================
        // STEP 2
        // CHARACTER STYLE MAPPING
        //
        // Use FIND/CHANGE instead of examining every
        // character individually.
        // =================================================

        var styleMap =
            mappings[paraStyleName];

        for (
            var oldStyleName in styleMap
        ) {

            if (stopped) {
                break;
            }

            var newStyleName =
                styleMap[oldStyleName];

            var oldStyle =
                getCharacterStyle(
                    oldStyleName
                );

            if (oldStyle === null) {

                missingStyles++;

                addLog(
                    "Character style not found : " +
                    oldStyleName +
                    " | Paragraph Style : " +
                    paraStyleName
                );

                continue;
            }

            var destinationStyle = null;

            if (
                newStyleName === "[None]"
            ) {

                destinationStyle = noneStyle;

                if (destinationStyle === null) {

                    errors++;

                    addLog(
                        "Could not find [None] character style."
                    );

                    continue;
                }

            }
            else {

                destinationStyle =
                    getCharacterStyle(
                        newStyleName
                    );

                if (
                    destinationStyle === null
                ) {

                    missingStyles++;

                    addLog(
                        "Character style not found : " +
                        newStyleName +
                        " | Paragraph Style : " +
                        paraStyleName
                    );

                    continue;
                }
            }

            // ------------------------------------------------
            // Restrict find/change to current paragraph
            // ------------------------------------------------

            try {

                app.findTextPreferences =
                    NothingEnum.nothing;

                app.changeTextPreferences =
                    NothingEnum.nothing;

                app.findTextPreferences
                    .appliedCharacterStyle =
                    oldStyle;

                app.changeTextPreferences
                    .appliedCharacterStyle =
                    destinationStyle;

                var changed =
                    para.changeText();

                if (changed && changed.length) {

                    characterStylesChanged +=
                        changed.length;

                    if (
                        newStyleName === "[None]"
                    ) {

                        changedToNone +=
                            changed.length;
                    }

                    addLog(
                        "Character style changed : " +
                        paraStyleName +
                        " | " +
                        oldStyleName +
                        " -> " +
                        newStyleName +
                        " | Count : " +
                        changed.length
                    );
                }

            }
            catch (e) {

                errors++;

                addLog(
                    "Find/change error : " +
                    paraStyleName +
                    " | " +
                    oldStyleName +
                    " -> " +
                    newStyleName +
                    " | Error : " +
                    e
                );

            }

            // ------------------------------------------------
            // Reset preferences immediately
            // ------------------------------------------------

            app.findTextPreferences =
                NothingEnum.nothing;

            app.changeTextPreferences =
                NothingEnum.nothing;
        }

    }
}

// =========================================================
// RESET FIND/CHANGE
// =========================================================

app.findTextPreferences =
    NothingEnum.nothing;

app.changeTextPreferences =
    NothingEnum.nothing;

// =========================================================
// IMPORTANT:
// DO NOT AUTOMATICALLY DELETE OVERSET TEXT
//
// The original script could delete real content from
// an overset story.
// =========================================================

var oversetStories = 0;

for (
    var os = 0;
    os < doc.stories.length;
    os++
) {

    try {

        if (doc.stories[os].overflows) {
            oversetStories++;
        }

    }
    catch (e) {}

}

// =========================================================
// FINISH LOG
// =========================================================

if (stopped) {

    addLog("");
    addLog("PROCESS STOPPED BY USER.");

}
else {

    addLog("");
    addLog("Completed successfully.");

}

addLog(
    "Paragraphs processed : " +
    paragraphCount
);

addLog(
    "All overrides cleared : " +
    overridesCleared
);

addLog(
    "Character styles changed : " +
    characterStylesChanged
);

addLog(
    "Changed to [None] : " +
    changedToNone
);

addLog(
    "Overset stories : " +
    oversetStories
);

addLog(
    "Missing character styles : " +
    missingStyles
);

addLog(
    "Errors : " +
    errors
);

flushLog();

// =========================================================
// CLOSE PROGRESS WINDOW
// =========================================================

progressWindow.close();

// =========================================================
// RESULT
// =========================================================

var result =
    (stopped
        ? "PROCESS STOPPED.\n\n"
        : "Completed successfully.\n\n") +

    "InDesign File:\n" +
    indesignFileName +

    "\n\n13-Digit Number:\n" +
    isbn13 +

    "\n\nMapping File:\n" +
    file.fsName +

    "\n\nParagraphs processed: " +
    paragraphCount +

    "\nAll overrides cleared: " +
    overridesCleared +

    "\nCharacter styles changed: " +
    characterStylesChanged +

    "\nChanged to [None]: " +
    changedToNone +

    "\nOverset stories: " +
    oversetStories +

    "\nMissing character styles: " +
    missingStyles +

    "\nErrors: " +
    errors +

    "\n\nAutomatic overset deletion:\nDISABLED" +

    "\n\nLog File:\n" +
    logFile.fsName;

alert(result);

})();