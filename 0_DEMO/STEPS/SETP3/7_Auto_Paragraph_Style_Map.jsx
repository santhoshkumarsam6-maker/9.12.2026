#target "InDesign"

if (app.documents.length == 0) {
    alert("Please open an InDesign document.");
    exit();
}

var doc = app.activeDocument;


//--------------------------------------------------
// Helpers
//--------------------------------------------------

function trim(s) {
    return s.replace(/^\s+|\s+$/g, "");
}


//--------------------------------------------------
// Get InDesign File Name
//--------------------------------------------------

var indesignFileName = doc.name;


//--------------------------------------------------
// Find 13-Digit Number Anywhere in File Name
//--------------------------------------------------

var isbnMatch = indesignFileName.match(/\d{13}/);

if (!isbnMatch) {
    alert(
        "13-digit number not found in InDesign file name.\n\n" +
        "File:\n" + indesignFileName +
        "\n\nScript stopped."
    );
    exit();
}

var isbn13 = isbnMatch[0];


//--------------------------------------------------
// STYLEMAP Root Folder
//--------------------------------------------------

var styleMapRoot = new Folder(
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
);

if (!styleMapRoot.exists) {
    alert(
        "STYLEMAP folder not found:\n\n" +
        styleMapRoot.fsName +
        "\n\nScript stopped."
    );
    exit();
}


//--------------------------------------------------
// Find Matching 13-Digit Folder
//--------------------------------------------------

var isbnFolder = new Folder(styleMapRoot.fsName + "/" + isbn13);

if (!isbnFolder.exists) {
    alert(
        "Matching STYLEMAP folder not found.\n\n" +
        "13-digit number:\n" + isbn13 +
        "\n\nExpected folder:\n" + isbnFolder.fsName +
        "\n\nScript stopped."
    );
    exit();
}


//--------------------------------------------------
// Find staghead.txt Automatically
//--------------------------------------------------

var mapFile = new File(isbnFolder.fsName + "/staghead.txt");

if (!mapFile.exists) {
    alert(
        "Style Mapping File not found.\n\n" +
        "13-digit number:\n" + isbn13 +
        "\n\nExpected file:\n" + mapFile.fsName +
        "\n\nScript stopped."
    );
    exit();
}


//--------------------------------------------------
// Log File in Same Folder as INDD
//--------------------------------------------------

var logFile = new File(doc.filePath + "/StyleErrorLog.txt");

function writeLog(message) {
    if (logFile.open("a")) {
        logFile.writeln(message);
        logFile.close();
    }
}

if (logFile.open("w")) {
    logFile.writeln("Style Change Log");
    logFile.writeln("----------------");
    logFile.writeln("InDesign File : " + indesignFileName);
    logFile.writeln("13-Digit Number : " + isbn13);
    logFile.writeln("Mapping Folder : " + isbnFolder.fsName);
    logFile.writeln("Mapping File : " + mapFile.fsName);
    logFile.writeln("");
    logFile.close();
}


//--------------------------------------------------
// Read Mapping File
//--------------------------------------------------

mapFile.encoding = "UTF-8";

if (!mapFile.open("r")) {
    alert(
        "Unable to open Style Mapping File:\n\n" +
        mapFile.fsName +
        "\n\nScript stopped."
    );
    writeLog("Unable to open mapping file : " + mapFile.fsName);
    exit();
}

var data = mapFile.read();
mapFile.close();

// Remove BOM if present
data = data.replace(/^\uFEFF/, "");


//--------------------------------------------------
// Parse Mapping File
//
// [BELOW STYLE]
//   Parent|Current|Change
//   -> paragraph "Current" that comes BELOW paragraph
//      "Parent" is changed to "Change"
//
// [ABOVE STYLE]
//   Target|Next|Change
//   -> paragraph "Target" that has paragraph "Next"
//      BELOW it is changed to "Change"
//
// Lines before any section header are treated as
// [BELOW STYLE] (old file format).
//--------------------------------------------------

var lines = data.split(/\r?\n/);

var belowRules = [];
var aboveRules = [];

var section = "BELOW";

for (var i = 0; i < lines.length; i++) {

    var line = trim(lines[i]);

    // Ignore blank lines
    if (line == "")
        continue;

    // Ignore comments
    if (line.charAt(0) == "#")
        continue;

    // Section header
    var sectionMatch = line.match(/^\[\s*(BELOW|ABOVE)\s*STYLE\s*\]$/i);

    if (sectionMatch) {
        section = sectionMatch[1].toUpperCase();
        continue;
    }

    var parts = line.split("|");

    if (parts.length == 3) {

        var rule = {
            first:  trim(parts[0]),
            second: trim(parts[1]),
            change: trim(parts[2])
        };

        if (section == "BELOW")
            belowRules.push(rule);
        else
            aboveRules.push(rule);

    }
    else {
        writeLog("Invalid mapping line : " + line);
    }
}

writeLog("Below rules loaded : " + belowRules.length);
writeLog("Above rules loaded : " + aboveRules.length);
writeLog("");


//--------------------------------------------------
// Paragraph Style Lookup (also finds styles in groups)
//--------------------------------------------------

var styleCache = {};

function findParagraphStyle(name) {

    if (styleCache.hasOwnProperty(name))
        return styleCache[name];

    var found = null;

    var s = doc.paragraphStyles.itemByName(name);

    if (s.isValid) {
        found = s;
    }
    else {
        var all = doc.allParagraphStyles;

        for (var a = 0; a < all.length; a++) {
            if (all[a].name == name) {
                found = all[a];
                break;
            }
        }
    }

    styleCache[name] = found;

    return found;
}


//--------------------------------------------------
// Apply Styles
//
// - Works story by story (so the last paragraph of one
//   story is never compared with the first of the next)
// - Matching uses the ORIGINAL style names, so one
//   change never cascades into the next rule
//--------------------------------------------------

var changedCount = 0;
var missingStyleCount = 0;
var checkedCount = 0;

var stories = doc.stories.everyItem().getElements();

for (var s = 0; s < stories.length; s++) {

    var paragraphs = stories[s].paragraphs.everyItem().getElements();

    checkedCount += paragraphs.length;

    if (paragraphs.length < 2)
        continue;

    // Snapshot of original style names
    var names = [];

    for (var n = 0; n < paragraphs.length; n++) {
        names.push(paragraphs[n].appliedParagraphStyle.name);
    }

    // Pending changes: index -> new style name
    var pending = {};
    var pendingInfo = {};


    for (var p = 1; p < paragraphs.length; p++) {

        var upperStyle = names[p - 1];
        var lowerStyle = names[p];


        // ---------- BELOW STYLE: change the lower paragraph ----------

        for (var r = 0; r < belowRules.length; r++) {

            if (upperStyle == belowRules[r].first &&
                lowerStyle == belowRules[r].second) {

                if (pending.hasOwnProperty(p)) {
                    writeLog(
                        "Conflict (skipped) : paragraph already set -> " +
                        pending[p] + " | BELOW rule : " +
                        upperStyle + " + " + lowerStyle +
                        " -> " + belowRules[r].change
                    );
                }
                else {
                    pending[p] = belowRules[r].change;
                    pendingInfo[p] =
                        "BELOW : " + upperStyle + " + " + lowerStyle;
                }

                break;
            }
        }


        // ---------- ABOVE STYLE: change the upper paragraph ----------

        for (var q = 0; q < aboveRules.length; q++) {

            if (upperStyle == aboveRules[q].first &&
                lowerStyle == aboveRules[q].second) {

                if (pending.hasOwnProperty(p - 1)) {
                    writeLog(
                        "Conflict (skipped) : paragraph already set -> " +
                        pending[p - 1] + " | ABOVE rule : " +
                        upperStyle + " + " + lowerStyle +
                        " -> " + aboveRules[q].change
                    );
                }
                else {
                    pending[p - 1] = aboveRules[q].change;
                    pendingInfo[p - 1] =
                        "ABOVE : " + upperStyle + " + " + lowerStyle;
                }

                break;
            }
        }
    }


    // Apply pending changes
    for (var idx in pending) {

        if (!pending.hasOwnProperty(idx))
            continue;

        var styleName = pending[idx];
        var targetStyle = findParagraphStyle(styleName);

        if (targetStyle) {

            try {
                paragraphs[idx].appliedParagraphStyle = targetStyle;

                changedCount++;

                writeLog(
                    "Applied (" + pendingInfo[idx] + ") : " +
                    names[idx] + " -> " + styleName
                );
            }
            catch (e) {
                writeLog(
                    "Error applying style : " + styleName +
                    " | " + e.message
                );
            }

        }
        else {

            missingStyleCount++;

            writeLog(
                "Missing Style : " + styleName +
                " | " + pendingInfo[idx]
            );
        }
    }
}


//--------------------------------------------------
// Completion Log
//--------------------------------------------------

writeLog("");

writeLog(
    "Completed. Paragraphs checked : " + checkedCount +
    " | Styles changed : " + changedCount +
    " | Missing styles : " + missingStyleCount
);


//--------------------------------------------------
// Completion Message
//--------------------------------------------------

alert(
    "Completed\n\n" +

    "InDesign File:\n" + indesignFileName +

    "\n\n13-Digit Number:\n" + isbn13 +

    "\n\nMapping File:\n" + mapFile.fsName +

    "\n\nStyles Changed: " + changedCount +

    "\nMissing Styles: " + missingStyleCount +

    "\n\nLog File:\n" + logFile.fsName
);
