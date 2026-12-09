
#target "InDesign"

//==================================================
// CHECK DOCUMENT
//==================================================

if (app.documents.length == 0) {
    alert("Please open an InDesign document.");
    exit();
}

var doc = app.activeDocument;


//==================================================
// FILE INFORMATION
//==================================================

var indesignFileName = doc.name;
var indesignFile = doc.fullName;
var indesignFolder = indesignFile.parent;


//==================================================
// LOG FILE
//==================================================

var logFileName =
    indesignFileName.replace(/\.indd$/i, "") +
    "_LOG.txt";

var logFile = new File(
    indesignFolder.fsName + "/" + logFileName
);


function writeLog(text) {

    try {

        logFile.encoding = "UTF-8";

        if (logFile.open("a")) {
            logFile.writeln(text);
            logFile.close();
        }

    } catch (e) {

        try {
            logFile.close();
        } catch (ignore) {}

    }
}


//==================================================
// START LOG
//==================================================

writeLog("");
writeLog("==================================================");
writeLog("INDESIGN STYLEMAP SCRIPT LOG");
writeLog("==================================================");
writeLog("Date: " + new Date());
writeLog("InDesign File: " + indesignFileName);
writeLog("InDesign Location: " + indesignFolder.fsName);
writeLog("");


//==================================================
// FIND ISBN
//==================================================

var isbnMatch = indesignFileName.match(/\d{13}/);

if (!isbnMatch) {

    writeLog("ERROR: 13-digit number not found.");

    alert(
        "13-digit number not found in InDesign file name.\n\n" +
        indesignFileName
    );

    exit();
}

var isbn13 = isbnMatch[0];

writeLog("ISBN: " + isbn13);


//==================================================
// STYLEMAP ROOT
//==================================================

var styleMapRoot = new Folder(
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
);

if (!styleMapRoot.exists) {

    writeLog("ERROR: STYLEMAP folder not found.");

    alert(
        "STYLEMAP folder not found:\n\n" +
        styleMapRoot.fsName
    );

    exit();
}


//==================================================
// ISBN FOLDER
//==================================================

var isbnFolder = new Folder(
    styleMapRoot.fsName + "/" + isbn13
);

if (!isbnFolder.exists) {

    writeLog("ERROR: ISBN folder not found.");

    alert(
        "ISBN folder not found:\n\n" +
        isbnFolder.fsName
    );

    exit();
}


//==================================================
// MAPPING FILE
//==================================================

var mapFile = new File(
    isbnFolder.fsName + "/FIG_TABLE_Space.txt"
);

if (!mapFile.exists) {

    writeLog("ERROR: Mapping file not found.");

    alert(
        "Mapping file not found:\n\n" +
        mapFile.fsName
    );

    exit();
}


//==================================================
// READ MAPPING FILE
//==================================================

mapFile.encoding = "UTF-8";

if (!mapFile.open("r")) {

    writeLog("ERROR: Cannot open mapping file.");

    alert(
        "Cannot open mapping file:\n\n" +
        mapFile.fsName
    );

    exit();
}

var data = mapFile.read();

mapFile.close();


//==================================================
// PARSE RULES
//
// 4 columns:
// ParentStyle|NextStyle|Find|Replace
//
// 5 columns:
// ParentStyle|NextStyle|Find|Replace|CharacterStyle
//==================================================

var lines = data.split(/\r?\n/);
var rules = [];

for (var i = 0; i < lines.length; i++) {

    var line = lines[i].replace(/^\s+|\s+$/g, "");

    if (line == "") {
        continue;
    }

    if (line.charAt(0) == "#") {
        continue;
    }

    var parts = line.split("|");

    if (parts.length != 4 && parts.length != 5) {

        writeLog("INVALID RULE: " + line);

        continue;
    }

    var rule = {

        parentStyle:
            parts[0].replace(/^\s+|\s+$/g, ""),

        nextParentStyle:
            parts[1].replace(/^\s+|\s+$/g, ""),

        removeText:
            parts[2].replace(/^\s+|\s+$/g, ""),

        replaceText:
            parts[3].replace(/^\s+|\s+$/g, ""),

        characterStyle: ""
    };

    if (parts.length == 5) {

        rule.characterStyle =
            parts[4].replace(/^\s+|\s+$/g, "");
    }

    rules.push(rule);
}

writeLog("Rules Loaded: " + rules.length);
writeLog("");


//==================================================
// FIND TEXT CONVERSION
//==================================================

function convertFindText(value) {

    var v = value
        .replace(/^\s+|\s+$/g, "")
        .toLowerCase();

    if (v == "line space") {
        return "^p";
    }

    if (v == "paragraph return") {
        return "^p";
    }

    if (
        v == "line break" ||
        v == "forced line break"
    ) {
        return "^n";
    }

    if (v == "tab") {
        return "^t";
    }

    if (v == "space" || v == "single space") {
        return " ";
    }

    if (v == "en space") {
        return "\u2002";
    }

    if (v == "em space") {
        return "\u2003";
    }

    if (v == "thin space") {
        return "\u2009";
    }

    if (v == "hair space") {
        return "\u200A";
    }

    return value;
}


//==================================================
// GET CHARACTER STYLE
//==================================================

function getCharacterStyle(styleName) {

    if (!styleName || styleName == "") {
        return null;
    }

    try {

        var style =
            doc.characterStyles.itemByName(styleName);

        if (style.isValid) {
            return style;
        }

    } catch (e) {}

    return null;
}


//==================================================
// REPLACE TEXT
//==================================================

function replaceSpecialText(paragraph, rule) {

    var replaceType =
        rule.replaceText
            .replace(/^\s+|\s+$/g, "")
            .toLowerCase();


    //--------------------------------------------------
    // GET REPLACEMENT TEXT
    //--------------------------------------------------

    var changeTo = "";

    if (replaceType == "en space") {

        changeTo = "\u2002";

    }
    else if (replaceType == "em space") {

        changeTo = "\u2003";

    }
    else if (replaceType == "thin space") {

        changeTo = "\u2009";

    }
    else if (replaceType == "hair space") {

        changeTo = "\u200A";

    }
    else if (
        replaceType == "single space" ||
        replaceType == "space"
    ) {

        changeTo = " ";

    }
    else {

        changeTo = rule.replaceText;
    }


    //--------------------------------------------------
    // GET CHARACTER STYLE
    //--------------------------------------------------

    var charStyle = null;

    if (rule.characterStyle != "") {

        charStyle =
            getCharacterStyle(rule.characterStyle);

        if (charStyle == null) {

            writeLog(
                "CHARACTER STYLE NOT FOUND: " +
                rule.characterStyle
            );
        }
    }


    //--------------------------------------------------
    // FIND TEXT
    //--------------------------------------------------

    var findWhat =
        convertFindText(rule.removeText);

    app.findTextPreferences =
        NothingEnum.nothing;

    app.changeTextPreferences =
        NothingEnum.nothing;

    app.findTextPreferences.findWhat =
        findWhat;

    var foundItems = [];

    try {

        foundItems = paragraph.findText();

    }
    catch (e) {

        writeLog("FIND ERROR: " + e);

        app.findTextPreferences =
            NothingEnum.nothing;

        app.changeTextPreferences =
            NothingEnum.nothing;

        return 0;
    }


    //--------------------------------------------------
    // REPLACE TEXT AND APPLY CHARACTER STYLE
    //--------------------------------------------------

    var changed = 0;

    if (foundItems.length > 0) {

        for (
            var x = foundItems.length - 1;
            x >= 0;
            x--
        ) {

            try {

                var match = foundItems[x];

                var startPoint =
                    match.insertionPoints[0].index;

                match.contents = changeTo;

                if (charStyle != null && changeTo.length > 0) {

                    var replacementText =
                        paragraph.characters.itemByRange(
                            startPoint,
                            startPoint + changeTo.length - 1
                        );

                    replacementText.appliedCharacterStyle =
                        charStyle;

                    writeLog(
                        "CHARACTER STYLE APPLIED: " +
                        rule.characterStyle
                    );
                }

                changed++;

            }
            catch (e) {

                writeLog(
                    "REPLACEMENT / CHARACTER STYLE ERROR: " + e
                );

            }
        }
    }


    //--------------------------------------------------
    // CLEAR FIND/CHANGE PREFERENCES
    //--------------------------------------------------

    app.findTextPreferences =
        NothingEnum.nothing;

    app.changeTextPreferences =
        NothingEnum.nothing;

    return changed;
}


//==================================================
// GET STORIES
//==================================================

var stories =
    doc.stories.everyItem().getElements();


//==================================================
// COUNTERS
//==================================================

var matchedRuleCount = 0;
var changedCount = 0;
var errorCount = 0;


//==================================================
// PROCESS STORIES
// RESTART PAIR CHECKING AFTER UNRELATED PARAGRAPHS
//==================================================

for (var s = 0; s < stories.length; s++) {

    var story = stories[s];

    writeLog("");
    writeLog("PROCESSING STORY: " + (s + 1));

    var p = 0;

    while (true) {

        try {

            //--------------------------------------------------
            // REFRESH PARAGRAPH COLLECTION
            //--------------------------------------------------

            var paragraphs =
                story.paragraphs.everyItem().getElements();

            if (p >= paragraphs.length - 1) {
                break;
            }

            var parentParagraph =
                paragraphs[p];

            var nextParagraph =
                paragraphs[p + 1];


            //--------------------------------------------------
            // GET PARAGRAPH STYLES
            //--------------------------------------------------

            var parentStyle =
                parentParagraph.appliedParagraphStyle.name;

            var nextParentStyle =
                nextParagraph.appliedParagraphStyle.name;


            //--------------------------------------------------
            // CHECK MAPPING RULES
            //--------------------------------------------------

            var ruleMatched = false;

            for (var r = 0; r < rules.length; r++) {

                var rule = rules[r];

                if (
                    parentStyle == rule.parentStyle &&
                    nextParentStyle == rule.nextParentStyle
                ) {

                    matchedRuleCount++;

                    ruleMatched = true;


                    //--------------------------------------------------
                    // LOG MATCH
                    //--------------------------------------------------

                    writeLog(
                        "MATCHED RULE" +
                        " | Story: " + (s + 1) +
                        " | Paragraph: " + (p + 1) +
                        " | Style: " + parentStyle +
                        " | Next Style: " + nextParentStyle +
                        " | Find: [" + rule.removeText + "]" +
                        " | Replace: [" + rule.replaceText + "]" +
                        " | Character Style: [" +
                        rule.characterStyle + "]"
                    );


                    //--------------------------------------------------
                    // APPLY REPLACEMENT
                    //--------------------------------------------------

                    var count =
                        replaceSpecialText(
                            parentParagraph,
                            rule
                        );

                    changedCount += count;

                    writeLog(
                        "CHANGED: " +
                        count +
                        " occurrence(s)"
                    );


                    //--------------------------------------------------
                    // FIRST MATCHING RULE ONLY
                    //--------------------------------------------------

                    break;
                }
            }


            //--------------------------------------------------
            // MOVE TO NEXT PARAGRAPH
            //--------------------------------------------------

            if (ruleMatched) {

                // Two paragraphs have become one.
                // The next original paragraph now occupies
                // the following position.

                p++;

                writeLog(
                    "MERGED. CONTINUING AT PARAGRAPH: " +
                    (p + 1)
                );

            }
            else {

                // No matching rule.
                // Move one paragraph forward and restart
                // checking from the next adjacent pair.

                p++;

                writeLog(
                    "NO MATCH. RESTART CHECK AT PARAGRAPH: " +
                    (p + 1)
                );
            }

        }
        catch (e) {

            errorCount++;

            writeLog(
                "STORY PROCESSING ERROR: " + e
            );

            // Continue with the next paragraph.

            p++;
        }
    }
}


//==================================================
// CLEAR FIND/CHANGE PREFERENCES
//==================================================

app.findTextPreferences =
    NothingEnum.nothing;

app.changeTextPreferences =
    NothingEnum.nothing;


//==================================================
// FINAL LOG
//==================================================

writeLog("");

writeLog("==================================================");
writeLog("COMPLETED");
writeLog("==================================================");

writeLog("InDesign File: " + indesignFileName);

writeLog("ISBN: " + isbn13);

writeLog("Mapping File: " + mapFile.fsName);

writeLog("Rules Loaded: " + rules.length);

writeLog("Matched Rules: " + matchedRuleCount);

writeLog("Text Changes Made: " + changedCount);

writeLog("Errors: " + errorCount);

writeLog("Log File: " + logFile.fsName);

writeLog("==================================================");

writeLog("");


//==================================================
// COMPLETION MESSAGE
//==================================================

alert(
    "Completed\n\n" +
    "Rules Loaded: " + rules.length + "\n" +
    "Matched Rules: " + matchedRuleCount + "\n" +
    "Text Changes Made: " + changedCount + "\n" +
    "Errors: " + errorCount
);
