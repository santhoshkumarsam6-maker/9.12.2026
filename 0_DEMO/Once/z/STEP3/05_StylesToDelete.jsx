
(function () {

    // =========================================================
    // CHECK DOCUMENT
    // =========================================================

    if (app.documents.length === 0) {
        alert("No InDesign document is open.");
        return;
    }

    var doc = app.activeDocument;

    if (!doc.saved) {
        alert("Please save the InDesign document first.");
        return;
    }

    // =========================================================
    // INPUT FILE PATH
    // =========================================================

    var inputFile = new File(
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Cleanup\\TEXT\\StylesToDelete.txt"
    );

    // =========================================================
    // LOG FILE - SAME FOLDER AS INDD
    // =========================================================

    var docFolder = doc.fullName.parent;

    var logFile = new File(
        docFolder.fsName + "/Used_Styles_Error_Log.txt"
    );

    // =========================================================
    // CHECK INPUT FILE
    // =========================================================

    if (!inputFile.exists) {
        alert(
            "StylesToDelete.txt not found.\n\n" +
            "Path:\n" +
            inputFile.fsName
        );
        return;
    }

    // =========================================================
    // OPEN LOG
    // =========================================================

    logFile.encoding = "UTF-8";

    if (!logFile.open("w")) {
        alert(
            "Cannot create log file:\n\n" +
            logFile.fsName
        );
        return;
    }

    function log(message) {
        $.writeln(message);
        logFile.writeln(message);
    }

    // =========================================================
    // READ INPUT FILE
    // =========================================================

    inputFile.encoding = "UTF-8";

    if (!inputFile.open("r")) {
        logFile.close();

        alert(
            "Cannot open StylesToDelete.txt."
        );

        return;
    }

    var content = inputFile.read();

    inputFile.close();

    // =========================================================
    // PARSE INPUT FILE
    // =========================================================

    var lines = content.split(/\r?\n/);

    var paragraphNames = [];
    var characterNames = [];

    var section = "";

    for (var i = 0; i < lines.length; i++) {

        var line = lines[i];

        // Remove BOM
        line = line.replace(/^\uFEFF/, "");

        // Trim spaces
        line = line.replace(/^\s+|\s+$/g, "");

        // Ignore blank lines
        if (line === "") {
            continue;
        }

        // Paragraph section
        if (line.toUpperCase() === "[PARAGRAPH STYLES]") {
            section = "paragraph";
            continue;
        }

        // Character section
        if (line.toUpperCase() === "[CHARACTER STYLES]") {
            section = "character";
            continue;
        }

        // Ignore comments
        if (line.charAt(0) === "#") {
            continue;
        }

        if (section === "paragraph") {
            paragraphNames.push(line);
        }

        if (section === "character") {
            characterNames.push(line);
        }
    }

    // =========================================================
    // FIND PARAGRAPH STYLE INCLUDING GROUPS
    // =========================================================

    function findParagraphStyle(container, styleName) {

        var styles;

        try {
            styles = container.paragraphStyles;
        } catch (e) {
            return null;
        }

        for (var i = 0; i < styles.length; i++) {

            try {

                if (styles[i].name === styleName) {
                    return styles[i];
                }

            } catch (e) {}
        }

        var groups;

        try {
            groups = container.paragraphStyleGroups;
        } catch (e) {
            return null;
        }

        for (var g = 0; g < groups.length; g++) {

            var result = findParagraphStyle(
                groups[g],
                styleName
            );

            if (result !== null) {
                return result;
            }
        }

        return null;
    }

    // =========================================================
    // FIND CHARACTER STYLE INCLUDING GROUPS
    // =========================================================

    function findCharacterStyle(container, styleName) {

        var styles;

        try {
            styles = container.characterStyles;
        } catch (e) {
            return null;
        }

        for (var i = 0; i < styles.length; i++) {

            try {

                if (styles[i].name === styleName) {
                    return styles[i];
                }

            } catch (e) {}
        }

        var groups;

        try {
            groups = container.characterStyleGroups;
        } catch (e) {
            return null;
        }

        for (var g = 0; g < groups.length; g++) {

            var result = findCharacterStyle(
                groups[g],
                styleName
            );

            if (result !== null) {
                return result;
            }
        }

        return null;
    }

    // =========================================================
    // CHECK PARAGRAPH STYLE USAGE
    // =========================================================

    function isParagraphStyleUsed(style) {

        app.findTextPreferences = NothingEnum.nothing;
        app.changeTextPreferences = NothingEnum.nothing;

        try {

            app.findTextPreferences.appliedParagraphStyle = style;

            var results = doc.findText();

            return results.length > 0;

        } finally {

            app.findTextPreferences = NothingEnum.nothing;
            app.changeTextPreferences = NothingEnum.nothing;
        }
    }

    // =========================================================
    // CHECK CHARACTER STYLE USAGE
    // =========================================================

    function isCharacterStyleUsed(style) {

        app.findTextPreferences = NothingEnum.nothing;
        app.changeTextPreferences = NothingEnum.nothing;

        try {

            app.findTextPreferences.appliedCharacterStyle = style;

            var results = doc.findText();

            return results.length > 0;

        } finally {

            app.findTextPreferences = NothingEnum.nothing;
            app.changeTextPreferences = NothingEnum.nothing;
        }
    }

    // =========================================================
    // PROCESS PARAGRAPH STYLE
    // =========================================================

    function processParagraphStyle(styleName) {

        var style = findParagraphStyle(
            doc,
            styleName
        );

        // Not found = ignore
        if (style === null) {
            return;
        }

        try {

            if (isParagraphStyleUsed(style)) {

                // ONLY USED STYLES ARE LOGGED
                log(
                    "ERROR | USED | Paragraph Style | " +
                    styleName
                );

                return;
            }

            // UNUSED = DELETE
            style.remove();

        } catch (e) {

            // Ignore non-used styles/errors
        }
    }

    // =========================================================
    // PROCESS CHARACTER STYLE
    // =========================================================

    function processCharacterStyle(styleName) {

        var style = findCharacterStyle(
            doc,
            styleName
        );

        // Not found = ignore
        if (style === null) {
            return;
        }

        try {

            if (isCharacterStyleUsed(style)) {

                // ONLY USED STYLES ARE LOGGED
                log(
                    "ERROR | USED | Character Style | " +
                    styleName
                );

                return;
            }

            // UNUSED = DELETE
            style.remove();

        } catch (e) {

            // Ignore non-used styles/errors
        }
    }

    // =========================================================
    // LOG HEADER
    // =========================================================

    log("==========================================");
    log("INDESIGN USED STYLE ERROR LOG");
    log("==========================================");
    log("Document : " + doc.name);
    log("Location : " + doc.fullName.fsName);
    log("Input    : " + inputFile.fsName);
    log("==========================================");
    log("");

    // =========================================================
    // PROCESS PARAGRAPH STYLES
    // =========================================================

    for (var i = 0; i < paragraphNames.length; i++) {

        processParagraphStyle(
            paragraphNames[i]
        );
    }

    // =========================================================
    // PROCESS CHARACTER STYLES
    // =========================================================

    for (var i = 0; i < characterNames.length; i++) {

        processCharacterStyle(
            characterNames[i]
        );
    }

    // =========================================================
    // RESET FIND/CHANGE
    // =========================================================

    app.findTextPreferences = NothingEnum.nothing;
    app.changeTextPreferences = NothingEnum.nothing;

    // =========================================================
    // CLOSE LOG
    // =========================================================

    log("");
    log("==========================================");
    log("PROCESS FINISHED");
    log("==========================================");

    logFile.close();
})();

// ===============================================
// InDesign JS
// SPACE CLEANUP
//
// 1. Remove NORMAL spaces BEFORE em space ( )
// 2. Remove NORMAL spaces AFTER em space ( )
// 3. Remove NORMAL spaces BEFORE en space ( )
// 4. Remove NORMAL spaces AFTER en space ( )
// 5. Remove spaces BEFORE TAB
// 6. Remove spaces AFTER TAB
// 7. Multiple normal spaces -> ONE space
// 8. Remove spaces at beginning of paragraph
//
// PRESERVES:
//     — Em Dash
//     – En Dash
//      Em Space (U+2003)
//      En Space (U+2002)
//     TAB
//
// Does NOT change text styles/formatting.
// Includes footnotes.
// ===============================================

if (app.documents.length == 0) {
    alert("No document is open.");
    exit();
}

var doc = app.activeDocument;

// -----------------------------------------------
// Clear GREP preferences
// -----------------------------------------------

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

// Include footnotes
app.findChangeGrepOptions.includeFootnotes = true;


// ===============================================
// 1. Remove NORMAL spaces BEFORE EM SPACE
//
// "hello [EM SPACE]world"
// -> "hello[EM SPACE]world"
//
// EM SPACE is preserved.
// ===============================================

app.findGrepPreferences.findWhat = " +\u2003";
app.changeGrepPreferences.changeTo = "\u2003";
doc.changeGrep();


// ===============================================
// 2. Remove NORMAL spaces AFTER EM SPACE
//
// "hello[EM SPACE] world"
// -> "hello[EM SPACE]world"
//
// EM SPACE is preserved.
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = "\u2003 +";
app.changeGrepPreferences.changeTo = "\u2003";
doc.changeGrep();


// ===============================================
// 3. Remove NORMAL spaces BEFORE EN SPACE
//
// "hello [EN SPACE]world"
// -> "hello[EN SPACE]world"
//
// EN SPACE is preserved.
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = " +\u2002";
app.changeGrepPreferences.changeTo = "\u2002";
doc.changeGrep();


// ===============================================
// 4. Remove NORMAL spaces AFTER EN SPACE
//
// "hello[EN SPACE] world"
// -> "hello[EN SPACE]world"
//
// EN SPACE is preserved.
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = "\u2002 +";
app.changeGrepPreferences.changeTo = "\u2002";
doc.changeGrep();


// ===============================================
// 5. Remove spaces BEFORE TAB
//
// "hello   [TAB]" -> "hello[TAB]"
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = " +\\t";
app.changeGrepPreferences.changeTo = "\\t";
doc.changeGrep();


// ===============================================
// 6. Remove spaces AFTER TAB
//
// "[TAB]   hello" -> "[TAB]hello"
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = "\\t +";
app.changeGrepPreferences.changeTo = "\\t";
doc.changeGrep();


// ===============================================
// 7. Multiple normal spaces -> ONE space
//
// "hello      world" -> "hello world"
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = " {2,}";
app.changeGrepPreferences.changeTo = " ";
doc.changeGrep();


// ===============================================
// 8. Remove normal spaces at BEGINNING
//    of paragraph
//
// "     hello" -> "hello"
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = "^ +";
app.changeGrepPreferences.changeTo = "";
doc.changeGrep();


// ===============================================
// Clear GREP preferences
// ===============================================

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;


app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;

app.findGrepPreferences.findWhat = "\\{\\|.+\\|\\}";

app.changeGrepPreferences.changeTo = "";

app.activeDocument.changeGrep();

app.findGrepPreferences = NothingEnum.nothing;
app.changeGrepPreferences = NothingEnum.nothing;



if (app.documents.length > 0) {

    var doc = app.activeDocument;

    app.findGrepPreferences = NothingEnum.nothing;
    app.changeGrepPreferences = NothingEnum.nothing;

    // Find blank paragraphs containing spaces or tabs
    app.findGrepPreferences.findWhat = "^[\\t ]*\\r";

    var found = doc.findGrep();

    // Process from bottom to top
    for (var i = found.length - 1; i >= 0; i--) {

        try {
            var blankParagraph = found[i].paragraphs[0];

            // Skip paragraphs inside table cells
            if (blankParagraph.parent instanceof Cell) {
                continue;
            }

            // Check the paragraph contents for a table
            if (blankParagraph.tables.length > 0) {
                continue;
            }

            // Remove the blank paragraph
            blankParagraph.remove();

        } catch (e) {
            // Skip anything that cannot be safely processed
        }
    }

    // Reset GREP preferences
    app.findGrepPreferences = NothingEnum.nothing;
    app.changeGrepPreferences = NothingEnum.nothing;


} else {
    alert("Please open an InDesign document first.");
}