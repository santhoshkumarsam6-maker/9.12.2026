#target "InDesign"

(function () {

    // =========================================================
    // CHECK DOCUMENT
    // =========================================================

    if (app.documents.length === 0) {

        alert("No InDesign document is open.");
        return;
    }

    var doc = app.activeDocument;


    // =========================================================
    // GET INDESIGN FILE NAME
    // =========================================================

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
            "\n\n" +
            "Script stopped."
        );

        return;
    }

    var isbn13 = isbnMatch[0];


    // =========================================================
    // STYLEMAP ROOT FOLDER
    // =========================================================

    var styleMapRoot = new Folder(
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
    );


    // =========================================================
    // CHECK STYLEMAP ROOT
    // =========================================================

    if (!styleMapRoot.exists) {

        alert(
            "STYLEMAP folder not found:\n\n" +
            styleMapRoot.fsName +
            "\n\n" +
            "Script stopped."
        );

        return;
    }


    // =========================================================
    // FIND ISBN FOLDER
    // =========================================================

    var isbnFolder = new Folder(
        styleMapRoot.fsName + "/" + isbn13
    );

    if (!isbnFolder.exists) {

        alert(
            "Matching STYLEMAP folder not found.\n\n" +
            "13-digit number:\n" +
            isbn13 +
            "\n\n" +
            "Expected folder:\n" +
            isbnFolder.fsName +
            "\n\n" +
            "Script stopped."
        );

        return;
    }


    // =========================================================
    // FIND TABLE FORMATTING TXT
    // =========================================================

    var txtFile = new File(
        isbnFolder.fsName + "/table properties.txt"
    );

    if (!txtFile.exists) {

        alert(
            "Table formatting file not found.\n\n" +
            "13-digit number:\n" +
            isbn13 +
            "\n\n" +
            "Expected file:\n" +
            txtFile.fsName +
            "\n\n" +
            "Script stopped."
        );

        return;
    }


    // =========================================================
    // LOG FILE
    // =========================================================

    var logFile;

    try {

        logFile = new File(
            doc.filePath + "/TableFormattingLog.txt"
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
    // WRITE LOG
    // =========================================================

    function writeLog(message) {

        try {

            if (logFile.open("a")) {

                logFile.writeln(message);
                logFile.close();

            }

        }
        catch (e) {

            $.writeln(
                "Log error: " + e
            );
        }
    }


    // =========================================================
    // CREATE / CLEAR LOG
    // =========================================================

    try {

        if (logFile.open("w")) {

            logFile.writeln("Table Formatting Log");
            logFile.writeln("--------------------");

            logFile.writeln(
                "InDesign File : " +
                indesignFileName
            );

            logFile.writeln(
                "13-Digit Number : " +
                isbn13
            );

            logFile.writeln(
                "STYLEMAP Folder : " +
                isbnFolder.fsName
            );

            logFile.writeln(
                "Mapping File : " +
                txtFile.fsName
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
    // READ TXT
    // =========================================================

    txtFile.encoding = "UTF-8";

    if (!txtFile.open("r")) {

        alert(
            "Cannot open table formatting file:\n\n" +
            txtFile.fsName
        );

        writeLog(
            "Unable to open mapping file : " +
            txtFile.fsName
        );

        return;
    }

    var txt = txtFile.read();

    txtFile.close();


    // =========================================================
    // NORMALIZE TEXT
    // =========================================================

    txt = txt.replace(/^\uFEFF/, "");
    txt = txt.replace(/\r\n/g, "\n");
    txt = txt.replace(/\r/g, "\n");

    var lines = txt.split("\n");


    // =========================================================
    // SETTINGS
    // =========================================================

    var tableStyleName = "";
    var headerCellStyleName = "";
    var firstCellStyleName = "";
    var middleCellStyleName = "";
    var footerCellStyleName = "";


    // =========================================================
    // PARSE TXT
    // =========================================================

    for (var i = 0; i < lines.length; i++) {

        var line = lines[i];

        line = line.replace(
            /^\s+|\s+$/g,
            ""
        );

        if (line === "") {
            continue;
        }

        if (line.charAt(0) === "#") {
            continue;
        }

        var p = line.indexOf("|");

        if (p < 0) {
            continue;
        }

        var key =
            line.substring(0, p);

        var value =
            line.substring(p + 1);

        key = key.replace(
            /^\s+|\s+$/g,
            ""
        );

        value = value.replace(
            /^\s+|\s+$/g,
            ""
        );

        key = key.toLowerCase();


        if (key === "table style") {

            tableStyleName = value;

        }
        else if (key === "header row cell") {

            headerCellStyleName = value;

        }
        else if (key === "first row cell") {

            firstCellStyleName = value;

        }
        else if (key === "middle row cell") {

            middleCellStyleName = value;

        }
        else if (key === "footer row cell") {

            footerCellStyleName = value;

        }
    }


    // =========================================================
    // CHECK TXT INPUT
    // =========================================================

    var inputError = "";

    if (tableStyleName === "") {

        inputError +=
            "Missing: table style\n";
    }

    if (headerCellStyleName === "") {

        inputError +=
            "Missing: header row Cell\n";
    }

    if (firstCellStyleName === "") {

        inputError +=
            "Missing: First row cell\n";
    }

    if (middleCellStyleName === "") {

        inputError +=
            "Missing: Middle row Cell\n";
    }

    if (footerCellStyleName === "") {

        inputError +=
            "Missing: Footer row Cell\n";
    }


    if (inputError !== "") {

        alert(
            "Invalid table formatting TXT file.\n\n" +
            inputError +
            "\nExpected format:\n\n" +
            "table style|Table Style 1\n" +
            "header row Cell|TCH\n" +
            "First row cell|TB FIRST\n" +
            "Middle row Cell|TB\n" +
            "Footer row Cell|TB LAST"
        );

        writeLog(
            "Invalid TXT format:\n" +
            inputError
        );

        return;
    }


    // =========================================================
    // GET STYLES
    // =========================================================

    var tableStyle =
        doc.tableStyles.itemByName(
            tableStyleName
        );

    var headerStyle =
        doc.cellStyles.itemByName(
            headerCellStyleName
        );

    var firstStyle =
        doc.cellStyles.itemByName(
            firstCellStyleName
        );

    var middleStyle =
        doc.cellStyles.itemByName(
            middleCellStyleName
        );

    var footerStyle =
        doc.cellStyles.itemByName(
            footerCellStyleName
        );


    // =========================================================
    // VALIDATE STYLES
    // =========================================================

    var styleError = "";

    if (!tableStyle.isValid) {

        styleError +=
            "Table Style not found: " +
            tableStyleName +
            "\n";
    }

    if (!headerStyle.isValid) {

        styleError +=
            "Cell Style not found: " +
            headerCellStyleName +
            "\n";
    }

    if (!firstStyle.isValid) {

        styleError +=
            "Cell Style not found: " +
            firstCellStyleName +
            "\n";
    }

    if (!middleStyle.isValid) {

        styleError +=
            "Cell Style not found: " +
            middleCellStyleName +
            "\n";
    }

    if (!footerStyle.isValid) {

        styleError +=
            "Cell Style not found: " +
            footerCellStyleName +
            "\n";
    }


    if (styleError !== "") {

        alert(
            "Style validation failed.\n\n" +
            styleError
        );

        writeLog(
            "STYLE VALIDATION ERROR"
        );

        writeLog(styleError);

        return;
    }


    // =========================================================
    // FIND ALL TABLES
    // =========================================================

    var tables = [];

    for (
        var s = 0;
        s < doc.stories.length;
        s++
    ) {

        var story = doc.stories[s];

        try {

            var storyTables =
                story.tables;

            for (
                var t = 0;
                t < storyTables.length;
                t++
            ) {

                tables.push(
                    storyTables[t]
                );
            }

        }
        catch (e) {

            writeLog(
                "Could not read tables from story " +
                s +
                " : " +
                e
            );
        }
    }


    // =========================================================
    // CHECK TABLES
    // =========================================================

    if (tables.length === 0) {

        alert(
            "No tables found in the InDesign document."
        );

        writeLog(
            "No tables found."
        );

        return;
    }


    // =========================================================
    // COUNTERS
    // =========================================================

    var tableCount = 0;

    var cellCount = 0;

    var overridesCleared = 0;

    var paragraphOverridesCleared = 0;

    var characterOverridesCleared = 0;

    var widthChanged = 0;

    var widthSkipped = 0;

    var rowHeightChanged = 0;

    var tableErrors = 0;


    // =========================================================
    // PROCESS ALL TABLES
    // =========================================================

    for (
        var x = 0;
        x < tables.length;
        x++
    ) {

        var tbl = tables[x];

        try {

            // =================================================
            // APPLY TABLE STYLE
            // =================================================

            tbl.appliedTableStyle =
                tableStyle;


            writeLog(
                "Table " +
                (x + 1) +
                " : Table style applied - " +
                tableStyleName
            );


            // =================================================
            // ROW COUNT
            // =================================================

            var rows = tbl.rows;

            var rowCount =
                rows.length;


            // =================================================
            // HEADER COUNT
            // =================================================

            var headerCount = 0;

            try {

                headerCount =
                    tbl.headerRowCount;

            }
            catch (headerError) {

                headerCount = 0;
            }


            // =================================================
            // FOOTER COUNT
            // =================================================

            var footerCount = 0;

            try {

                footerCount =
                    tbl.footerRowCount;

            }
            catch (footerError) {

                footerCount = 0;
            }


            // =================================================
            // APPLY CELL STYLES
            // =================================================

            for (
                var r = 0;
                r < rowCount;
                r++
            ) {

                var styleToApply = null;


                // ---------------------------------------------
                // HEADER
                // ---------------------------------------------

                if (
                    headerCount > 0 &&
                    r < headerCount
                ) {

                    styleToApply =
                        headerStyle;
                }


                // ---------------------------------------------
                // FOOTER
                // ---------------------------------------------

                else if (
                    footerCount > 0 &&
                    r >= rowCount - footerCount
                ) {

                    styleToApply =
                        footerStyle;
                }


                // ---------------------------------------------
                // FIRST NORMAL ROW
                // ---------------------------------------------

                else if (r === 0) {

                    styleToApply =
                        firstStyle;
                }


                // ---------------------------------------------
                // MIDDLE ROW
                // ---------------------------------------------

                else {

                    styleToApply =
                        middleStyle;
                }


                // ---------------------------------------------
                // APPLY TO CELLS
                // ---------------------------------------------

                var cells =
                    rows[r].cells;

                for (
                    var c = 0;
                    c < cells.length;
                    c++
                ) {

                    try {

                        cells[c].appliedCellStyle =
                            styleToApply;

                        cellCount++;

                    }
                    catch (cellError) {

                        writeLog(
                            "Table " +
                            (x + 1) +
                            " | Row " +
                            (r + 1) +
                            " | Cell " +
                            (c + 1) +
                            " | Cell style error: " +
                            cellError
                        );
                    }
                }
            }


            // =================================================
            // CLEAR ALL PARAGRAPH / CHARACTER OVERRIDES
            // IN THIS TABLE
            //
            // This explicitly processes every paragraph and
            // every character in every cell.
            //
            // No menu action or selection is used.
            //
            // Applied paragraph and character styles are
            // preserved.
            // =================================================

            try {

                var tableParagraphCount = 0;

                var tableCharacterCount = 0;


                for (
                    var or = 0;
                    or < rows.length;
                    or++
                ) {

                    var overrideCells =
                        rows[or].cells;


                    for (
                        var oc = 0;
                        oc < overrideCells.length;
                        oc++
                    ) {

                        try {

                            var overrideParagraphs =
                                overrideCells[oc].paragraphs;


                            for (
                                var op = 0;
                                op < overrideParagraphs.length;
                                op++
                            ) {

                                var overridePara =
                                    overrideParagraphs[op];


                                // ---------------------------------
                                // CLEAR PARAGRAPH OVERRIDES
                                // ---------------------------------

                                try {

                                    var currentParaStyle =
                                        overridePara.appliedParagraphStyle;


                                    if (
                                        currentParaStyle !== null &&
                                        currentParaStyle.isValid
                                    ) {

                                        overridePara.applyParagraphStyle(
                                            currentParaStyle,
                                            true
                                        );

                                        paragraphOverridesCleared++;
                                        tableParagraphCount++;
                                    }

                                }
                                catch (paragraphError) {

                                    writeLog(
                                        "Table " +
                                        (x + 1) +
                                        " | Row " +
                                        (or + 1) +
                                        " | Cell " +
                                        (oc + 1) +
                                        " | Paragraph " +
                                        (op + 1) +
                                        " | Paragraph override error: " +
                                        paragraphError
                                    );
                                }


                                // ---------------------------------
                                // CLEAR CHARACTER OVERRIDES
                                // ---------------------------------

                                try {

                                    var paraCharacters =
                                        overridePara.characters;


                                    for (
                                        var ch = 0;
                                        ch < paraCharacters.length;
                                        ch++
                                    ) {

                                        try {

                                            var character =
                                                paraCharacters[ch];


                                            var currentCharStyle =
                                                character.appliedCharacterStyle;


                                            if (
                                                currentCharStyle !== null &&
                                                currentCharStyle.isValid
                                            ) {

                                                character.applyCharacterStyle(
                                                    currentCharStyle,
                                                    true
                                                );

                                                characterOverridesCleared++;
                                                tableCharacterCount++;
                                            }

                                        }
                                        catch (characterError) {

                                            writeLog(
                                                "Table " +
                                                (x + 1) +
                                                " | Row " +
                                                (or + 1) +
                                                " | Cell " +
                                                (oc + 1) +
                                                " | Paragraph " +
                                                (op + 1) +
                                                " | Character " +
                                                (ch + 1) +
                                                " | Character override error: " +
                                                characterError
                                            );
                                        }
                                    }

                                }
                                catch (charactersError) {

                                    writeLog(
                                        "Table " +
                                        (x + 1) +
                                        " | Row " +
                                        (or + 1) +
                                        " | Cell " +
                                        (oc + 1) +
                                        " | Character processing error: " +
                                        charactersError
                                    );
                                }

                            }

                        }
                        catch (cellOverrideError) {

                            writeLog(
                                "Table " +
                                (x + 1) +
                                " | Row " +
                                (or + 1) +
                                " | Cell " +
                                (oc + 1) +
                                " | Override error: " +
                                cellOverrideError
                            );
                        }
                    }
                }


                overridesCleared++;


                writeLog(
                    "Table " +
                    (x + 1) +
                    " : All paragraph and character overrides cleared"
                );


                writeLog(
                    "Table " +
                    (x + 1) +
                    " : Paragraphs processed - " +
                    tableParagraphCount
                );


                writeLog(
                    "Table " +
                    (x + 1) +
                    " : Characters processed - " +
                    tableCharacterCount
                );

            }
            catch (overrideError) {

                writeLog(
                    "Table " +
                    (x + 1) +
                    " | Override clearing error: " +
                    overrideError
                );
            }


            // =================================================
            // ADJUST TABLE WIDTH TO PAGE MARGINS
            // =================================================

            try {

                var columns =
                    tbl.columns;

                if (columns.length === 0) {

                    widthSkipped++;

                }
                else {

                    var targetPage = null;


                    // -----------------------------------------
                    // FIND PAGE CONTAINING TABLE
                    // -----------------------------------------

                    try {

                        var parentTextFrame =
                            tbl.parentTextFrames[0];

                        if (
                            parentTextFrame !== null &&
                            parentTextFrame.isValid
                        ) {

                            targetPage =
                                parentTextFrame.parentPage;
                        }

                    }
                    catch (pageError) {

                        targetPage = null;
                    }


                    // -----------------------------------------
                    // FALLBACK TO FIRST PAGE
                    // -----------------------------------------

                    if (
                        targetPage === null ||
                        !targetPage.isValid
                    ) {

                        targetPage =
                            doc.pages[0];
                    }


                    // -----------------------------------------
                    // PAGE WIDTH
                    // -----------------------------------------

                    var pageBounds =
                        targetPage.bounds;

                    var pageWidth =
                        pageBounds[3] -
                        pageBounds[1];


                    // -----------------------------------------
                    // PAGE MARGINS
                    // -----------------------------------------

                    var mp =
                        targetPage.marginPreferences;


                    var targetWidth =
                        pageWidth -
                        mp.left -
                        mp.right;


                    // -----------------------------------------
                    // GET COLUMN WIDTHS
                    // -----------------------------------------

                    var widths = [];

                    var totalWidth = 0;

                    for (
                        var wc = 0;
                        wc < columns.length;
                        wc++
                    ) {

                        var w =
                            Number(
                                columns[wc].width
                            );

                        if (
                            isNaN(w) ||
                            w <= 0
                        ) {

                            w = 1;
                        }

                        widths[wc] = w;

                        totalWidth += w;
                    }


                    // -----------------------------------------
                    // SCALE COLUMNS
                    // -----------------------------------------

                    if (
                        totalWidth > 0 &&
                        targetWidth > 0
                    ) {

                        var scale =
                            targetWidth /
                            totalWidth;


                        for (
                            var sc = 0;
                            sc < columns.length;
                            sc++
                        ) {

                            columns[sc].width =
                                widths[sc] *
                                scale;
                        }

                        widthChanged++;

                    }
                    else {

                        widthSkipped++;
                    }
                }

            }
            catch (widthError) {

                widthSkipped++;

                writeLog(
                    "Table " +
                    (x + 1) +
                    " | Width adjustment error: " +
                    widthError
                );
            }


            // =================================================
            // SET ROW HEIGHT = AUTO
            // =================================================

            for (
                var ar = 0;
                ar < tbl.rows.length;
                ar++
            ) {

                try {

                    tbl.rows[ar].height =
                        RowHeightTypes.AUTO;

                    rowHeightChanged++;

                }
                catch (heightError) {

                    writeLog(
                        "Table " +
                        (x + 1) +
                        " | Row " +
                        (ar + 1) +
                        " | Auto height error: " +
                        heightError
                    );
                }
            }


            // =================================================
            // TABLE COMPLETE
            // =================================================

            tableCount++;

            writeLog(
                "Table " +
                (x + 1) +
                " : Completed"
            );
// =========================================================
// INSERT ONE PARAGRAPH BREAK AFTER TABLE (OUTSIDE TABLE)
// =========================================================

function insertBreakAfterTable(tbl, tableNumber) {

    try {

        // Get the story containing the table
        var tableStory = tbl.storyOffset.parentStory;

        // Table occupies one position in the story.
        // Move to the insertion point immediately AFTER it.
        var afterTableIndex =
            tbl.storyOffset.index + 1;

        if (
            afterTableIndex < 0 ||
            afterTableIndex >= tableStory.insertionPoints.length
        ) {

            throw new Error(
                "Could not locate insertion point after table."
            );
        }

        // Get insertion point outside the table
        var afterTable =
            tableStory.insertionPoints[afterTableIndex];

        // Insert one paragraph break
        afterTable.contents = "\r";

        writeLog(
            "Table " +
            tableNumber +
            " : One paragraph break inserted AFTER table (outside cell)"
        );

        return true;

    }
    catch (breakError) {

        writeLog(
            "Table " +
            tableNumber +
            " | Outside table paragraph break error: " +
            breakError
        );

        return false;
    }
}

        }
        catch (tableError) {

            tableErrors++;

            writeLog(
                "Table " +
                (x + 1) +
                " : ERROR - " +
                tableError
            );
        }
    }


// =================================================
// INSERT PARAGRAPH BREAK AFTER TABLE
// =================================================

insertBreakAfterTable(
    tbl,
    x + 1
);

    // =========================================================
    // FINAL LOG
    // =========================================================

    writeLog("");

    writeLog(
        "========================================"
    );

    writeLog(
        "COMPLETED"
    );

    writeLog(
        "========================================"
    );

    writeLog(
        "Tables found : " +
        tables.length
    );

    writeLog(
        "Tables processed : " +
        tableCount
    );

    writeLog(
        "Cells formatted : " +
        cellCount
    );

    writeLog(
        "Tables with overrides cleared : " +
        overridesCleared
    );

    writeLog(
        "Paragraphs processed for override clearing : " +
        paragraphOverridesCleared
    );

    writeLog(
        "Characters processed for override clearing : " +
        characterOverridesCleared
    );

    writeLog(
        "Tables width adjusted : " +
        widthChanged
    );

    writeLog(
        "Tables width skipped : " +
        widthSkipped
    );

    writeLog(
        "Rows set to AUTO : " +
        rowHeightChanged
    );

    writeLog(
        "Table errors : " +
        tableErrors
    );


    // =========================================================
    // FINAL RESULT
    // =========================================================

    var result =
        "Formatting completed.\n\n" +

        "InDesign File:\n" +
        indesignFileName +

        "\n\n13-Digit Number:\n" +
        isbn13 +

        "\n\nTable Formatting File:\n" +
        txtFile.fsName +

        "\n\nTables found: " +
        tables.length +

        "\nTables processed: " +
        tableCount +

        "\nCells formatted: " +
        cellCount +

        "\nTables with overrides cleared: " +
        overridesCleared +

        "\nParagraphs processed: " +
        paragraphOverridesCleared +

        "\nCharacters processed: " +
        characterOverridesCleared +

        "\nTables width adjusted: " +
        widthChanged +

        "\nTables width skipped: " +
        widthSkipped +

        "\nRows set to AUTO: " +
        rowHeightChanged +

        "\nTable errors: " +
        tableErrors +

        "\n\nLog File:\n" +
        logFile.fsName;


    alert(result);

})();
