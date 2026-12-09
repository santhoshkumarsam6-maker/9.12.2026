#target "InDesign"

(function () {

    //==================================================
    // DOCUMENT CHECK
    //==================================================

    if (app.documents.length == 0) {
        alert("Please open an InDesign document.");
        return;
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

    var logFile =
        new File(
            indesignFolder.fsName +
            "/" +
            logFileName
        );


    //==================================================
    // RECREATE LOG
    //==================================================

    try {

        if (logFile.exists) {
            logFile.remove();
        }

    }
    catch (e) {

        alert(
            "Cannot recreate log file:\n\n" +
            logFile.fsName
        );

        return;
    }


    //==================================================
    // LOG FUNCTION
    //==================================================

    function writeLog(text) {

        try {

            logFile.encoding = "UTF-8";

            if (logFile.open("a")) {
                logFile.writeln(text);
                logFile.close();
            }

        }
        catch (e) {}
    }


    //==================================================
    // START LOG
    //==================================================

    writeLog("==================================================");
    writeLog("INDESIGN HEAD NUMBER SPACE SCRIPT");
    writeLog("==================================================");
    writeLog("Date: " + new Date());
    writeLog("File: " + indesignFileName);
    writeLog("");


    //==================================================
    // ISBN
    //==================================================

    var isbnMatch =
        indesignFileName.match(/\d{13}/);

    if (!isbnMatch) {

        writeLog("ERROR: ISBN not found.");

        alert(
            "13-digit ISBN not found in file name.\n\n" +
            indesignFileName
        );

        return;
    }

    var isbn13 =
        isbnMatch[0];


    //==================================================
    // STYLEMAP ROOT
    //==================================================

    var styleMapRoot =
        new Folder(
            "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
        );

    if (!styleMapRoot.exists) {

        writeLog("ERROR: STYLEMAP folder not found.");

        alert(
            "STYLEMAP folder not found:\n\n" +
            styleMapRoot.fsName
        );

        return;
    }


    //==================================================
    // ISBN FOLDER
    //==================================================

    var isbnFolder =
        new Folder(
            styleMapRoot.fsName +
            "/" +
            isbn13
        );

    if (!isbnFolder.exists) {

        writeLog("ERROR: ISBN folder not found.");

        alert(
            "ISBN folder not found:\n\n" +
            isbnFolder.fsName
        );

        return;
    }


    //==================================================
    // MAPPING FILE
    //==================================================

    var mapFile =
        new File(
            isbnFolder.fsName +
            "/Head_Num_space.txt"
        );

    if (!mapFile.exists) {

        writeLog("ERROR: Mapping file not found.");

        alert(
            "Mapping file not found:\n\n" +
            mapFile.fsName
        );

        return;
    }


    //==================================================
    // READ MAPPING
    //==================================================

    mapFile.encoding = "UTF-8";

    if (!mapFile.open("r")) {

        writeLog("ERROR: Cannot open mapping file.");

        alert(
            "Cannot open mapping file:\n\n" +
            mapFile.fsName
        );

        return;
    }

    var data =
        mapFile.read();

    mapFile.close();


    var lines =
        data.split(/\r?\n/);

    var rules = [];


    //==================================================
    // PARSE RULES
    //==================================================

    for (
        var i = 0;
        i < lines.length;
        i++
    ) {

        var line =
            lines[i].replace(
                /^\s+|\s+$/g,
                ""
            );

        if (line == "") {
            continue;
        }

        if (line.charAt(0) == "#") {
            continue;
        }

        var parts =
            line.split("|");

        if (parts.length != 2) {
            continue;
        }

        var styleName =
            parts[0].replace(
                /^\s+|\s+$/g,
                ""
            );

        var spaceType =
            parts[1].replace(
                /^\s+|\s+$/g,
                ""
            );

        if (
            styleName == "" ||
            spaceType == ""
        ) {
            continue;
        }

        rules.push({
            styleName: styleName,
            spaceType: spaceType
        });
    }


    //==================================================
    // GET MAPPED SPACE
    //==================================================

    function getMappedSpace(spaceType) {

        var value =
            spaceType
                .replace(/^\s+|\s+$/g, "")
                .toLowerCase();

        if (value == "en space") {
            return "\u2002";
        }

        if (value == "em space") {
            return "\u2003";
        }

        if (value == "thin space") {
            return "\u2009";
        }

        if (value == "hair space") {
            return "\u200A";
        }

        if (
            value == "single space" ||
            value == "space"
        ) {
            return " ";
        }

        return null;
    }


    //==================================================
    // FIND RULE
    //==================================================

    function getRule(styleName) {

        for (
            var n = 0;
            n < rules.length;
            n++
        ) {

            if (
                rules[n].styleName ==
                styleName
            ) {
                return rules[n];
            }
        }

        return null;
    }


    //==================================================
    // GAP CHARACTER
    //
    // ALL SPACE TYPES + INVISIBLE CHARACTERS
    // ARE TREATED AS PART OF THE GAP.
    //==================================================

    function isGapCharacter(ch) {

        return (
            ch == " " ||
            ch == "\t" ||
            ch == "\u00A0" ||
            ch == "\u1680" ||
            ch == "\u2000" ||
            ch == "\u2001" ||
            ch == "\u2002" ||
            ch == "\u2003" ||
            ch == "\u2004" ||
            ch == "\u2005" ||
            ch == "\u2006" ||
            ch == "\u2007" ||
            ch == "\u2008" ||
            ch == "\u2009" ||
            ch == "\u200A" ||
            ch == "\u202F" ||
            ch == "\u205F" ||
            ch == "\u3000" ||
            ch == "\uFEFF" ||
            ch == "\u200B" ||
            ch == "\u200C" ||
            ch == "\u200D" ||
            ch == "\u2060"
        );
    }


    //==================================================
    // DIGIT
    //==================================================

    function isDigit(ch) {

        return (
            ch >= "0" &&
            ch <= "9"
        );
    }


    //==================================================
    // FIND HEADING NUMBER
    //
    // Supports:
    //
    // 1
    // 1.1
    // 1.2.3
    // 1.2.3.4
    //
    //==================================================

    function findHeadingNumber(paragraph) {

        var chars =
            paragraph.characters;

        var count =
            chars.length;

        var pos = 0;


        //--------------------------------------------------
        // SKIP LEADING INVISIBLES / SPACES
        //--------------------------------------------------

        while (
            pos < count &&
            isGapCharacter(
                chars[pos].contents
            )
        ) {

            pos++;
        }


        //--------------------------------------------------
        // MUST START WITH DIGIT
        //--------------------------------------------------

        if (pos >= count) {
            return null;
        }

        if (
            !isDigit(
                chars[pos].contents
            )
        ) {
            return null;
        }


        var start =
            pos;


        //--------------------------------------------------
        // FIRST NUMBER
        //--------------------------------------------------

        while (
            pos < count &&
            isDigit(
                chars[pos].contents
            )
        ) {

            pos++;
        }


        //--------------------------------------------------
        // ADDITIONAL .NUMBER LEVELS
        //--------------------------------------------------

        while (pos < count) {

            var check =
                pos;


            //--------------------------------------------------
            // INVISIBLES BEFORE DOT
            //--------------------------------------------------

            while (
                check < count &&
                (
                    chars[check].contents ==
                    "\uFEFF" ||
                    chars[check].contents ==
                    "\u200B" ||
                    chars[check].contents ==
                    "\u200C" ||
                    chars[check].contents ==
                    "\u200D" ||
                    chars[check].contents ==
                    "\u2060"
                )
            ) {

                check++;
            }


            //--------------------------------------------------
            // DOT
            //--------------------------------------------------

            if (
                check >= count ||
                chars[check].contents != "."
            ) {

                break;
            }

            check++;


            //--------------------------------------------------
            // INVISIBLES AFTER DOT
            //--------------------------------------------------

            while (
                check < count &&
                (
                    chars[check].contents ==
                    "\uFEFF" ||
                    chars[check].contents ==
                    "\u200B" ||
                    chars[check].contents ==
                    "\u200C" ||
                    chars[check].contents ==
                    "\u200D" ||
                    chars[check].contents ==
                    "\u2060"
                )
            ) {

                check++;
            }


            //--------------------------------------------------
            // MUST HAVE DIGIT
            //--------------------------------------------------

            if (
                check >= count ||
                !isDigit(
                    chars[check].contents
                )
            ) {

                break;
            }


            pos =
                check;


            //--------------------------------------------------
            // DIGITS
            //--------------------------------------------------

            while (
                pos < count &&
                isDigit(
                    chars[pos].contents
                )
            ) {

                pos++;
            }
        }


        return {
            startIndex: start,
            endIndex: pos
        };
    }


    //==================================================
    // NUMBER TEXT
    //==================================================

    function getNumberText(
        paragraph,
        startIndex,
        endIndex
    ) {

        var chars =
            paragraph.characters;

        var text = "";

        for (
            var n = startIndex;
            n < endIndex;
            n++
        ) {

            text +=
                chars[n].contents;
        }

        return text;
    }


    //==================================================
    // DIRECT REPLACEMENT
    //
    // NO REMOVE FUNCTION.
    // NO ADD FUNCTION.
    //
    // The complete gap is replaced directly with
    // ONE mapped space.
    //==================================================

    function replaceCompleteGap(
        paragraph,
        numberEnd,
        requiredSpace
    ) {

        var chars =
            paragraph.characters;

        var end =
            numberEnd;


        //--------------------------------------------------
        // FIND COMPLETE GAP
        //--------------------------------------------------

        while (
            end < chars.length
        ) {

            if (
                isGapCharacter(
                    chars[end].contents
                )
            ) {

                end++;

            }
            else {

                break;
            }
        }


        //--------------------------------------------------
        // GAP EXISTS
        //
        // Replace ALL gap characters at once.
        // This includes an already-correct EN/EM/THIN/HAIR.
        //--------------------------------------------------

        if (end > numberEnd) {

            try {

                paragraph
                    .characters
                    .itemByRange(
                        numberEnd,
                        end - 1
                    )
                    .contents =
                    requiredSpace;

                return {
                    success: true,
                    gapCount:
                        end - numberEnd
                };

            }
            catch (e) {

                return {
                    success: false,
                    gapCount: 0
                };
            }
        }


        //--------------------------------------------------
        // NOTHING BETWEEN NUMBER AND TEXT
        //
        // Directly put mapped space at the number end.
        //--------------------------------------------------

        try {

            paragraph
                .characters[numberEnd]
                .contents =
                requiredSpace;

            return {
                success: true,
                gapCount: 0
            };

        }
        catch (e2) {

            try {

                paragraph
                    .insertionPoints[numberEnd]
                    .contents =
                    requiredSpace;

                return {
                    success: true,
                    gapCount: 0
                };

            }
            catch (e3) {

                return {
                    success: false,
                    gapCount: 0
                };
            }
        }
    }


    //==================================================
    // COUNTERS
    //==================================================

    var paragraphsScanned = 0;
    var styleMatches = 0;
    var numbersFound = 0;
    var changesMade = 0;
    var gapCharactersReplaced = 0;
    var noNumber = 0;
    var errors = 0;


    //==================================================
    // STORIES
    //==================================================

    var stories =
        doc.stories
            .everyItem()
            .getElements();


    //==================================================
    // PROCESS
    //==================================================

    for (
        var s = 0;
        s < stories.length;
        s++
    ) {

        var paragraphs =
            stories[s]
                .paragraphs
                .everyItem()
                .getElements();


        for (
            var p = 0;
            p < paragraphs.length;
            p++
        ) {

            paragraphsScanned++;

            var paragraph =
                paragraphs[p];


            //--------------------------------------------------
            // STYLE
            //--------------------------------------------------

            var styleName;

            try {

                styleName =
                    paragraph
                        .appliedParagraphStyle
                        .name;

            }
            catch (e) {

                errors++;
                continue;
            }


            //--------------------------------------------------
            // RULE
            //--------------------------------------------------

            var rule =
                getRule(styleName);

            if (rule == null) {
                continue;
            }

            styleMatches++;


            //--------------------------------------------------
            // MAPPED SPACE
            //--------------------------------------------------

            var requiredSpace =
                getMappedSpace(
                    rule.spaceType
                );

            if (requiredSpace == null) {

                errors++;

                writeLog(
                    styleName +
                    " | INVALID SPACE | " +
                    rule.spaceType
                );

                continue;
            }


            //--------------------------------------------------
            // FIND NUMBER
            //--------------------------------------------------

            var numberInfo =
                findHeadingNumber(
                    paragraph
                );

            if (numberInfo == null) {

                noNumber++;

                writeLog(
                    styleName +
                    " | NO NUMBER"
                );

                continue;
            }

            numbersFound++;


            //--------------------------------------------------
            // NUMBER TEXT
            //--------------------------------------------------

            var numberText =
                getNumberText(
                    paragraph,
                    numberInfo.startIndex,
                    numberInfo.endIndex
                );


            //--------------------------------------------------
            // DIRECTLY REPLACE COMPLETE GAP
            //--------------------------------------------------

            var result =
                replaceCompleteGap(
                    paragraph,
                    numberInfo.endIndex,
                    requiredSpace
                );


            //--------------------------------------------------
            // LOG
            //--------------------------------------------------

            if (result.success) {

                changesMade++;

                gapCharactersReplaced +=
                    result.gapCount;

                writeLog(
                    styleName +
                    " | " +
                    numberText +
                    " | " +
                    rule.spaceType +
                    " | GAP=" +
                    result.gapCount +
                    " | REPLACED"
                );

            }
            else {

                errors++;

                writeLog(
                    styleName +
                    " | " +
                    numberText +
                    " | " +
                    rule.spaceType +
                    " | ERROR"
                );
            }
        }
    }


    //==================================================
    // FINAL LOG
    //==================================================

    writeLog("");
    writeLog("==================================================");
    writeLog("COMPLETED - FULL RESCAN");
    writeLog("==================================================");
    writeLog("ISBN: " + isbn13);
    writeLog("Rules Loaded: " + rules.length);
    writeLog("Paragraphs Scanned: " + paragraphsScanned);
    writeLog("Style Matches: " + styleMatches);
    writeLog("Numbers Found: " + numbersFound);
    writeLog("Changes Made: " + changesMade);
    writeLog(
        "Gap Characters Replaced: " +
        gapCharactersReplaced
    );
    writeLog("No Number Found: " + noNumber);
    writeLog("Errors: " + errors);
    writeLog("==================================================");


    //==================================================
    // COMPLETION ALERT
    //==================================================

    alert(
        "Completed - Full Rescan\n\n" +

        "ISBN: " +
        isbn13 +

        "\n\nRules Loaded: " +
        rules.length +

        "\n\nParagraphs Scanned: " +
        paragraphsScanned +

        "\n\nStyle Matches: " +
        styleMatches +

        "\n\nNumbers Found: " +
        numbersFound +

        "\n\nChanges Made: " +
        changesMade +

        "\n\nGap Characters Replaced: " +
        gapCharactersReplaced +

        "\n\nNo Number Found: " +
        noNumber +

        "\n\nErrors: " +
        errors +

        "\n\nLog File:\n" +
        logFile.fsName
    );

})();
