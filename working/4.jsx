#target "InDesign"

(function () {

    if (app.documents.length === 0) {
        alert("Open an InDesign document first.");
        return;
    }

    var doc = app.activeDocument;
    var spread = app.activeWindow.activeSpread;

    if (!spread) {
        alert("Select a spread.");
        return;
    }


    // ==========================================================
    // TWO EM SPACES
    // ==========================================================

    var twoEm = "\u2003\u2003";


    // ==========================================================
    // FORMAT NUMBER
    // ==========================================================

    function fmt(n) {

        n = Math.round(n * 100) / 100;

        if (n == Math.floor(n)) {
            return String(Math.floor(n));
        }

        return String(n);
    }


    // ==========================================================
    // CLEAN FONT NAME
    // ==========================================================

    function cleanFontName(name) {

        name = String(name);

        name = name.replace(/[\t\r\n]+/g, " ");
        name = name.replace(/\s+/g, " ");
        name = name.replace(/^\s+|\s+$/g, "");

        return name;
    }


    // ==========================================================
    // FIND AUTO_MARGIN_TEXT FRAME
    // ==========================================================

    function getAutoMarginFrame(page) {

        for (
            var f = 0;
            f < page.textFrames.length;
            f++
        ) {

            try {

                if (
                    page.textFrames[f].label ==
                    "AUTO_MARGIN_TEXT"
                ) {

                    return page.textFrames[f];
                }

            } catch (e) {}
        }

        return null;
    }


    // ==========================================================
    // REMOVE OLD FONT INFORMATION ONLY
    //
    // Examples removed:
    //
    //   10/12 Sabon LT Std Roman
    // 10/12 Sabon LT Std Roman
    //
    // Other text is NOT removed.
    // ==========================================================

    function removeOldFontInfo(frame) {

        var removed = false;


        for (
            var p = frame.paragraphs.length - 1;
            p >= 0;
            p--
        ) {

            var paragraph =
                frame.paragraphs[p];

            var contents =
                paragraph.contents;


            // --------------------------------------------------
            // Match ONLY:
            //
            // optional two EM spaces
            // number/number
            // font name
            //
            // Example:
            // 10/12 Sabon LT Std Roman
            // --------------------------------------------------

            var regex =
                /(?:\u2003\u2003)?\d+(?:\.\d+)?\/\d+(?:\.\d+)?\s+[^\r\n]+/g;


            var matches = [];
            var match;


            while (
                (match = regex.exec(contents)) !== null
            ) {

                matches.push({
                    start: match.index,
                    length: match[0].length
                });
            }


            // --------------------------------------------------
            // Delete backwards
            // --------------------------------------------------

            for (
                var m = matches.length - 1;
                m >= 0;
                m--
            ) {

                var start =
                    matches[m].start;

                var end =
                    start +
                    matches[m].length;


                paragraph.characters
                    .itemByRange(
                        start,
                        end - 1
                    ).contents = "";


                removed = true;
            }
        }


        if (removed) {
            frame.recompose();
        }


        return removed;
    }


    // ==========================================================
    // GET FONT INFORMATION
    // ==========================================================

    function getFontInformation(paragraph) {

        var fontName = "";
        var fontSize = 10;
        var leading = 12;


        try {

            var c =
                paragraph.characters[0];


            // --------------------------------------------------
            // FONT NAME
            // --------------------------------------------------

            try {

                fontName =
                    c.appliedFont.fullName;

            } catch (e1) {

                try {

                    fontName =
                        c.appliedFont.name;

                } catch (e2) {

                    fontName = "";
                }
            }


            fontName =
                cleanFontName(fontName);


            // --------------------------------------------------
            // FONT SIZE
            // --------------------------------------------------

            try {

                fontSize =
                    c.pointSize;

            } catch (e3) {}


            // --------------------------------------------------
            // LEADING
            // --------------------------------------------------

            try {

                leading =
                    c.leading;

                if (
                    typeof leading != "number" ||
                    leading <= 0
                ) {

                    leading =
                        fontSize * 1.2;
                }

            } catch (e4) {

                leading =
                    fontSize * 1.2;
            }


        } catch (e5) {

            return null;
        }


        return {
            fontName: fontName,
            fontSize: fontSize,
            leading: leading
        };
    }


    // ==========================================================
    // PROCESS ONE PAGE
    // ==========================================================

    function processPage(page) {

        var frame =
            getAutoMarginFrame(page);


        if (!frame) {
            return false;
        }


        // ======================================================
        // GET TARGET PARAGRAPH AT 2/3
        // ======================================================

        var paragraphCount =
            frame.paragraphs.length;


        var lineNumber =
            Math.floor(
                paragraphCount * 2 / 3
            ) + 1;


        if (
            lineNumber < 2 ||
            lineNumber >= paragraphCount
        ) {

            return false;
        }


        var sourceParagraph =
            frame.paragraphs[
                lineNumber - 1
            ];


        // ======================================================
        // GET CURRENT FONT BEFORE REMOVING OLD INFO
        // ======================================================

        var fontInfo =
            getFontInformation(sourceParagraph);


        if (!fontInfo) {
            return false;
        }


        // ======================================================
        // REMOVE OLD FONT INFORMATION
        // ======================================================

        removeOldFontInfo(frame);

        frame.recompose();


        // ======================================================
        // RECALCULATE 2/3 POSITION
        // ======================================================

        paragraphCount =
            frame.paragraphs.length;


        lineNumber =
            Math.floor(
                paragraphCount * 2 / 3
            ) + 1;


        if (
            lineNumber < 2 ||
            lineNumber >= paragraphCount
        ) {

            return false;
        }


        var paragraph =
            frame.paragraphs[
                lineNumber - 1
            ];


        // ======================================================
        // BUILD NEW FONT INFORMATION
        //
        // Result:
        //
        //   10/12 Sabon LT Std Roman
        // ======================================================

        var fontText =
            twoEm +
            fmt(fontInfo.fontSize) +
            "/" +
            fmt(fontInfo.leading) +
            " " +
            fontInfo.fontName;


        // ======================================================
        // INSERT NEW FONT INFORMATION
        // ======================================================

        if (
            paragraph.insertionPoints.length >= 2
        ) {

            var insertPoint =
                paragraph.insertionPoints[
                    paragraph.insertionPoints.length - 2
                ];


            insertPoint.contents =
                fontText;


            frame.recompose();

            return true;
        }


        return false;
    }


    // ==========================================================
    // PROCESS ALL PAGES IN ACTIVE SPREAD
    // ==========================================================

    var updatedCount = 0;


    app.doScript(
        function () {

            for (
                var p = 0;
                p < spread.pages.length;
                p++
            ) {

                var page =
                    spread.pages[p];


                if (processPage(page)) {
                    updatedCount++;
                }
            }

        },
        ScriptLanguage.JAVASCRIPT,
        undefined,
        UndoModes.ENTIRE_SCRIPT,
        "Replace Font Information in Spread"
    );


    // ==========================================================
    // CONFIRMATION
    // ==========================================================

    alert(
        "Old font information removed.\n" +
        "New font information inserted at 2/3.\n\n" +
        "Pages updated: " +
        updatedCount
    );


})();