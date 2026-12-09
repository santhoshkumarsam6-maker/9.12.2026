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
    // UNIT SELECTION UI
    // ==========================================================

    var dlg = new Window(
        "dialog",
        "Trim Size Unit"
    );

    dlg.orientation = "column";
    dlg.alignChildren = "left";
    dlg.spacing = 10;
    dlg.margins = 15;


    // ----------------------------------------------------------
    // UNIT ROW
    // ----------------------------------------------------------

    var unitGroup = dlg.add("group");

    unitGroup.orientation = "row";
    unitGroup.spacing = 8;

    unitGroup.add(
        "statictext",
        undefined,
        "Unit:"
    );


    var unitDropdown = unitGroup.add(
        "dropdownlist",
        undefined,
        [
            "pt",
            "inch",
            "mm",
            "pica"
        ]
    );


    // Default = mm
    unitDropdown.selection = 2;


    // ----------------------------------------------------------
    // BUTTONS
    // ----------------------------------------------------------

    var buttonGroup = dlg.add("group");

    buttonGroup.alignment = "right";
    buttonGroup.spacing = 8;


    var okButton = buttonGroup.add(
        "button",
        undefined,
        "OK",
        {
            name: "ok"
        }
    );


    var cancelButton = buttonGroup.add(
        "button",
        undefined,
        "Cancel",
        {
            name: "cancel"
        }
    );


    // ----------------------------------------------------------
    // SHOW DIALOG
    // ----------------------------------------------------------

    if (dlg.show() != 1) {
        return;
    }


    var selectedUnit =
        unitDropdown.selection.text;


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
    // GET PAGE TRIM SIZE IN POINTS
    // ==========================================================
    //
    // CC 2024 FIX:
    //
    // InDesign can return page bounds according to the current
    // measurement environment. We explicitly set horizontal
    // and vertical measurement units to POINTS while reading
    // the bounds.
    //
    // The original units are restored immediately afterward.
    //
    // ==========================================================

    function getPageSizeInPoints(pg) {

        var oldHorizontalUnit;
        var oldVerticalUnit;

        try {

            oldHorizontalUnit =
                doc.viewPreferences.horizontalMeasurementUnits;

            oldVerticalUnit =
                doc.viewPreferences.verticalMeasurementUnits;


            // Force point measurement
            doc.viewPreferences.horizontalMeasurementUnits =
                MeasurementUnits.POINTS;

            doc.viewPreferences.verticalMeasurementUnits =
                MeasurementUnits.POINTS;


            var b = pg.bounds;


            var widthPt =
                Math.abs(b[3] - b[1]);

            var heightPt =
                Math.abs(b[2] - b[0]);


            // Restore original units
            doc.viewPreferences.horizontalMeasurementUnits =
                oldHorizontalUnit;

            doc.viewPreferences.verticalMeasurementUnits =
                oldVerticalUnit;


            return {
                width: widthPt,
                height: heightPt
            };

        } catch (e) {

            // Always try to restore the original units
            try {
                if (oldHorizontalUnit !== undefined) {
                    doc.viewPreferences.horizontalMeasurementUnits =
                        oldHorizontalUnit;
                }

                if (oldVerticalUnit !== undefined) {
                    doc.viewPreferences.verticalMeasurementUnits =
                        oldVerticalUnit;
                }
            } catch (restoreError) {}


            // Fallback
            var fallbackBounds = pg.bounds;

            return {
                width: Math.abs(
                    fallbackBounds[3] -
                    fallbackBounds[1]
                ),

                height: Math.abs(
                    fallbackBounds[2] -
                    fallbackBounds[0]
                )
            };
        }
    }


    // ==========================================================
    // GET ACTUAL PAGE TRIM SIZE
    // ==========================================================

    function getTrimText(pg) {

        var size =
            getPageSizeInPoints(pg);


        var widthPt =
            size.width;

        var heightPt =
            size.height;


        var width;
        var height;


        // ------------------------------------------------------
        // POINT
        // ------------------------------------------------------

        if (selectedUnit == "pt") {

            width = widthPt;
            height = heightPt;
        }


        // ------------------------------------------------------
        // INCH
        // ------------------------------------------------------

        else if (selectedUnit == "inch") {

            width = widthPt / 72;
            height = heightPt / 72;
        }


        // ------------------------------------------------------
        // MILLIMETER
        // ------------------------------------------------------

        else if (selectedUnit == "mm") {

            width =
                widthPt * 25.4 / 72;

            height =
                heightPt * 25.4 / 72;
        }


        // ------------------------------------------------------
        // PICA
        // ------------------------------------------------------

        else if (selectedUnit == "pica") {

            width = widthPt / 12;
            height = heightPt / 12;
        }


        return (
            twoEm +
            "Trim: " +
            fmt(width) +
            " × " +
            fmt(height) +
            " " +
            selectedUnit
        );
    }


    // ==========================================================
    // FIND AUTO_MARGIN_TEXT FRAME
    // ==========================================================

    function getAutoMarginFrame(pg) {

        for (
            var f = 0;
            f < pg.textFrames.length;
            f++
        ) {

            try {

                if (
                    pg.textFrames[f].label ==
                    "AUTO_MARGIN_TEXT"
                ) {

                    return pg.textFrames[f];
                }

            } catch (e) {}
        }

        return null;
    }


    // ==========================================================
    // CREATE AUTO_MARGIN_TEXT FRAME
    // ==========================================================

    function createAutoMarginFrame(pg) {

        var mp =
            pg.marginPreferences;

        var pb =
            pg.bounds;


        var top =
            pb[0] + mp.top;

        var left =
            pb[1] + mp.left;

        var bottom =
            pb[2] - mp.bottom;

        var right =
            pb[3] - mp.right;


        if (
            right <= left ||
            bottom <= top
        ) {

            return null;
        }


        var frame =
            pg.textFrames.add();


        frame.geometricBounds = [
            top,
            left,
            bottom,
            right
        ];


        frame.label =
            "AUTO_MARGIN_TEXT";


        try {
            frame.strokeWeight = 0;
        } catch (e) {}


        return frame;
    }


    // ==========================================================
    // REMOVE ALL OLD TRIM INFORMATION
    // ==========================================================

    function removeOldTrim(frame) {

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


            var trimPos =
                contents.indexOf("Trim:");


            while (trimPos >= 0) {

                var start =
                    contents.lastIndexOf(
                        twoEm,
                        trimPos
                    );


                if (start < 0) {
                    start = trimPos;
                }


                var end =
                    contents.length;


                if (
                    end > 0 &&
                    (
                        contents.charAt(end - 1) ==
                        "\r" ||
                        contents.charAt(end - 1) ==
                        "\n"
                    )
                ) {

                    end--;
                }


                if (end > start) {

                    paragraph.characters
                        .itemByRange(
                            start,
                            end - 1
                        )
                        .contents = "";

                    removed = true;
                }


                contents =
                    paragraph.contents;


                trimPos =
                    contents.indexOf("Trim:");
            }
        }


        if (removed) {
            frame.recompose();
        }


        return removed;
    }


    // ==========================================================
    // PROCESS ONE PAGE
    // ==========================================================

    function processPage(pg) {

        var frame =
            getAutoMarginFrame(pg);


        // ------------------------------------------------------
        // CREATE FRAME IF IT DOES NOT EXIST
        // ------------------------------------------------------

        if (!frame) {

            frame =
                createAutoMarginFrame(pg);

            if (!frame) {
                return false;
            }
        }


        // ======================================================
        // REMOVE OLD TRIM INFORMATION
        // ======================================================

        removeOldTrim(frame);

        frame.recompose();


        // ======================================================
        // CALCULATE 2/3 POSITION
        // ======================================================

        var paragraphCount =
            frame.paragraphs.length;


        var lineNumber =
            Math.floor(
                paragraphCount * 2 / 3
            ) + 1;


        // ======================================================
        // INSERT ON NEXT LINE / PARAGRAPH
        // ======================================================

        var targetIndex =
            lineNumber;


        if (
            targetIndex < 0 ||
            targetIndex >= paragraphCount
        ) {

            return false;
        }


        var paragraph =
            frame.paragraphs[targetIndex];


        // ======================================================
        // GET NEW TRIM TEXT
        // ======================================================

        var trimText =
            getTrimText(pg);


        // ======================================================
        // INSERT NEW TRIM INFORMATION
        // ======================================================

        if (
            paragraph.insertionPoints.length >= 2
        ) {

            var insertPoint =
                paragraph.insertionPoints[
                    paragraph.insertionPoints.length - 2
                ];


            insertPoint.contents =
                trimText;


            frame.recompose();

            return true;
        }


        return false;
    }


    // ==========================================================
    // PROCESS ALL PAGES IN ACTIVE SPREAD
    // ==========================================================

    var updatedCount = 0;
    var missingCount = 0;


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

                } else {

                    missingCount++;
                }
            }

        },
        ScriptLanguage.JAVASCRIPT,
        undefined,
        UndoModes.ENTIRE_SCRIPT,
        "Replace Trim Information in Spread"
    );


    // ==========================================================
    // CONFIRMATION
    // ==========================================================

    alert(
        "Old Trim information removed and new Trim information inserted.\n\n" +
        "Unit: " +
        selectedUnit +
        "\n" +
        "Position: 2/3 + next line\n" +
        "Pages updated: " +
        updatedCount
    );


})();
