#target "InDesign"

(function () {

    if (app.documents.length === 0) {
        alert("Open an InDesign document first.");
        return;
    }

    var doc = app.activeDocument;
    var activePage = app.activeWindow.activePage;

    if (!activePage) {
        alert("Select a page.");
        return;
    }

    var spread = activePage.parent;

    // ==================================================
    // PARAGRAPH STYLE DROPDOWN
    // ==================================================

    var styles = doc.allParagraphStyles;
    var styleNames = [];

    for (var s = 0; s < styles.length; s++) {
        styleNames.push(styles[s].name);
    }

    var dlg = new Window(
        "dialog",
        "Create Line Number Frames"
    );

    dlg.orientation = "column";
    dlg.alignChildren = "fill";

    dlg.add(
        "statictext",
        undefined,
        "Select Paragraph Style:"
    );

    var dropdown = dlg.add(
        "dropdownlist",
        undefined,
        styleNames
    );

    dropdown.selection = 0;

var buttons = dlg.add("group");
buttons.alignment = "right";

buttons.add(
    "button",
    undefined,
    "Create",
    { name: "ok" }
);

buttons.add(
    "button",
    undefined,
    "Cancel",
    { name: "cancel" }
);

    if (dlg.show() !== 1) {
        return;
    }

    var selectedStyle =
        styles[dropdown.selection.index];


    // ==================================================
    // MAIN UNDO
    // ==================================================

    app.doScript(function () {

        // ==============================================
        // REMOVE OLD SCRIPT FRAMES
        // ==============================================

        for (
            var n = doc.textFrames.length - 1;
            n >= 0;
            n--
        ) {

            try {

                if (
                    doc.textFrames[n].label ==
                    "AUTO_MARGIN_TEXT"
                ) {
                    doc.textFrames[n].remove();
                }

            } catch (e) {}

        }


        // ==============================================
        // CREATE FRAME ON ACTIVE SPREAD
        // ==============================================

        for (
            var i = 0;
            i < spread.pages.length;
            i++
        ) {

            var page = spread.pages[i];

            var b = page.bounds;
            var m = page.marginPreferences;

            var pageTop = b[0];
            var pageLeft = b[1];
            var pageBottom = b[2];
            var pageRight = b[3];

            var top = pageTop + m.top;
            var bottom = pageBottom - m.bottom;

            var left;
            var right;


            // ==========================================
            // VERSO / LEFT PAGE
            // ==========================================

            if (
                page.side ==
                PageSideOptions.LEFT_HAND
            ) {

                left = pageLeft + m.right;
                right = pageRight - m.left;

            }


            // ==========================================
            // RECTO / RIGHT PAGE
            // ==========================================

            else {

                left = pageLeft + m.left;
                right = pageRight - m.right;

            }


            // ==========================================
            // CREATE TEXT FRAME
            // ==========================================

            var frame = page.textFrames.add();

            frame.geometricBounds = [
                top,
                left,
                bottom,
                right
            ];

            frame.label =
                "AUTO_MARGIN_TEXT";

            frame.contents = "";


            // ==========================================
            // PAGE SIDE
            // ==========================================

            var sideText;

            if (
                page.side ==
                PageSideOptions.LEFT_HAND
            ) {

                sideText = "Verso";

            } else {

                sideText = "Recto";
            }


            // ==========================================
            // CREATE NUMBER LINES
            // ==========================================

            var lastNumber = 0;

            for (
                var lineNumber = 1;
                lineNumber <= 10000;
                lineNumber++
            ) {

                // --------------------------------------
                // NEW PARAGRAPH
                // --------------------------------------

                if (lineNumber > 1) {

                    frame.insertionPoints[-1].contents =
                        "\r";
                }


                // --------------------------------------
                // ADD NUMBER
                // --------------------------------------

                frame.insertionPoints[-1].contents =
                    String(lineNumber);


                // --------------------------------------
                // FIRST LINE
                //
                // 1~yVerso
                // OR
                // 1~yRecto
                // --------------------------------------

                if (lineNumber == 1) {

                    frame.insertionPoints[-1].contents =
                        SpecialCharacters.RIGHT_INDENT_TAB;

                    frame.insertionPoints[-1].contents =
                        sideText;
                }


                // --------------------------------------
                // APPLY SELECTED PARAGRAPH STYLE
                // --------------------------------------

                frame.paragraphs[-1]
                    .appliedParagraphStyle =
                    selectedStyle;


                // --------------------------------------
                // RECOMPOSE
                // --------------------------------------

                frame.recompose();


                // --------------------------------------
                // CHECK OVERFLOW
                // --------------------------------------

                if (frame.overflows) {

                    frame.paragraphs[-1].remove();

                    break;
                }

                lastNumber = lineNumber;
            }


            // ==========================================
            // FINAL LINE
            //
            // 45~yNormal
            //
            // IMPORTANT:
            // Replace the entire paragraph first.
            // ==========================================

            if (lastNumber > 0) {

                var finalParagraph =
                    frame.paragraphs[-1];


                // --------------------------------------
                // REMOVE EVERYTHING IN FINAL PARAGRAPH
                // EXCEPT THE PARAGRAPH TERMINATOR
                // --------------------------------------

                var finalTextRange =
                    finalParagraph.texts[0];

                finalTextRange.contents =
                    String(lastNumber);


                // --------------------------------------
                // APPLY STYLE
                // --------------------------------------

                finalParagraph
                    .appliedParagraphStyle =
                    selectedStyle;


                // --------------------------------------
                // INSERT RIGHT INDENT TAB
                // --------------------------------------

                finalParagraph
                    .insertionPoints[-1]
                    .contents =
                    SpecialCharacters.RIGHT_INDENT_TAB;


                // --------------------------------------
                // INSERT NORMAL
                // SAME PARAGRAPH
                // --------------------------------------

                finalParagraph
                    .insertionPoints[-1]
                    .contents =
                    "Normal";


                // --------------------------------------
                // RECOMPOSE
                // --------------------------------------

                frame.recompose();


                // --------------------------------------
                // IF NORMAL CAUSES OVERFLOW
                // RESTORE LAST NUMBER ONLY
                // --------------------------------------

                if (frame.overflows) {

                    finalParagraph.texts[0].contents =
                        String(lastNumber);

                    finalParagraph
                        .appliedParagraphStyle =
                        selectedStyle;

                    frame.recompose();
                }
            }
        }

    },
    ScriptLanguage.JAVASCRIPT,
    undefined,
    UndoModes.ENTIRE_SCRIPT,
    "Create Margin Line Number Frames"
    );


    // ==================================================
    // DONE
    // ==================================================

    alert(
        "Margin frames and line numbers created.\n\n" +
        "Paragraph Style: " +
        selectedStyle.name
    );

})();
