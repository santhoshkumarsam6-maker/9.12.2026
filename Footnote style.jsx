#target "InDesign"

(function () {

    if (app.documents.length === 0) {
        alert("Please open an InDesign document.");
        return;
    }

    var doc = app.activeDocument;

    // Get all paragraph styles, including styles in groups
    var allStyles = doc.allParagraphStyles;

    if (allStyles.length === 0) {
        alert("No paragraph styles found.");
        return;
    }

    // -----------------------------
    // SPACE TYPES FOR DROPDOWNS
    // -----------------------------

    var spaceTypes = [
        { label: "None", value: "" },
        { label: "Space", value: " " },
        { label: "Tab", value: "\t" }
    ];

    var specialList = [
        ["Em Space", "EM_SPACE"],
        ["En Space", "EN_SPACE"],
        ["Third Space", "THIRD_SPACE"],
        ["Quarter Space", "QUARTER_SPACE"],
        ["Sixth Space", "SIXTH_SPACE"],
        ["Thin Space", "THIN_SPACE"],
        ["Hair Space", "HAIR_SPACE"],
        ["Figure Space", "FIGURE_SPACE"],
        ["Punctuation Space", "PUNCTUATION_SPACE"],
        ["Flush Space", "FLUSH_SPACE"],
        ["Nonbreaking Space", "NONBREAKING_SPACE"],
        ["Nonbreaking Space (Fixed Width)", "FIXED_WIDTH_NONBREAKING_SPACE"],
        ["Zero Width Joiner", "ZERO_WIDTH_JOINER"],
        ["Zero Width Non-Joiner", "ZERO_WIDTH_NONJOINER"],
        ["Right Indent Tab", "RIGHT_INDENT_TAB"],
        ["Indent To Here", "INDENT_HERE_TAB"]
    ];

    for (var sp = 0; sp < specialList.length; sp++) {
        try {
            var val = SpecialCharacters[specialList[sp][1]];
            if (typeof val !== "undefined") {
                spaceTypes.push({ label: specialList[sp][0], value: val });
            }
        } catch (e) {}
    }

    var spaceLabels = [];
    for (var sl = 0; sl < spaceTypes.length; sl++) {
        spaceLabels.push(spaceTypes[sl].label);
    }

    // -----------------------------
    // POPUP PANEL
    // -----------------------------

    var dlg = new Window("dialog", "Footnote Style Manager");
    dlg.orientation = "column";
    dlg.alignChildren = "fill";
    dlg.spacing = 10;
    dlg.margins = 15;

    // Paragraph style selection
    var stylePanel = dlg.add("panel", undefined, "Paragraph Style");
    stylePanel.orientation = "column";
    stylePanel.alignChildren = "fill";
    stylePanel.margins = 12;

    stylePanel.add("statictext", undefined, "Select Paragraph Style:");

    var styleList = stylePanel.add("dropdownlist", undefined, []);

    var styles = [];

    for (var i = 0; i < allStyles.length; i++) {
        var st = allStyles[i];

        if (st.isValid) {
            styles.push(st);

            var styleName = st.name;

            try {
                if (st.parent instanceof ParagraphStyleGroup) {
                    styleName = st.parent.name + " : " + st.name;
                }
            } catch (e) {}

            styleList.add("item", styleName);
        }
    }

    if (styleList.items.length > 0) {
        styleList.selection = 0;
    }

    // Remove spaces options (around footnote number)
    var removePanel = dlg.add("panel", undefined, "Remove Existing Spaces (Footnote Number)");
    removePanel.orientation = "column";
    removePanel.alignChildren = "left";
    removePanel.margins = 12;

    var removeBeforeCheck = removePanel.add(
        "checkbox",
        undefined,
        "Remove existing spaces before footnote number"
    );
    removeBeforeCheck.value = true;

    var removeAfterCheck = removePanel.add(
        "checkbox",
        undefined,
        "Remove existing spaces after footnote number"
    );
    removeAfterCheck.value = true;

    // Insertion options (around footnote number)
    var insertPanel = dlg.add("panel", undefined, "Insert Space / Tab (Footnote Number)");
    insertPanel.orientation = "column";
    insertPanel.alignChildren = "fill";
    insertPanel.margins = 12;

    var beforeGroup = insertPanel.add("group");
    beforeGroup.add("statictext", undefined, "Before footnote number:");

    var beforeList = beforeGroup.add("dropdownlist", undefined, spaceLabels);
    beforeList.selection = 0;

    var afterGroup = insertPanel.add("group");
    afterGroup.add("statictext", undefined, "After footnote number:");

    var afterList = afterGroup.add("dropdownlist", undefined, spaceLabels);
    afterList.selection = 0;

    // Processing options
    var optionPanel = dlg.add("panel", undefined, "Options");
    optionPanel.orientation = "column";
    optionPanel.alignChildren = "left";
    optionPanel.margins = 12;

    var applyStyleCheck = optionPanel.add(
        "checkbox",
        undefined,
        "Apply selected paragraph style"
    );
    applyStyleCheck.value = true;

    var selectRefCheck = optionPanel.add(
        "checkbox",
        undefined,
        "Select footnote reference after processing"
    );
    selectRefCheck.value = false;

    // Buttons
    var buttonGroup = dlg.add("group");
    buttonGroup.alignment = "right";

    buttonGroup.add("button", undefined, "Cancel", {
        name: "cancel"
    });

    var runButton = buttonGroup.add("button", undefined, "Apply", {
        name: "ok"
    });

    if (dlg.show() != 1) {
        return;
    }

    if (applyStyleCheck.value && !styleList.selection) {
        alert("Please select a paragraph style.");
        return;
    }

    var selectedStyle = styleList.selection
        ? styles[styleList.selection.index]
        : null;

    var beforeText = spaceTypes[beforeList.selection.index].value;
    var afterText = spaceTypes[afterList.selection.index].value;

    var hasBefore = beforeList.selection.index !== 0;
    var hasAfter = afterList.selection.index !== 0;

    // -----------------------------
    // SPACE HELPERS
    // -----------------------------

    var SPACE_RE = /^[ \t\u00A0\u1680\u2000-\u200D\u202F\u205F\u3000\uFEFF]$/;

    function charString(ch) {
        var c;
        try {
            c = ch.contents;
        } catch (e) {
            return null;
        }
        return (typeof c === "string") ? c : null;
    }

    function isSpaceChar(ch) {
        var c = charString(ch);
        return c !== null && c.length === 1 && SPACE_RE.test(c);
    }

    // Index of first real character (just after the auto footnote number)
    function getStartIndex(chars) {
        if (chars.length === 0) return 0;
        var c = charString(chars.item(0));
        if (c === null || c === "\u0004") return 1;
        return 0;
    }

    // Remove spaces in front of the footnote number
    function removeSpacesBeforeNumber(fn) {
        var guard = 0;
        while (guard++ < 500) {
            var chars = fn.texts[0].characters;
            if (chars.length <= 1) break;
            var ch = chars.item(0);
            if (isSpaceChar(ch)) {
                ch.remove();
            } else {
                break;
            }
        }
    }

    // Remove spaces right after the footnote number
    function removeSpacesAfterNumber(fn) {
        var guard = 0;
        while (guard++ < 500) {
            var chars = fn.texts[0].characters;
            var start = getStartIndex(chars);
            if (chars.length <= start) break;
            var ch = chars.item(start);
            if (isSpaceChar(ch)) {
                ch.remove();
            } else {
                break;
            }
        }
    }

    // Insert BEFORE the footnote number
    function insertBeforeNumber(fn) {
        fn.texts[0].insertionPoints.item(0).contents = beforeText;
    }

    // Insert AFTER the footnote number
    function insertAfterNumber(fn) {
        var ft = fn.texts[0];
        var startIdx = getStartIndex(ft.characters);
        ft.insertionPoints.item(startIdx).contents = afterText;
    }

    // -----------------------------
    // PROCESS FOOTNOTES
    // -----------------------------

    var processed = 0;
    var styled = 0;
    var references = 0;
    var errors = 0;
    var firstError = "";
    var firstReference = null;

    app.doScript(
        function () {

            for (var s = 0; s < doc.stories.length; s++) {

                var story = doc.stories[s];

                var footnotes;

                try {
                    footnotes = story.footnotes;
                } catch (e) {
                    continue;
                }

                for (var f = 0; f < footnotes.length; f++) {

                    var fn = footnotes[f];

                    try {

                        if (!fn.isValid) continue;

                        // 1. Remove existing spaces around footnote number
                        if (removeBeforeCheck.value) {
                            removeSpacesBeforeNumber(fn);
                        }

                        if (removeAfterCheck.value) {
                            removeSpacesAfterNumber(fn);
                        }

                        // 2. Apply paragraph style
                        if (applyStyleCheck.value) {

                            var paragraphs = fn.texts[0].paragraphs;

                            for (var p = 0; p < paragraphs.length; p++) {
                                paragraphs[p].appliedParagraphStyle =
                                    selectedStyle;
                                styled++;
                            }
                        }

                        // 3. Insert space/tab around footnote number
                        // "After" first so the "before" position does not shift
                        if (hasAfter) {
                            insertAfterNumber(fn);
                        }

                        if (hasBefore) {
                            insertBeforeNumber(fn);
                        }

                        // Find the footnote reference (read only, main text is not changed)
                        try {
                            var ref = fn.storyOffset;

                            if (ref && ref.isValid) {
                                references++;

                                if (firstReference === null) {
                                    firstReference = ref;
                                }
                            }
                        } catch (e) {}

                        processed++;

                    } catch (e) {
                        errors++;
                        if (!firstError) firstError = e.message + " (line " + e.line + ")";
                    }
                }
            }

        },
        ScriptLanguage.JAVASCRIPT,
        undefined,
        UndoModes.ENTIRE_SCRIPT,
        "Footnote Style Manager"
    );

    // Select first footnote reference
    if (selectRefCheck.value && firstReference !== null) {
        try {
            firstReference.select();
        } catch (e) {}
    }

    alert(
        "FOOTNOTE PROCESS COMPLETED\n\n" +
        "Footnotes processed: " + processed + "\n" +
        "Paragraphs styled: " + styled + "\n" +
        "References found: " + references + "\n" +
        "Errors: " + errors +
        (firstError ? "\n\nFirst error:\n" + firstError : "")
    );

})();