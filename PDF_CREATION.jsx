function main() {

    // ============================================================
    // DOCUMENT CHECK
    // ============================================================

    if (app.documents.length === 0) {
        alert("No document open.");
        return;
    }

    var doc = app.activeDocument;

    if (!doc.saved) {
        alert("Please save the document before running QC.");
        return;
    }

    // ============================================================
    // SAVE APPLICATION STATE
    // ============================================================

    var oldRedraw = true;

    try {
        oldRedraw = app.scriptPreferences.enableRedraw;
        app.scriptPreferences.enableRedraw = false;
    } catch (e) {}

    // ============================================================
    // PATHS
    // ============================================================

    var basePath =
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Composing_Tools";

    var paragraphFile =
        File(basePath + "/Paragraph_style_names.txt");

    var qcFunctionPath =
        basePath + "/qc_funtion";

    var qcRulesFile =
        File(qcFunctionPath + "/QC_Rules.txt");

    var jobOptionsPath =
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Joboption";

    // ============================================================
    // PITSTOP PDF OUTPUT PATHS
    // ============================================================

    var PDF_OUTPUT_PATHS = {

        "Academic": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "Adult": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "Kids": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "HOZ": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "HART": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        },

        "Osprey": {
            "1 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\1CMYK\\PDF_IN",
            "4 Color":
                "\\\\172.20.254.181\\pitstop\\HIGH_RES\\CENGAGE\\4CMYK\\PDF_IN"
        }
    };

    // ============================================================
    // IMAGE SETTINGS
    // ============================================================

    var REQUIRED_IMAGE_SCALE = 100;
    var SCALE_TOLERANCE = 0.01;

    // Minimum effective PPI.
    // Below 300 = FAIL.
    // 300 or above = PASS.
    var MINIMUM_IMAGE_PPI = 300;

    // ============================================================
    // BOOK TYPES
    // ============================================================

    var BOOK_TYPES = [
        "Academic",
        "Adult",
        "Kids",
        "HOZ",
        "HART",
        "Osprey"
    ];

    // ============================================================
    // SELECTION VARIABLES
    // ============================================================

    var selectedBookType = null;
    var selectedColorMode = null;
    var selectedPDFPath = null;

    // ============================================================
    // LOG VARIABLES
    // ============================================================

    var logFile;

    try {
        logFile =
            File(
                doc.fullName.parent.fsName +
                "/QC_Log.txt"
            );
    } catch (e) {
        logFile =
            File(
                Folder.desktop.fsName +
                "/QC_Log.txt"
            );
    }

    var logBuffer = [];

    function log(msg) {
        logBuffer.push(String(msg));
    }

    function flushLog() {

        try {

            logFile.open("w");

            for (
                var i = 0;
                i < logBuffer.length;
                i++
            ) {
                logFile.writeln(logBuffer[i]);
            }

            logFile.close();

        } catch (e) {}
    }

    // ============================================================
    // NORMALIZE
    // ============================================================

    function normalize(str) {

        if (!str) {
            return "";
        }

        return String(str)
            .replace(/^\uFEFF/, "")
            .replace(/\u200B/g, "")
            .replace(/\u00A0/g, " ")
            .replace(/\u2013|\u2014/g, "-")
            .replace(/\s+/g, " ")
            .replace(/^\s+|\s+$/g, "");
    }

    // ============================================================
    // SELECTION DIALOG
    // ============================================================

    function showSelectionDialog() {

        var dialog =
            new Window(
                "dialog",
                "Bloomsbury QC / PDF Export (Created by Santhosh)"
            );

        dialog.orientation = "column";
        dialog.alignChildren = "fill";
        dialog.spacing = 12;
        dialog.margins = 20;

        var title =
            dialog.add(
                "statictext",
                undefined,
                "Select Book Type and PDF Color"
            );

        try {
            title.graphics.font =
                ScriptUI.newFont(
                    "dialog",
                    "BOLD",
                    14
                );
        } catch (e) {}

        var bookGroup =
            dialog.add("group");

        bookGroup.orientation = "row";

        bookGroup.add(
            "statictext",
            undefined,
            "Book Type:"
        );

        var bookDropdown =
            bookGroup.add(
                "dropdownlist",
                undefined,
                BOOK_TYPES
            );

        bookDropdown.preferredSize =
            [180, 28];

        bookDropdown.selection = 0;

        var colorGroup =
            dialog.add("group");

        colorGroup.orientation = "row";

        colorGroup.add(
            "statictext",
            undefined,
            "PDF Color Setting:"
        );

        var colorDropdown =
            colorGroup.add(
                "dropdownlist",
                undefined,
                [
                    "1 Color",
                    "4 Color"
                ]
            );

        colorDropdown.preferredSize =
            [180, 28];

        colorDropdown.selection = 0;

        var info =
            dialog.add(
                "statictext",
                undefined,
                "PDF preset and PitStop output will be selected automatically."
            );

        info.alignment = "center";

        var buttonGroup =
            dialog.add("group");

        buttonGroup.alignment = "center";

        var okButton =
            buttonGroup.add(
                "button",
                undefined,
                "OK"
            );

        var cancelButton =
            buttonGroup.add(
                "button",
                undefined,
                "Cancel"
            );

        okButton.preferredSize =
            [110, 35];

        cancelButton.preferredSize =
            [110, 35];

        okButton.onClick =
            function () {

                if (!bookDropdown.selection) {
                    alert("Please select a Book Type.");
                    return;
                }

                if (!colorDropdown.selection) {
                    alert("Please select PDF Color.");
                    return;
                }

                selectedBookType =
                    String(
                        bookDropdown.selection.text
                    );

                selectedColorMode =
                    String(
                        colorDropdown.selection.text
                    );

                if (
                    !PDF_OUTPUT_PATHS[selectedBookType] ||
                    !PDF_OUTPUT_PATHS[selectedBookType][selectedColorMode]
                ) {

                    alert(
                        "PDF output path is not defined for:\n\n" +
                        selectedBookType +
                        "\n" +
                        selectedColorMode
                    );

                    return;
                }

                selectedPDFPath =
                    PDF_OUTPUT_PATHS[selectedBookType][
                        selectedColorMode
                    ];

                dialog.close(1);
            };

        cancelButton.onClick =
            function () {
                dialog.close(0);
            };

        dialog.defaultElement =
            okButton;

        dialog.cancelElement =
            cancelButton;

        var result =
            dialog.show();

        if (
            result !== 1 ||
            selectedBookType === null ||
            selectedColorMode === null
        ) {

            alert("Selection cancelled.");
            return false;
        }

        return true;
    }

    // ============================================================
    // SELECTION
    // ============================================================

    if (!showSelectionDialog()) {

        try {
            app.scriptPreferences.enableRedraw =
                oldRedraw;
        } catch (e) {}

        return;
    }

    // ============================================================
    // INITIAL LOG
    // ============================================================

    function initLog() {

        logBuffer = [];

        log(
            "============================================================"
        );

        log("QC LOG");

        log(
            "============================================================"
        );

        log(
            "Document: " +
            doc.name
        );

        log(
            "Book Type: " +
            selectedBookType
        );

        log(
            "Color Mode: " +
            selectedColorMode
        );

        log(
            "PDF Output Path: " +
            selectedPDFPath
        );

        log(
            "============================================================"
        );

        log("");
    }

    initLog();

    // ============================================================
    // READ TEXT FILE
    // ============================================================

    function readList(file) {

        if (!file.exists) {

            throw new Error(
                "Required file not found:\n\n" +
                file.fsName
            );
        }

        var arr = [];

        try {

            file.open("r");

            while (!file.eof) {

                var line =
                    normalize(
                        file.readln()
                    );

                if (line !== "") {
                    arr.push(line);
                }
            }

        } finally {

            try {
                file.close();
            } catch (e) {}
        }

        return arr;
    }

    // ============================================================
    // ARRAY TO MAP
    // ============================================================

    function toMap(arr) {

        var map = {};

        for (
            var i = 0;
            i < arr.length;
            i++
        ) {
            map[arr[i]] = true;
        }

        return map;
    }

    // ============================================================
    // READ QC RULES
    // ============================================================

    function readQCRules(file) {

        if (!file.exists) {

            throw new Error(
                "QC_Rules.txt not found:\n\n" +
                file.fsName
            );
        }

        var rules = {};
        var currentBook = null;

        try {

            file.open("r");

            while (!file.eof) {

                var line =
                    normalize(
                        file.readln()
                    );

                if (
                    line === "" ||
                    line.charAt(0) === "#"
                ) {
                    continue;
                }

                if (
                    line.charAt(0) === "[" &&
                    line.charAt(line.length - 1) === "]"
                ) {

                    currentBook =
                        normalize(
                            line.substring(
                                1,
                                line.length - 1
                            )
                        );

                    rules[currentBook] = {};

                    continue;
                }

                if (!currentBook) {
                    continue;
                }

                var separator =
                    line.indexOf("|");

                if (separator === -1) {
                    continue;
                }

                var functionName =
                    normalize(
                        line.substring(
                            0,
                            separator
                        )
                    );

                var behavior =
                    normalize(
                        line.substring(
                            separator + 1
                        )
                    ).toUpperCase();

                if (
                    functionName !== ""
                ) {

                    rules[currentBook][
                        functionName
                    ] = behavior;
                }
            }

        } finally {

            try {
                file.close();
            } catch (e) {}
        }

        return rules;
    }

    // ============================================================
    // GET RULE
    // ============================================================

    function getRule(
        rules,
        book,
        functionName
    ) {

        if (
            rules[book] &&
            rules[book][functionName]
        ) {

            return rules[book][functionName];
        }

        return "PASSFAIL";
    }

    // ============================================================
    // GET USED PARAGRAPH STYLES
    // ============================================================

    function getUsedParagraphStyles(doc) {

        var result = [];
        var seen = {};

        var stories =
            doc.stories
                .everyItem()
                .getElements();

        for (
            var i = 0;
            i < stories.length;
            i++
        ) {

            var paragraphs;

            try {

                paragraphs =
                    stories[i]
                        .paragraphs
                        .everyItem()
                        .getElements();

            } catch (e) {
                continue;
            }

            for (
                var j = 0;
                j < paragraphs.length;
                j++
            ) {

                try {

                    var style =
                        paragraphs[j]
                            .appliedParagraphStyle;

                    if (
                        !style ||
                        !style.isValid
                    ) {
                        continue;
                    }

                    var name =
                        normalize(style.name);

                    if (
                        name !== "" &&
                        name !== "[No paragraph style]" &&
                        name !== "[Basic Paragraph]" &&
                        !seen[name]
                    ) {

                        seen[name] = true;
                        result.push(name);
                    }

                } catch (e) {}
            }
        }

        result.sort();

        return result;
    }

    // ============================================================
    // EXTRA PARAGRAPH STYLES
    // ============================================================

    function findExtra(
        allowedMap,
        usedItems
    ) {

        var extra = [];
        var seen = {};

        for (
            var i = 0;
            i < usedItems.length;
            i++
        ) {

            var name =
                usedItems[i];

            if (
                !allowedMap[name] &&
                !seen[name]
            ) {

                seen[name] = true;
                extra.push(name);
            }
        }

        return extra;
    }

    // ============================================================
    // OVERSET TEXT
    // ============================================================

    function getOversetText(doc) {

        var result = [];
        var seen = {};

        var textFrames;

        try {

            textFrames =
                doc.textFrames
                    .everyItem()
                    .getElements();

        } catch (e) {
            textFrames = [];
        }

        for (
            var i = 0;
            i < textFrames.length;
            i++
        ) {

            try {

                var frame =
                    textFrames[i];

                if (
                    !frame ||
                    !frame.isValid ||
                    !frame.overflows
                ) {
                    continue;
                }

                var pageName = "Unknown";

                try {

                    if (
                        frame.parentPage &&
                        frame.parentPage.isValid
                    ) {

                        pageName =
                            String(
                                frame.parentPage.name
                            );
                    }

                } catch (e) {}

                var key =
                    frame.id +
                    "|" +
                    pageName;

                if (seen[key]) {
                    continue;
                }

                seen[key] = true;

                result.push({
                    page: pageName,
                    name:
                        "Text Frame " +
                        frame.id
                });

            } catch (e) {

                log(
                    "OVERSET TEXT CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // MISSING FONTS
    // ============================================================

    function getMissingFonts(doc) {

        var result = [];
        var seen = {};

        var fonts;

        try {

            fonts =
                doc.fonts
                    .everyItem()
                    .getElements();

        } catch (e) {
            fonts = [];
        }

        for (
            var i = 0;
            i < fonts.length;
            i++
        ) {

            try {

                var font =
                    fonts[i];

                if (
                    !font ||
                    !font.isValid
                ) {
                    continue;
                }

                var missing = false;

                try {

                    if (
                        font.status ===
                        FontStatus.MISSING
                    ) {
                        missing = true;
                    }

                } catch (e) {

                    try {

                        if (
                            String(font.status)
                                .toLowerCase()
                                .indexOf("missing") !== -1
                        ) {
                            missing = true;
                        }

                    } catch (e2) {}
                }

                if (!missing) {
                    continue;
                }

                var family = "Unknown";

                try {
                    family =
                        String(font.fontFamily);
                } catch (e) {

                    try {
                        family =
                            String(font.name);
                    } catch (e2) {}
                }

                if (!seen[family]) {

                    seen[family] = true;

                    result.push({
                        family: family,
                        name: family
                    });
                }

            } catch (e) {

                log(
                    "MISSING FONT CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // FONT TYPE
    // ============================================================

    function getFontType(font) {

        try {

            var value =
                Number(font.fontType);

            switch (value) {

                case 1718898502:
                    return "OpenType CFF";

                case 1718898505:
                    return "OpenType CID";

                case 1718898516:
                    return "OpenType TT";

                case 1718899796:
                    return "TrueType";

                case 1718899761:
                    return "Type 1";

                case 1718895433:
                    return "CID";

                case 1718894932:
                    return "ATC";

                case 1718895209:
                    return "Bitmap";

                case 1718898499:
                    return "OCF";
            }

        } catch (e) {}

        try {

            var typeText =
                String(font.fontType);

            if (
                typeText
                    .toLowerCase()
                    .indexOf("opentype") !== -1
            ) {
                return "OpenType";
            }

            return typeText;

        } catch (e) {

            return "Unknown";
        }
    }

    // ============================================================
    // USED FONT
    // ============================================================

    function getUsedFonts(doc) {

        var result = [];
        var seen = {};

        var fonts;

        try {

            fonts =
                doc.fonts
                    .everyItem()
                    .getElements();

        } catch (e) {
            fonts = [];
        }

        for (
            var i = 0;
            i < fonts.length;
            i++
        ) {

            try {

                var font =
                    fonts[i];

                if (
                    !font ||
                    !font.isValid
                ) {
                    continue;
                }

                try {

                    if (
                        font.status ===
                        FontStatus.MISSING
                    ) {
                        continue;
                    }

                } catch (e) {}

                var fontType =
                    getFontType(font);

                var typeLower =
                    String(fontType)
                        .toLowerCase();

                if (
                    typeLower.indexOf(
                        "opentype"
                    ) !== -1
                ) {
                    continue;
                }

                var family = "Unknown";

                try {
                    family =
                        String(font.fontFamily);
                } catch (e) {

                    try {
                        family =
                            String(font.name);
                    } catch (e2) {}
                }

                var key =
                    family +
                    "|" +
                    fontType;

                if (!seen[key]) {

                    seen[key] = true;

                    result.push({
                        family: family,
                        type: fontType,
                        name:
                            family +
                            " | " +
                            fontType
                    });
                }

            } catch (e) {

                log(
                    "USED FONT CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // MISSING GLYPHS
    // ============================================================

    function getGlyphPage(item) {

        try {

            var frames =
                item.parentTextFrames;

            if (
                frames &&
                frames.length
            ) {

                for (
                    var i = 0;
                    i < frames.length;
                    i++
                ) {

                    try {

                        if (
                            frames[i].parentPage &&
                            frames[i].parentPage.isValid
                        ) {

                            return String(
                                frames[i].parentPage.name
                            );
                        }

                    } catch (e) {}
                }
            }

        } catch (e) {}

        return "Unknown";
    }

    function getMissingGlyphs(doc) {

        var result = [];
        var seen = {};

        var fonts;

        try {

            fonts =
                doc.fonts
                    .everyItem()
                    .getElements();

        } catch (e) {
            fonts = [];
        }

        for (
            var f = 0;
            f < fonts.length;
            f++
        ) {

            try {

                var font =
                    fonts[f];

                if (
                    !font ||
                    !font.isValid
                ) {
                    continue;
                }

                app.findGlyphPreferences =
                    NothingEnum.nothing;

                app.findGlyphPreferences.glyphID =
                    0;

                try {
                    app.findGlyphPreferences.appliedFont =
                        font;
                } catch (e) {}

                var found = [];

                try {
                    found = doc.findGlyph();
                } catch (e) {
                    found = [];
                }

                for (
                    var i = 0;
                    i < found.length;
                    i++
                ) {

                    try {

                        var item =
                            found[i];

                        if (
                            !item ||
                            !item.isValid
                        ) {
                            continue;
                        }

                        var storyID = "UNKNOWN";
                        var index = "UNKNOWN";

                        try {
                            storyID =
                                item.parentStory.id;
                        } catch (e) {}

                        try {
                            index =
                                item.index;
                        } catch (e) {}

                        var key =
                            storyID +
                            "|" +
                            index;

                        if (seen[key]) {
                            continue;
                        }

                        seen[key] = true;

                        result.push({
                            page:
                                getGlyphPage(item)
                        });

                    } catch (e) {}
                }

            } catch (e) {}
        }

        try {
            app.findGlyphPreferences =
                NothingEnum.nothing;
        } catch (e) {}

        return result;
    }

    // ============================================================
    // MISSING IMAGES
    // ============================================================

    function getMissingImages(doc) {

        var result = [];
        var seen = {};

        var links;

        try {

            links =
                doc.links
                    .everyItem()
                    .getElements();

        } catch (e) {
            links = [];
        }

        for (
            var i = 0;
            i < links.length;
            i++
        ) {

            try {

                var link =
                    links[i];

                if (
                    link.status ===
                    LinkStatus.LINK_MISSING
                ) {

                    var key =
                        link.name +
                        "|" +
                        link.index;

                    if (!seen[key]) {

                        seen[key] = true;

                        result.push({
                            name: link.name
                        });
                    }
                }

            } catch (e) {}
        }

        return result;
    }

    // ============================================================
    // MODIFIED / OUT-OF-DATE LINKS
    // ============================================================

    function getModifiedLinks(doc) {

        var result = [];
        var seen = {};

        var links;

        try {

            links =
                doc.links
                    .everyItem()
                    .getElements();

        } catch (e) {
            links = [];
        }

        for (
            var i = 0;
            i < links.length;
            i++
        ) {

            try {

                var link =
                    links[i];

                var modified = false;

                try {

                    if (
                        link.status ===
                        LinkStatus.LINK_OUT_OF_DATE
                    ) {
                        modified = true;
                    }

                } catch (e) {}

                if (!modified) {

                    try {

                        var statusText =
                            String(
                                link.status
                            ).toLowerCase();

                        if (
                            statusText.indexOf(
                                "out_of_date"
                            ) !== -1 ||
                            statusText.indexOf(
                                "out of date"
                            ) !== -1 ||
                            statusText.indexOf(
                                "modified"
                            ) !== -1
                        ) {
                            modified = true;
                        }

                    } catch (e) {}
                }

                if (!modified) {
                    continue;
                }

                var key =
                    link.name +
                    "|" +
                    link.index;

                if (!seen[key]) {

                    seen[key] = true;

                    result.push({
                        name: link.name
                    });
                }

            } catch (e) {

                log(
                    "MODIFIED LINK CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // GRAPHIC PAGE
    // ============================================================

    function getGraphicPage(graphic) {

        try {

            if (
                graphic.parentPage &&
                graphic.parentPage.isValid
            ) {

                return String(
                    graphic.parentPage.name
                );
            }

        } catch (e) {}

        try {

            var parent =
                graphic.parent;

            if (
                parent &&
                parent.parentPage &&
                parent.parentPage.isValid
            ) {

                return String(
                    parent.parentPage.name
                );
            }

        } catch (e) {}

        return "Unknown";
    }

    // ============================================================
    // GRAPHIC NAME
    // ============================================================

    function getGraphicName(graphic) {

        try {

            if (graphic.itemLink) {

                return String(
                    graphic.itemLink.name
                );
            }

        } catch (e) {}

        return "Embedded / Unlinked Image";
    }

    // ============================================================
    // IMAGE SCALING
    // ============================================================

    function getWrongImageScaling(doc) {

        var result = [];

        var graphics;

        try {
            graphics = doc.allGraphics;
        } catch (e) {
            graphics = [];
        }

        for (
            var i = 0;
            i < graphics.length;
            i++
        ) {

            try {

                var graphic =
                    graphics[i];

                if (
                    !graphic ||
                    !graphic.isValid
                ) {
                    continue;
                }

                var hScale =
                    Number(
                        graphic.absoluteHorizontalScale
                    );

                var vScale =
                    Number(
                        graphic.absoluteVerticalScale
                    );

                if (
                    isNaN(hScale) ||
                    isNaN(vScale)
                ) {

                    result.push({
                        page:
                            getGraphicPage(graphic),
                        name:
                            getGraphicName(graphic),
                        horizontal:
                            hScale,
                        vertical:
                            vScale,
                        reason:
                            "Unable to determine graphic scale"
                    });

                    continue;
                }

                if (
                    Math.abs(
                        hScale -
                        REQUIRED_IMAGE_SCALE
                    ) > SCALE_TOLERANCE ||
                    Math.abs(
                        vScale -
                        REQUIRED_IMAGE_SCALE
                    ) > SCALE_TOLERANCE
                ) {

                    result.push({
                        page:
                            getGraphicPage(graphic),
                        name:
                            getGraphicName(graphic),
                        horizontal:
                            hScale,
                        vertical:
                            vScale,
                        reason:
                            "Graphic is not 100% / 100%"
                    });
                }

            } catch (e) {}
        }

        return result;
    }

    // ============================================================
    // IMAGE PPI
    // BELOW 300 = FAIL
    // 300 OR ABOVE = PASS
    // ============================================================

    function getWrongImagePPI(doc) {

        var result = [];

        var graphics;

        try {
            graphics = doc.allGraphics;
        } catch (e) {
            graphics = [];
        }

        for (
            var i = 0;
            i < graphics.length;
            i++
        ) {

            try {

                var graphic =
                    graphics[i];

                if (
                    !graphic ||
                    !graphic.isValid
                ) {
                    continue;
                }

                var effectivePPIH = null;
                var effectivePPIV = null;
                var actualPPIH = null;
                var actualPPIV = null;

                // ------------------------------------------------
                // EFFECTIVE PPI
                // ------------------------------------------------

                try {

                    var effective =
                        graphic.effectivePpi;

                    if (
                        effective &&
                        effective.length >= 2
                    ) {

                        effectivePPIH =
                            Number(effective[0]);

                        effectivePPIV =
                            Number(effective[1]);
                    }

                } catch (e) {}

                // ------------------------------------------------
                // ACTUAL PPI
                // ------------------------------------------------

                try {

                    var actual =
                        graphic.actualPpi;

                    if (
                        actual &&
                        actual.length >= 2
                    ) {

                        actualPPIH =
                            Number(actual[0]);

                        actualPPIV =
                            Number(actual[1]);
                    }

                } catch (e) {}

                var wrong = false;
                var reason = "";

                // ------------------------------------------------
                // PPI VALIDATION
                // BELOW 300 = FAIL
                // 300 OR ABOVE = PASS
                // ------------------------------------------------

                if (
                    effectivePPIH === null ||
                    effectivePPIV === null ||
                    isNaN(effectivePPIH) ||
                    isNaN(effectivePPIV)
                ) {

                    wrong = true;

                    reason =
                        "Unable to determine effective PPI";

                } else if (
                    effectivePPIH < MINIMUM_IMAGE_PPI ||
                    effectivePPIV < MINIMUM_IMAGE_PPI
                ) {

                    wrong = true;

                    reason =
                        "Effective PPI is below " +
                        MINIMUM_IMAGE_PPI +
                        " PPI";
                }

                if (wrong) {

                    result.push({

                        page:
                            getGraphicPage(graphic),

                        name:
                            getGraphicName(graphic),

                        effectivePPIH:
                            effectivePPIH,

                        effectivePPIV:
                            effectivePPIV,

                        actualPPIH:
                            actualPPIH,

                        actualPPIV:
                            actualPPIV,

                        reason:
                            reason
                    });
                }

            } catch (e) {}
        }

        return result;
    }

    // ============================================================
    // USED COLORS
    // ============================================================

    function getUsedColors(doc) {

        var result = [];
        var seen = {};

        function addColor(color) {

            try {

                if (
                    !color ||
                    !color.isValid
                ) {
                    return;
                }

                var name =
                    normalize(color.name);

                if (
                    name === "" ||
                    name === "[None]" ||
                    name === "None"
                ) {
                    return;
                }

                if (!seen[name]) {

                    seen[name] = true;
                    result.push(name);
                }

            } catch (e) {}
        }

        function addPropertyColor(
            object,
            propertyName
        ) {

            try {

                var value =
                    object[propertyName];

                if (
                    value !== undefined
                ) {
                    addColor(value);
                }

            } catch (e) {}
        }

        var pageItems = [];

        try {

            pageItems =
                doc.allPageItems;

        } catch (e) {}

        for (
            var i = 0;
            i < pageItems.length;
            i++
        ) {

            var item =
                pageItems[i];

            addPropertyColor(item, "fillColor");
            addPropertyColor(item, "strokeColor");
            addPropertyColor(item, "topEdgeStrokeColor");
            addPropertyColor(item, "bottomEdgeStrokeColor");
            addPropertyColor(item, "leftEdgeStrokeColor");
            addPropertyColor(item, "rightEdgeStrokeColor");
            addPropertyColor(item, "diagonalLineStrokeColor");
        }

        var stories = [];

        try {

            stories =
                doc.stories
                    .everyItem()
                    .getElements();

        } catch (e) {}

        for (
            var s = 0;
            s < stories.length;
            s++
        ) {

            try {

                var ranges =
                    stories[s]
                        .textStyleRanges
                        .everyItem()
                        .getElements();

                for (
                    var r = 0;
                    r < ranges.length;
                    r++
                ) {

                    addPropertyColor(
                        ranges[r],
                        "fillColor"
                    );

                    addPropertyColor(
                        ranges[r],
                        "strokeColor"
                    );
                }

            } catch (e) {}

            try {

                var tables =
                    stories[s]
                        .tables
                        .everyItem()
                        .getElements();

                for (
                    var t = 0;
                    t < tables.length;
                    t++
                ) {

                    var table =
                        tables[t];

                    addPropertyColor(table, "fillColor");
                    addPropertyColor(table, "strokeColor");

                    var cells =
                        table.cells
                            .everyItem()
                            .getElements();

                    for (
                        var c = 0;
                        c < cells.length;
                        c++
                    ) {

                        var cell =
                            cells[c];

                        addPropertyColor(cell, "fillColor");
                        addPropertyColor(cell, "strokeColor");
                        addPropertyColor(cell, "topEdgeStrokeColor");
                        addPropertyColor(cell, "bottomEdgeStrokeColor");
                        addPropertyColor(cell, "leftEdgeStrokeColor");
                        addPropertyColor(cell, "rightEdgeStrokeColor");
                    }
                }

            } catch (e) {}
        }

        try {

            var gradients =
                doc.gradients
                    .everyItem()
                    .getElements();

            for (
                var g = 0;
                g < gradients.length;
                g++
            ) {

                try {

                    var stops =
                        gradients[g]
                            .gradientStops
                            .everyItem()
                            .getElements();

                    for (
                        var gs = 0;
                        gs < stops.length;
                        gs++
                    ) {

                        addPropertyColor(
                            stops[gs],
                            "stopColor"
                        );
                    }

                } catch (e) {}
            }

        } catch (e) {}

        var allSwatches = [];

        try {

            var swatches =
                doc.swatches
                    .everyItem()
                    .getElements();

            for (
                var sw = 0;
                sw < swatches.length;
                sw++
            ) {

                try {

                    var swatchName =
                        normalize(
                            swatches[sw].name
                        );

                    if (
                        swatchName !== "" &&
                        swatchName !== "[None]" &&
                        swatchName !== "None"
                    ) {

                        allSwatches.push(
                            swatchName
                        );
                    }

                } catch (e) {}
            }

        } catch (e) {}

        result.sort();
        allSwatches.sort();

        return {
            used: result,
            swatches: allSwatches
        };
    }

    // ============================================================
    // COLOR QC
    // ============================================================

    function getColorQCResult(colorData) {

        var used =
            colorData.used;

        var allowed = true;
        var invalidColors = [];

        if (
            selectedColorMode ===
            "1 Color"
        ) {

            for (
                var i = 0;
                i < used.length;
                i++
            ) {

                var colorName =
                    normalize(
                        used[i]
                    ).toLowerCase();

                // ------------------------------------------------
                // 1 COLOR:
                // ONLY BLACK AND PAPER ARE ALLOWED
                // ------------------------------------------------

                if (
                    colorName !== "black" &&
                    colorName !== "paper"
                ) {

                    allowed = false;

                    invalidColors.push(
                        used[i]
                    );
                }
            }
        }

        return {
            pass: allowed,
            invalid: invalidColors
        };
    }

    // ============================================================
    // HIDDEN FRAME ONLY
    // ============================================================

    function getHiddenTextFrames(doc) {

        var result = [];
        var seen = {};

        // --------------------------------------------------------
        // PAGE
        // --------------------------------------------------------

        function getFramePage(frame) {

            try {

                if (
                    frame.parentPage &&
                    frame.parentPage.isValid
                ) {

                    return String(
                        frame.parentPage.name
                    );
                }

            } catch (e) {}

            return "Unknown";
        }

        // --------------------------------------------------------
        // FRAME NAME
        // --------------------------------------------------------

        function getFrameName(frame) {

            var frameID =
                "Unknown";

            try {

                frameID =
                    String(frame.id);

            } catch (e) {}

            var label = "";

            try {

                if (
                    frame.label &&
                    String(frame.label) !== ""
                ) {

                    label =
                        " | Label: " +
                        String(frame.label);
                }

            } catch (e) {}

            return (
                "Text Frame | ID: " +
                frameID +
                label
            );
        }

        // --------------------------------------------------------
        // GET TEXT FRAMES
        // --------------------------------------------------------

        var textFrames = [];

        try {

            textFrames =
                doc.textFrames
                    .everyItem()
                    .getElements();

        } catch (e) {

            log(
                "HIDDEN FRAME COLLECTION ERROR: " +
                e.toString()
            );

            return result;
        }

        // --------------------------------------------------------
        // CHECK TEXT FRAMES
        // --------------------------------------------------------

        for (
            var i = 0;
            i < textFrames.length;
            i++
        ) {

            try {

                var frame =
                    textFrames[i];

                if (
                    !frame ||
                    !frame.isValid
                ) {
                    continue;
                }

                var hidden =
                    false;

                try {

                    if (
                        frame.visible === false
                    ) {

                        hidden = true;
                    }

                } catch (e) {}

                if (!hidden) {
                    continue;
                }

                var frameID =
                    "UNKNOWN";

                try {

                    frameID =
                        String(frame.id);

                } catch (e) {}

                var key =
                    "HIDDEN_FRAME|" +
                    frameID;

                if (seen[key]) {
                    continue;
                }

                seen[key] = true;

                result.push({

                    type:
                        "HIDDEN FRAME",

                    page:
                        getFramePage(frame),

                    name:
                        getFrameName(frame),

                    reason:
                        "Text frame visibility is OFF"
                });

            } catch (e) {

                log(
                    "HIDDEN FRAME CHECK ERROR: " +
                    e.toString()
                );
            }
        }

        return result;
    }

    // ============================================================
    // LOG RESULT HEADER
    // ============================================================

    function logResultHeader(
        title,
        behavior
    ) {

        log(
            "============================================================"
        );

        log(
            "[" +
            title +
            "]"
        );

        log(
            "QC Rule: " +
            behavior
        );

        log(
            "============================================================"
        );
    }

    // ============================================================
    // GENERIC RESULT STATUS
    // ============================================================

    function resultWord(
        count,
        behavior
    ) {

        if (count === 0) {
            return "PASS";
        }

        if (
            behavior ===
            "WARNING"
        ) {
            return "WARNING";
        }

        if (
            behavior ===
            "INFO"
        ) {
            return "INFO";
        }

        return "FAIL";
    }

    // ============================================================
    // LOG FUNCTIONS
    // ============================================================

    function logParagraphStyles(items, behavior) {

        logResultHeader("PARAGRAPH STYLES", behavior);

        if (items.length === 0) {
            log("PASS - No extra paragraph styles found.");
        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " extra paragraph style(s) found."
            );

            for (var i = 0; i < items.length; i++) {
                log("- " + items[i]);
            }
        }

        log("");
    }

    function logOverset(items, behavior) {

        logResultHeader("OVERSET TEXT", behavior);

        if (items.length === 0) {
            log("PASS - No overset text found.");
        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " overset text frame(s) found."
            );

            for (var i = 0; i < items.length; i++) {

                log(
                    "- " +
                    items[i].name +
                    " | Page: " +
                    items[i].page
                );
            }
        }

        log("");
    }

    function logMissingFonts(items, behavior) {

        logResultHeader("MISSING FONTS", behavior);

        if (items.length === 0) {
            log("PASS - No missing fonts found.");
        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " missing font(s) found."
            );

            for (var i = 0; i < items.length; i++) {
                log("- " + items[i].name);
            }
        }

        log("");
    }

    function logUsedFonts(items, behavior) {

        logResultHeader("USED FONT", behavior);

        if (items.length === 0) {
            log("PASS - All used fonts are OpenType.");
        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " non-OpenType font(s) found."
            );

            for (var i = 0; i < items.length; i++) {
                log("- " + items[i].name);
            }
        }

        log("");
    }

    function logMissingGlyphs(items, behavior) {

        logResultHeader("MISSING GLYPHS", behavior);

        if (items.length === 0) {
            log("PASS - No missing glyphs found.");
        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " missing glyph(s) found."
            );

            for (var i = 0; i < items.length; i++) {
                log("- Page: " + items[i].page);
            }
        }

        log("");
    }

    function logMissingImages(items, behavior) {

        logResultHeader("MISSING IMAGES", behavior);

        if (items.length === 0) {
            log("PASS - No missing images found.");
        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " missing image(s) found."
            );

            for (var i = 0; i < items.length; i++) {
                log("- " + items[i].name);
            }
        }

        log("");
    }

    function logModifiedLinks(items, behavior) {

        logResultHeader("MODIFIED LINKS", behavior);

        if (items.length === 0) {

            log(
                "PASS - No modified / out-of-date links found."
            );

        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " modified / out-of-date link(s) found."
            );

            for (var i = 0; i < items.length; i++) {
                log("- " + items[i].name);
            }
        }

        log("");
    }

    function logImageScaling(items, behavior) {

        logResultHeader("IMAGE SCALING", behavior);

        if (items.length === 0) {

            log(
                "PASS - All images are at 100% / 100%."
            );

        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " image(s) are not at 100% / 100%."
            );

            for (var i = 0; i < items.length; i++) {

                log(
                    "- Page: " +
                    items[i].page +
                    " | " +
                    items[i].name +
                    " | H: " +
                    Number(items[i].horizontal).toFixed(2) +
                    "% | V: " +
                    Number(items[i].vertical).toFixed(2) +
                    "%"
                );
            }
        }

        log("");
    }

    function logImagePPI(items, behavior) {

        logResultHeader("IMAGE PPI", behavior);

        if (items.length === 0) {

            log(
                "PASS - All images are at least " +
                MINIMUM_IMAGE_PPI +
                " x " +
                MINIMUM_IMAGE_PPI +
                " PPI effective resolution."
            );

        } else {

            log(
                resultWord(items.length, behavior) +
                " - " +
                items.length +
                " image(s) are below " +
                MINIMUM_IMAGE_PPI +
                " PPI effective resolution."
            );

            for (var i = 0; i < items.length; i++) {

                var eh =
                    items[i].effectivePPIH;

                var ev =
                    items[i].effectivePPIV;

                var effective =
                    (
                        eh === null ||
                        ev === null ||
                        isNaN(eh) ||
                        isNaN(ev)
                    )
                    ?
                    "UNKNOWN"
                    :
                    Number(eh).toFixed(2) +
                    " x " +
                    Number(ev).toFixed(2);

                log(
                    "- Page: " +
                    items[i].page +
                    " | " +
                    items[i].name +
                    " | Effective PPI: " +
                    effective +
                    " | " +
                    items[i].reason
                );
            }
        }

        log("");
    }

    function logColors(
        colorData,
        behavior,
        colorQC
    ) {

        logResultHeader("USED COLORS", behavior);

        log("Document Swatches:");

        if (colorData.swatches.length === 0) {

            log("- No swatches found.");

        } else {

            for (
                var i = 0;
                i < colorData.swatches.length;
                i++
            ) {

                log(
                    "- " +
                    colorData.swatches[i]
                );
            }
        }

        log("");

        log("Colors Used in Document:");

        if (colorData.used.length === 0) {

            log("- No used colors detected.");

        } else {

            for (
                var u = 0;
                u < colorData.used.length;
                u++
            ) {

                log(
                    "- " +
                    colorData.used[u]
                );
            }
        }

        log("");

        if (
            selectedColorMode ===
            "1 Color"
        ) {

            if (colorQC.pass) {

                log(
                    "PASS - 1 Color selected and only Black/Paper are used."
                );

            } else {

                log(
                    "FAIL - 1 Color selected, but non-Black/Paper color(s) are used."
                );

                for (
                    var b = 0;
                    b < colorQC.invalid.length;
                    b++
                ) {

                    log(
                        "- Not allowed in 1 Color: " +
                        colorQC.invalid[b]
                    );
                }
            }

        } else {

            log(
                "PASS - 4 Color selected. All document colors are allowed."
            );
        }

        log("");
    }

    // ============================================================
    // LOG HIDDEN FRAME
    // ============================================================

    function logHiddenTextFrames(
        items,
        behavior
    ) {

        logResultHeader(
            "HIDDEN FRAME",
            behavior
        );

        if (items.length === 0) {

            log(
                "PASS - No hidden text frames found."
            );

        } else {

            log(
                resultWord(
                    items.length,
                    behavior
                ) +
                " - " +
                items.length +
                " hidden text frame(s) found."
            );

            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                log(
                    "- " +
                    items[i].type +
                    " | Page: " +
                    items[i].page +
                    " | " +
                    items[i].name +
                    " | Reason: " +
                    items[i].reason
                );
            }
        }

        log("");
    }

    // ============================================================
    // BLOCKING CHECK
    // ============================================================

    function isBlocking(
        count,
        behavior
    ) {

        if (count === 0) {
            return false;
        }

        return (
            behavior ===
            "PASSFAIL"
        );
    }

    // ============================================================
    // JOBOPTIONS NAME
    // ============================================================

    function getJobOptionsName() {

        var colorCode =
            selectedColorMode === "1 Color"
            ?
            "1C"
            :
            "4C";

        return (
            "Bloomsbury_NON-XEP_" +
            selectedBookType +
            "_" +
            colorCode +
            "_Print.joboptions"
        );
    }

    // ============================================================
    // GET PDF PRESET
    // ============================================================

    function getBloomsburyPDFPreset() {

        var jobOptionsName =
            getJobOptionsName();

        var jobOptionsFile =
            File(
                jobOptionsPath +
                "/" +
                jobOptionsName
            );

        log("Expected PDF joboptions:");
        log(jobOptionsFile.fsName);

        if (!jobOptionsFile.exists) {

            throw new Error(
                "PDF joboptions file not found.\n\n" +
                "Book Type: " +
                selectedBookType +
                "\n" +
                "Color: " +
                selectedColorMode +
                "\n\n" +
                "Expected file:\n" +
                jobOptionsFile.fsName
            );
        }

        var preset = null;

        var presetName =
            jobOptionsName.replace(
                /\.joboptions$/i,
                ""
            );

        try {

            preset =
                app.pdfExportPresets.itemByName(
                    presetName
                );

            if (
                !preset ||
                !preset.isValid
            ) {
                preset = null;
            }

        } catch (e) {

            preset = null;
        }

        if (!preset) {

            try {

                app.importFile(
                    ExportPresetFormat.PDF_EXPORT_PRESETS_FORMAT,
                    jobOptionsFile
                );

            } catch (e) {

                throw new Error(
                    "Unable to import PDF joboptions.\n\n" +
                    jobOptionsFile.fsName +
                    "\n\n" +
                    e.toString()
                );
            }
        }

        try {

            preset =
                app.pdfExportPresets.itemByName(
                    presetName
                );

            if (
                !preset ||
                !preset.isValid
            ) {

                throw new Error(
                    "Preset not found after import."
                );
            }

        } catch (e) {

            throw new Error(
                "PDF preset verification failed.\n\n" +
                "Preset: " +
                presetName +
                "\n\n" +
                e.toString()
            );
        }

        log(
            "PDF preset ready: " +
            preset.name
        );

        return preset;
    }

    // ============================================================
    // MAIN QC
    // ============================================================

    try {

        // --------------------------------------------------------
        // READ QC RULES
        // --------------------------------------------------------

        var qcRules =
            readQCRules(
                qcRulesFile
            );

        log(
            "QC Rules File: " +
            qcRulesFile.fsName
        );

        log("");

        if (!qcRules[selectedBookType]) {

            throw new Error(
                "No QC rules found for Book Type:\n\n" +
                selectedBookType +
                "\n\nAdd [" +
                selectedBookType +
                "] to:\n" +
                qcRulesFile.fsName
            );
        }

        // --------------------------------------------------------
        // PARAGRAPH STYLES
        // --------------------------------------------------------

        var allowedPara =
            toMap(
                readList(
                    paragraphFile
                )
            );

        var paraUsed =
            getUsedParagraphStyles(
                doc
            );

        var paraExtra =
            findExtra(
                allowedPara,
                paraUsed
            );

        // --------------------------------------------------------
        // ALL QC DATA
        // --------------------------------------------------------

        var oversetText =
            getOversetText(doc);

        var missingFonts =
            getMissingFonts(doc);

        var usedFonts =
            getUsedFonts(doc);

        var missingGlyphs =
            getMissingGlyphs(doc);

        var missingImages =
            getMissingImages(doc);

        var modifiedLinks =
            getModifiedLinks(doc);

        var wrongImageScaling =
            getWrongImageScaling(doc);

        var wrongImagePPI =
            getWrongImagePPI(doc);

        var colorsData =
            getUsedColors(doc);

        var colorQC =
            getColorQCResult(
                colorsData
            );

        // --------------------------------------------------------
        // HIDDEN FRAME ONLY
        // --------------------------------------------------------

        var hiddenTextFrames =
            getHiddenTextFrames(doc);

        // --------------------------------------------------------
        // RULES
        // --------------------------------------------------------

        var rulePara =
            getRule(
                qcRules,
                selectedBookType,
                "PARAGRAPH STYLES"
            );

        var ruleOverset =
            getRule(
                qcRules,
                selectedBookType,
                "OVERSET TEXT"
            );

        var ruleMissingFonts =
            getRule(
                qcRules,
                selectedBookType,
                "MISSING FONTS"
            );

        var ruleUsedFont =
            getRule(
                qcRules,
                selectedBookType,
                "USED FONT"
            );

        var ruleGlyphs =
            getRule(
                qcRules,
                selectedBookType,
                "MISSING GLYPHS"
            );

        var ruleImages =
            getRule(
                qcRules,
                selectedBookType,
                "MISSING IMAGES"
            );

        var ruleModified =
            getRule(
                qcRules,
                selectedBookType,
                "MODIFIED LINKS"
            );

        var ruleScaling =
            getRule(
                qcRules,
                selectedBookType,
                "IMAGE SCALING"
            );

        var rulePPI =
            getRule(
                qcRules,
                selectedBookType,
                "IMAGE PPI"
            );

        var ruleColors =
            getRule(
                qcRules,
                selectedBookType,
                "USED COLORS"
            );

        // Keep existing QC_Rules.txt name
        var ruleHidden =
            getRule(
                qcRules,
                selectedBookType,
                "HIDDEN TEXT / FRAME"
            );

        // --------------------------------------------------------
        // LOG
        // --------------------------------------------------------

        logParagraphStyles(
            paraExtra,
            rulePara
        );

        logOverset(
            oversetText,
            ruleOverset
        );

        logMissingFonts(
            missingFonts,
            ruleMissingFonts
        );

        logUsedFonts(
            usedFonts,
            ruleUsedFont
        );

        logMissingGlyphs(
            missingGlyphs,
            ruleGlyphs
        );

        logMissingImages(
            missingImages,
            ruleImages
        );

        logModifiedLinks(
            modifiedLinks,
            ruleModified
        );

        logImageScaling(
            wrongImageScaling,
            ruleScaling
        );

        logImagePPI(
            wrongImagePPI,
            rulePPI
        );

        logColors(
            colorsData,
            ruleColors,
            colorQC
        );

        logHiddenTextFrames(
            hiddenTextFrames,
            ruleHidden
        );

        // --------------------------------------------------------
        // BLOCKING FAILURES
        // --------------------------------------------------------

        var blockingFailures = [];

        if (
            isBlocking(
                paraExtra.length,
                rulePara
            )
        ) {
            blockingFailures.push(
                "PARAGRAPH STYLES"
            );
        }

        if (
            isBlocking(
                oversetText.length,
                ruleOverset
            )
        ) {
            blockingFailures.push(
                "OVERSET TEXT"
            );
        }

        if (
            isBlocking(
                missingFonts.length,
                ruleMissingFonts
            )
        ) {
            blockingFailures.push(
                "MISSING FONTS"
            );
        }

        if (
            isBlocking(
                usedFonts.length,
                ruleUsedFont
            )
        ) {
            blockingFailures.push(
                "USED FONT"
            );
        }

        if (
            isBlocking(
                missingGlyphs.length,
                ruleGlyphs
            )
        ) {
            blockingFailures.push(
                "MISSING GLYPHS"
            );
        }

        if (
            isBlocking(
                missingImages.length,
                ruleImages
            )
        ) {
            blockingFailures.push(
                "MISSING IMAGES"
            );
        }

        if (
            isBlocking(
                modifiedLinks.length,
                ruleModified
            )
        ) {
            blockingFailures.push(
                "MODIFIED LINKS"
            );
        }

        if (
            isBlocking(
                wrongImageScaling.length,
                ruleScaling
            )
        ) {
            blockingFailures.push(
                "IMAGE SCALING"
            );
        }

        if (
            isBlocking(
                wrongImagePPI.length,
                rulePPI
            )
        ) {
            blockingFailures.push(
                "IMAGE PPI"
            );
        }

        // --------------------------------------------------------
        // COLOR CHECK
        // --------------------------------------------------------

        if (
            colorQC.invalid.length > 0 &&
            ruleColors === "PASSFAIL"
        ) {

            blockingFailures.push(
                "USED COLORS"
            );
        }

        // --------------------------------------------------------
        // HIDDEN FRAME CHECK
        // --------------------------------------------------------

        if (
            isBlocking(
                hiddenTextFrames.length,
                ruleHidden
            )
        ) {

            blockingFailures.push(
                "HIDDEN FRAME"
            );
        }

        // --------------------------------------------------------
        // STATUS
        // --------------------------------------------------------

        var status =
            blockingFailures.length === 0
            ?
            "PASS"
            :
            "FAIL";

        log(
            "============================================================"
        );

        log(
            "[QC STATUS]"
        );

        log(
            "============================================================"
        );

        log(
            "Book Type: " +
            selectedBookType
        );

        log(
            "Color Mode: " +
            selectedColorMode
        );

        if (
            status === "PASS"
        ) {

            log(
                "QC PASSED"
            );

        } else {

            log(
                "QC FAILED"
            );

            log("");

            log(
                "Blocking QC functions:"
            );

            for (
                var b = 0;
                b < blockingFailures.length;
                b++
            ) {

                log(
                    "- " +
                    blockingFailures[b]
                );
            }
        }

        log("");

        flushLog();

        // --------------------------------------------------------
        // QC FAIL
        // --------------------------------------------------------

        if (
            status === "FAIL"
        ) {

            log(
                "PDF EXPORT SKIPPED (QC FAIL)"
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            alert(
                "QC STATUS: FAIL\n\n" +
                "Book Type: " +
                selectedBookType +
                "\n\n" +
                "Blocking QC:\n" +
                blockingFailures.join("\n") +
                "\n\n" +
                "PDF export skipped.\n\n" +
                "Check QC_Log.txt"
            );

            return;
        }

        // --------------------------------------------------------
        // PDF OUTPUT FOLDER
        // --------------------------------------------------------

        var pdfFolder =
            Folder(
                selectedPDFPath
            );

        if (
            !pdfFolder.exists
        ) {

            log(
                "PDF OUTPUT FOLDER NOT FOUND:"
            );

            log(
                selectedPDFPath
            );

            log(
                "PDF EXPORT SKIPPED"
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            alert(
                "PDF EXPORT ERROR\n\n" +
                "Output folder not found:\n\n" +
                selectedPDFPath
            );

            return;
        }

        // --------------------------------------------------------
        // JOBOPTIONS
        // --------------------------------------------------------

        var preset;

        try {

            preset =
                getBloomsburyPDFPreset();

        } catch (e) {

            log(
                "PDF PRESET ERROR:"
            );

            log(
                e.toString()
            );

            log(
                "PDF EXPORT SKIPPED"
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            alert(
                "PDF EXPORT ERROR\n\n" +
                e.toString()
            );

            return;
        }

        // --------------------------------------------------------
        // PDF FILE
        // --------------------------------------------------------

        var pdfFile =
            File(
                selectedPDFPath +
                "/" +
                doc.name.replace(
                    /\.indd$/i,
                    ""
                ) +
                ".pdf"
            );

        // --------------------------------------------------------
        // EXPORT
        // --------------------------------------------------------

        try {

            log(
                "============================================================"
            );

            log(
                "[PDF EXPORT]"
            );

            log(
                "============================================================"
            );

            log(
                "Book Type: " +
                selectedBookType
            );

            log(
                "Color Mode: " +
                selectedColorMode
            );

            log(
                "PDF Preset: " +
                preset.name
            );

            log(
                "PDF Output: " +
                pdfFile.fsName
            );

            flushLog();

            doc.exportFile(
                ExportFormat.PDF_TYPE,
                pdfFile,
                false,
                preset
            );

            if (
                !pdfFile.exists
            ) {

                throw new Error(
                    "PDF export completed but PDF file was not found:\n\n" +
                    pdfFile.fsName
                );
            }

            log(
                "PDF created successfully."
            );

            log(
                "PDF: " +
                pdfFile.fsName
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            alert(
                "QC STATUS: PASS\n\n" +
                "PDF CREATED\n\n" +
                "Book Type: " +
                selectedBookType +
                "\n\n" +
                "Color: " +
                selectedColorMode +
                "\n\n" +
                pdfFile.fsName
            );

        } catch (e) {

            log(
                "EXPORT ERROR: " +
                e.toString()
            );

            log(
                "===== QC END ====="
            );

            flushLog();

            alert(
                "PDF EXPORT FAILED\n\n" +
                e.toString()
            );
        }

    } catch (e) {

        log(
            "FATAL ERROR: " +
            e.toString()
        );

        log(
            "===== QC END ====="
        );

        flushLog();

        alert(
            "QC FAILED\n\n" +
            e.toString()
        );

    } finally {

        try {

            app.scriptPreferences.enableRedraw =
                oldRedraw;

        } catch (e) {}
    }
}

main();
