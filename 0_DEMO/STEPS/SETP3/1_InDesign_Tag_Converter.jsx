#target "InDesign"

/*
================================================================
 FAST INDESIGN TAG CONVERTER
 DOCUMENT-PAGE CONTENT ONLY
================================================================

 PROCESSES
 ---------------------------------------------------------------
 - Normal document pages
 - Text frames on document pages
 - Threaded stories
 - Tables
 - Nested tables
 - Anchored text frames
 - Footnotes belonging to processed stories

 DOES NOT PROCESS
 ---------------------------------------------------------------
 - Master Spread / Parent Page content
 - Slug-area frames
 - Master-page text
 - Anything outside normal document-page text frames

 TAGGING
 ---------------------------------------------------------------
 Paragraph Style:
     <P_StyleName>text</P_StyleName>

 Character Style:
     <C_StyleName>text</C_StyleName>

 Footnote:
     <P_StyleName>text <C_StyleName>...</C_StyleName></P_StyleName>
     (each footnote paragraph tagged; <P_FN> only if style is [Basic Paragraph]/[None])

 RULES
 ---------------------------------------------------------------
 - [Basic Paragraph] / [None] = no P_ tag
 - Character Style [None] = no C_ tag
 - Final paragraph mark is ignored for character tagging
 - Footnote paragraph styles ARE converted (every paragraph in a footnote)
 - Footnote character styles ARE converted
 - Existing <...> tags are removed before rebuilding
 - Generated tags are assigned Character Style [None]
================================================================
*/


if (app.documents.length === 0) {
    alert("Open a document first.");
    exit();
}


app.doScript(function () {

    var doc = app.activeDocument;

    // =========================================================
    // STORY CACHE
    // =========================================================

    var processedStories = {};


    // =========================================================
    // [NONE] CHARACTER STYLE
    // =========================================================

    var noneCharacterStyle = null;

    try {
        noneCharacterStyle =
            doc.characterStyles.item("[None]");
    } catch (e) {}


    // =========================================================
    // PROGRESS WINDOW
    // =========================================================

    var progressWin = null;
    var progressText = null;
    var progressBar = null;
    var progressPercent = null;

    var progressTotal = 1;
    var progressCurrent = 0;
    var lastPercent = -1;


    function createProgress() {

        progressWin =
            new Window(
                "palette",
                "Processing..."
            );

        progressWin.orientation =
            "column";

        progressWin.alignChildren =
            "fill";

        progressWin.spacing = 10;
        progressWin.margins = 15;


        progressText =
            progressWin.add(
                "statictext",
                undefined,
                "Preparing..."
            );


        progressBar =
            progressWin.add(
                "progressbar",
                undefined,
                0,
                100
            );

        progressBar.preferredSize.width =
            400;


        progressPercent =
            progressWin.add(
                "statictext",
                undefined,
                "0%"
            );

        progressPercent.alignment =
            "center";


        progressWin.show();
    }


    function updateProgress(
        message,
        amount,
        force
    ) {

        try {

            if (
                amount === undefined ||
                amount === null
            ) {
                amount = 1;
            }


            progressCurrent += amount;


            if (
                progressCurrent >
                progressTotal
            ) {
                progressCurrent =
                    progressTotal;
            }


            var percent =
                Math.round(
                    progressCurrent /
                    progressTotal *
                    100
                );


            if (percent > 100) {
                percent = 100;
            }


            if (
                !force &&
                percent === lastPercent
            ) {
                return;
            }


            lastPercent = percent;


            progressBar.value =
                percent;

            progressText.text =
                message;

            progressPercent.text =
                percent + "%";

            progressWin.update();

        } catch (e) {}
    }


    function closeProgress() {

        try {

            if (progressWin) {

                progressBar.value = 100;

                progressText.text =
                    "Completed successfully.";

                progressPercent.text =
                    "100%";

                progressWin.update();

                $.sleep(200);

                progressWin.close();
            }

        } catch (e) {}

        progressWin = null;
    }


    // =========================================================
    // GREP RESET
    // =========================================================

    function resetGrep() {

        try {

            app.findGrepPreferences =
                NothingEnum.nothing;

            app.changeGrepPreferences =
                NothingEnum.nothing;

        } catch (e) {}
    }


    // =========================================================
    // CLEAN TAG NAME
    // =========================================================

    function cleanTagName(name) {

        if (!name) {
            return "";
        }

        return String(name)
            .replace(
                /[^a-zA-Z0-9_]/g,
                "_"
            );
    }


    // =========================================================
    // IS DOCUMENT PAGE
    //
    // Only normal document pages are accepted.
    //
    // A frame whose parentPage is a MasterSpread/parent page
    // is excluded.
    // =========================================================

    function isDocumentPageFrame(frame) {

        if (!frame) {
            return false;
        }


        try {

            if (!frame.isValid) {
                return false;
            }

        } catch (e) {

            return false;
        }


        var page = null;


        try {

            page = frame.parentPage;

        } catch (e) {

            return false;
        }


        if (!page) {
            return false;
        }


        /*
            Master/Parent page items normally have a
            parentPage whose parent is MasterSpread.
        */

        try {

            if (
                page.parent instanceof MasterSpread
            ) {

                return false;
            }

        } catch (e) {}


        /*
            Only actual document pages.
        */

        try {

            if (
                page.parent instanceof
                Spread
            ) {

                return true;
            }

        } catch (e) {}


        return false;
    }


    // =========================================================
    // SLUG FRAME
    //
    // Slug is excluded at the frame level.
    // =========================================================

    function isSlugFrame(frame) {

        if (!frame) {
            return false;
        }


        try {

            if (
                frame.itemLayer &&
                frame.itemLayer.name &&
                frame.itemLayer.name
                    .toLowerCase()
                    .indexOf("slug") !== -1
            ) {

                return true;
            }

        } catch (e) {}


        try {

            if (
                frame.label &&
                frame.label
                    .toLowerCase()
                    .indexOf("slug") !== -1
            ) {

                return true;
            }

        } catch (e) {}


        try {

            if (
                frame.name &&
                frame.name
                    .toLowerCase()
                    .indexOf("slug") !== -1
            ) {

                return true;
            }

        } catch (e) {}


        return false;
    }


    // =========================================================
    // VALID DOCUMENT TEXT FRAME
    // =========================================================

    function isProcessableFrame(frame) {

        if (!frame) {
            return false;
        }


        try {

            if (!frame.isValid) {
                return false;
            }

        } catch (e) {

            return false;
        }


        if (
            !isDocumentPageFrame(frame)
        ) {

            return false;
        }


        if (
            isSlugFrame(frame)
        ) {

            return false;
        }


        return true;
    }


    // =========================================================
    // REMOVE EXISTING TAGS
    //
    // One GREP operation per story.
    // =========================================================

    function removeExistingTags(
        story
    ) {

        if (!story) {
            return;
        }


        try {

            resetGrep();


            app.findGrepPreferences.findWhat =
                "<[^>]+>";


            var matches =
                story.findGrep();


            for (
                var i = matches.length - 1;
                i >= 0;
                i--
            ) {

                try {

                    matches[i].remove();

                } catch (e) {}
            }

        } catch (e) {}


        resetGrep();
    }


    // =========================================================
    // CHARACTER STYLE RANGES
    // =========================================================

    function getCharacterRanges(
        paragraph
    ) {

        var ranges = [];
        var chars;


        try {

            chars =
                paragraph.characters;

        } catch (e) {

            return ranges;
        }


        var count =
            chars.length;


        /*
            Ignore final paragraph mark.
        */

        if (count > 0) {

            try {

                if (
                    chars[count - 1]
                        .contents === "\r"
                ) {

                    count--;
                }

            } catch (e) {}
        }


        if (count <= 0) {
            return ranges;
        }


        var start = 0;
        var oldStyle = "";


        for (
            var i = 0;
            i < count;
            i++
        ) {

            var style = "";


            try {

                style =
                    chars[i]
                        .appliedCharacterStyle
                        .name;

            } catch (e) {

                style = "";
            }


            if (style === "[None]") {
                style = "";
            }


            if (i === 0) {

                start = 0;
                oldStyle = style;

                continue;
            }


            if (style !== oldStyle) {

                if (
                    oldStyle !== "" &&
                    start < i
                ) {

                    ranges.push({
                        from: start,
                        to: i,
                        style: oldStyle
                    });
                }


                start = i;
                oldStyle = style;
            }
        }


        if (
            oldStyle !== "" &&
            start < count
        ) {

            ranges.push({
                from: start,
                to: count,
                style: oldStyle
            });
        }


        return ranges;
    }


    // =========================================================
    // CHARACTER TAGS
    // =========================================================

    function insertCharacterTags(
        paragraph
    ) {

        var ranges =
            getCharacterRanges(
                paragraph
            );


        for (
            var i = ranges.length - 1;
            i >= 0;
            i--
        ) {

            var range =
                ranges[i];


            try {

                var chars =
                    paragraph.characters;


                if (
                    !chars[range.from] ||
                    !chars[range.to - 1]
                ) {

                    continue;
                }


                var tag =
                    "C_" +
                    cleanTagName(
                        range.style
                    );


                /*
                    Closing tag first.
                */

                chars[range.to - 1]
                    .insertionPoints[-1]
                    .contents =
                    "</" + tag + ">";


                /*
                    Opening tag.
                */

                chars[range.from]
                    .insertionPoints[0]
                    .contents =
                    "<" + tag + ">";

            } catch (e) {}
        }
    }


    // =========================================================
    // PARAGRAPH TAG
    // =========================================================

    function insertParagraphTag(
        paragraph
    ) {

        var style = "";


        try {

            style =
                paragraph
                    .appliedParagraphStyle
                    .name;

        } catch (e) {

            return;
        }


        if (!style) {
            return;
        }


        var lower =
            style.toLowerCase();


        if (
            style === "[Basic Paragraph]" ||
            style === "[None]" ||
            lower === "none" ||
            lower === "no style"
        ) {

            return;
        }


        var tag =
            "P_" +
            cleanTagName(style);


        try {

            var chars =
                paragraph.characters;


            /*
                Closing tag before \r.
            */

            if (
                chars.length &&
                chars[chars.length - 1]
                    .contents === "\r"
            ) {

                chars[chars.length - 1]
                    .insertionPoints[0]
                    .contents =
                    "</" + tag + ">";

            } else {

                paragraph
                    .insertionPoints[-1]
                    .contents =
                    "</" + tag + ">";
            }


            /*
                Opening tag.
            */

            paragraph
                .insertionPoints[0]
                .contents =
                "<" + tag + ">";

        } catch (e) {}
    }


    // =========================================================
    // FOOTNOTE PARAGRAPH TAG
    //
    // Uses the real paragraph style name, same as body text.
    // Falls back to <P_FN> when style is [Basic Paragraph]/[None].
    // =========================================================

    function insertFootnoteParagraphTag(
        paragraph
    ) {

        var style = "";

        try {
            style =
                paragraph
                    .appliedParagraphStyle
                    .name;
        } catch (e) {}

        var lower =
            (style || "").toLowerCase();

        var isNone =
            !style ||
            style === "[Basic Paragraph]" ||
            style === "[None]" ||
            lower === "none" ||
            lower === "no style";

        if (!isNone) {

            insertParagraphTag(paragraph);

            return;
        }

        /*
            Fallback: <P_FN>
        */

        try {

            var chars =
                paragraph.characters;

            if (
                chars.length &&
                chars[chars.length - 1]
                    .contents === "\r"
            ) {

                chars[chars.length - 1]
                    .insertionPoints[0]
                    .contents = "</P_FN>";

            } else {

                paragraph
                    .insertionPoints[-1]
                    .contents = "</P_FN>";
            }

            paragraph
                .insertionPoints[0]
                .contents = "<P_FN>";

        } catch (e) {}
    }


    // =========================================================
    // PROCESS TEXT OBJECT
    // =========================================================

    function processTextObject(
        textObject
    ) {

        if (!textObject) {
            return;
        }


        var paragraphs;


        try {

            paragraphs =
                textObject.paragraphs;

        } catch (e) {

            return;
        }


        /*
            Backwards.
        */

        for (
            var i = paragraphs.length - 1;
            i >= 0;
            i--
        ) {

            var paragraph =
                paragraphs[i];


            insertCharacterTags(
                paragraph
            );


            /*
                Refresh after character insertion.
            */

            try {

                paragraph =
                    textObject.paragraphs[i];

            } catch (e) {}


            if (paragraph) {

                insertParagraphTag(
                    paragraph
                );
            }
        }


        /*
            Tables.
        */

        processTables(
            textObject
        );
    }


    // =========================================================
    // TABLES
    // =========================================================

    function processTables(
        container
    ) {

        if (!container) {
            return;
        }


        var tables;


        try {

            tables =
                container.tables;

        } catch (e) {

            return;
        }


        for (
            var t = tables.length - 1;
            t >= 0;
            t--
        ) {

            var table =
                tables[t];


            var cells;


            try {

                cells =
                    table.cells;

            } catch (e) {

                continue;
            }


            for (
                var c = cells.length - 1;
                c >= 0;
                c--
            ) {

                var cell =
                    cells[c];


                try {

                    if (
                        cell.texts &&
                        cell.texts.length
                    ) {

                        processTextObject(
                            cell.texts[0]
                        );
                    }

                } catch (e) {}
            }
        }
    }


    // =========================================================
    // ANCHORED TEXT FRAMES
    //
    // Only anchored/normal document-page frames are
    // processed. Master/slug frames are ignored.
    // =========================================================

    function processAnchoredFrames(
        story
    ) {

        var items;


        try {

            items =
                story.allPageItems;

        } catch (e) {

            return;
        }


        for (
            var i = 0;
            i < items.length;
            i++
        ) {

            var item =
                items[i];


            if (
                !(item instanceof TextFrame)
            ) {

                continue;
            }


            /*
                If this is a normal document-page
                frame, its story can be processed.
            */

            if (
                isProcessableFrame(item)
            ) {

                try {

                    if (item.parentStory) {

                        processStory(
                            item.parentStory
                        );
                    }

                } catch (e) {}
            }
        }
    }


    // =========================================================
    // PROCESS STORY
    // =========================================================

    function processStory(
        story
    ) {

        if (!story) {
            return;
        }


        var id;


        try {

            id =
                story.id;

        } catch (e) {

            return;
        }


        if (
            processedStories[id]
        ) {

            return;
        }


        processedStories[id] =
            true;


        /*
            Remove existing tags.
        */

        removeExistingTags(
            story
        );


        /*
            Main story text.
        */

        processTextObject(
            story
        );


        /*
            Anchored frames.
        */

        processAnchoredFrames(
            story
        );
    }


    // =========================================================
    // PROCESS DOCUMENT PAGE FRAMES
    //
    // THIS IS THE IMPORTANT PART.
    //
    // We do NOT start with doc.stories.
    //
    // We start with frames belonging to actual document pages.
    // Therefore master-page stories are never entered.
    // =========================================================

    function processDocumentPages() {

        var pages =
            doc.pages;


        for (
            var p = 0;
            p < pages.length;
            p++
        ) {

            var page =
                pages[p];


            var items;


            try {

                items =
                    page.allPageItems;

            } catch (e) {

                continue;
            }


            for (
                var i = 0;
                i < items.length;
                i++
            ) {

                var item =
                    items[i];


                if (
                    !(item instanceof TextFrame)
                ) {

                    continue;
                }


                /*
                    Slug frame = ignore.
                */

                if (
                    isSlugFrame(item)
                ) {

                    continue;
                }


                /*
                    Only normal document-page frame.
                */

                if (
                    !isDocumentPageFrame(item)
                ) {

                    continue;
                }


                try {

                    if (item.parentStory) {

                        processStory(
                            item.parentStory
                        );
                    }

                } catch (e) {}
            }


            updateProgress(
                "Processing page " +
                (p + 1) +
                " of " +
                pages.length +
                "...",
                1,
                false
            );
        }
    }


    // =========================================================
    // FOOTNOTES
    //
    // Only footnotes belonging to stories that were actually
    // processed from document-page content.
    // =========================================================

    function processFootnotes() {

        var count = 0;

        var stories =
            doc.stories;


        for (
            var s = 0;
            s < stories.length;
            s++
        ) {

            var story =
                stories[s];


            var storyID;


            try {

                storyID =
                    story.id;

            } catch (e) {

                continue;
            }


            /*
                Only process footnotes belonging to
                stories that came from normal document
                pages.
            */

            if (
                !processedStories[storyID]
            ) {

                continue;
            }


            var footnotes;


            try {

                footnotes =
                    story.footnotes;

            } catch (e) {

                continue;
            }


            for (
                var f = footnotes.length - 1;
                f >= 0;
                f--
            ) {

                var footnote =
                    footnotes[f];


                var text;


                try {

                    if (
                        !footnote.isValid ||
                        footnote.texts.length === 0
                    ) {

                        continue;
                    }


                    text =
                        footnote.texts[0];

                } catch (e) {

                    continue;
                }


                /*
                    Remove old tags.
                */

                try {

                    resetGrep();


                    app.findGrepPreferences
                        .findWhat =
                        "<[^>]+>";


                    var matches =
                        text.findGrep();


                    for (
                        var x = matches.length - 1;
                        x >= 0;
                        x--
                    ) {

                        try {
                            matches[x].remove();
                        } catch (e) {}
                    }

                } catch (e) {}


                resetGrep();


                /*
                    Character styles only.
                */

                var paragraphs;


                try {

                    paragraphs =
                        text.paragraphs;

                } catch (e) {

                    continue;
                }


                for (
                    var q =
                        paragraphs.length - 1;
                    q >= 0;
                    q--
                ) {

                    insertCharacterTags(
                        paragraphs[q]
                    );
                }


                /*
                    Footnote paragraph tags (separate step,
                    runs after character tags).
                    Every paragraph gets <P_StyleName>;
                    [Basic Paragraph]/[None] falls back to <P_FN>.
                */

                try {

                    var fnParas =
                        footnote.texts[0].paragraphs;

                    for (
                        var r = fnParas.length - 1;
                        r >= 0;
                        r--
                    ) {

                        insertFootnoteParagraphTag(
                            footnote.texts[0]
                                .paragraphs[r]
                        );
                    }

                    count++;

                } catch (e) {}


                updateProgress(
                    "Processing footnotes...",
                    1,
                    false
                );
            }
        }


        return count;
    }


    // =========================================================
    // APPLY [NONE] TO GENERATED TAGS
    //
    // Only stories actually processed are touched.
    // =========================================================

    function applyNoneToTags() {

        if (!noneCharacterStyle) {
            return;
        }


        var stories =
            doc.stories;


        for (
            var s = 0;
            s < stories.length;
            s++
        ) {

            var story =
                stories[s];


            var id;


            try {

                id =
                    story.id;

            } catch (e) {

                continue;
            }


            /*
                Do not touch master/unused stories.
            */

            if (
                !processedStories[id]
            ) {

                continue;
            }


            try {

                resetGrep();


                app.findGrepPreferences.findWhat =
                    "<[^>]+>";


                var matches =
                    story.findGrep();


                for (
                    var i = matches.length - 1;
                    i >= 0;
                    i--
                ) {

                    try {

                        matches[i]
                            .appliedCharacterStyle =
                            noneCharacterStyle;

                    } catch (e) {}
                }

            } catch (e) {}


            updateProgress(
                "Applying [None] to tags...",
                1,
                false
            );
        }


        resetGrep();
    }


    // =========================================================
    // CALCULATE PROGRESS
    // =========================================================

    function calculateProgressTotal() {

        var total = 1;


        try {

            total +=
                doc.pages.length;


            for (
                var i = 0;
                i < doc.stories.length;
                i++
            ) {

                try {

                    total +=
                        doc.stories[i]
                            .footnotes.length;

                } catch (e) {}
            }


            total +=
                doc.stories.length;

        } catch (e) {}


        return Math.max(
            total,
            1
        );
    }


    // =========================================================
    // MAIN
    // =========================================================

    createProgress();

    progressTotal =
        calculateProgressTotal();

    progressCurrent = 0;


    var footnoteCount = 0;


    try {

        // -----------------------------------------------------
        // DOCUMENT PAGES ONLY
        // -----------------------------------------------------

        processDocumentPages();


        // -----------------------------------------------------
        // FOOTNOTES
        // -----------------------------------------------------

        updateProgress(
            "Processing document footnotes...",
            0,
            true
        );


        footnoteCount =
            processFootnotes();


        // -----------------------------------------------------
        // [NONE]
        // -----------------------------------------------------

        updateProgress(
            "Applying [None] to generated tags...",
            0,
            true
        );


        applyNoneToTags();


        // -----------------------------------------------------
        // RESET GREP
        // -----------------------------------------------------

        resetGrep();


        // -----------------------------------------------------
        // COMPLETE
        // -----------------------------------------------------

        closeProgress();


        alert(

            "Completed successfully.\n\n" +

            "DOCUMENT PAGE CONTENT ONLY\n\n" +

            "Paragraph styles → <P_style>\n" +
            "Character styles → <C_style>\n" +
            "Final 0xD ignored\n" +
            "Footnote paragraph styles converted\n" +
            "Footnote character styles converted\n" +
            "<P_style> added to every footnote paragraph\n" +
            footnoteCount +
            " footnotes processed\n" +
            "Tables processed\n" +
            "Nested tables processed\n" +
            "Anchored text frames processed\n\n" +

            "MASTER PAGE CONTENT: NOT TOUCHED\n" +
            "SLUG AREA: NOT TOUCHED"

        );

    } catch (e) {

        resetGrep();

        closeProgress();


        alert(
            "Script stopped.\n\n" +
            e.name +
            ": " +
            e.message
        );
    }


}, ScriptLanguage.JAVASCRIPT);
