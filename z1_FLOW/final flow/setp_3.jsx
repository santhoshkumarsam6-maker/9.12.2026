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



    } catch (e) {

        resetGrep();

        closeProgress();


    }


}, ScriptLanguage.JAVASCRIPT);


(function ()
{
    //========================================================
    // CHARACTER STYLE MAPPING TOOL
    //
    // WORKFLOW:
    //
    // 1. Find C_ opening tag
    // 2. Find matching C_ closing tag
    // 3. Find EXACT first content character
    // 4. Find EXACT last content character
    // 5. Apply mapped Character Style
    // 6. Verify the applied style
    // 7. ONLY if successful:
    //      remove opening tag
    //      remove closing tag
    //
    // [None] is explicitly applied using:
    //      doc.characterStyles[0]
    //========================================================


    //========================================================
    // VALIDATION
    //========================================================

    if (app.documents.length === 0)
    {
        alert("No InDesign document is open.");
        return;
    }


    if (
        app.selection.length === 0 ||
        !(app.selection[0] instanceof TextFrame)
    )
    {
        alert(
            "Please select a text frame containing tagged text."
        );
        return;
    }


    var doc = app.activeDocument;
    var selectedFrame = app.selection[0];
    var story = selectedFrame.parentStory;

    var progressWindow = null;


    //========================================================
    // MAIN
    //========================================================

    try
    {
        //====================================================
        // PROGRESS WINDOW
        //====================================================

        progressWindow =
            new Window(
                "palette",
                "Style Mapping Tool"
            );

        progressWindow.orientation = "column";
        progressWindow.alignChildren = "fill";
        progressWindow.spacing = 10;
        progressWindow.margins = 15;


        var titleText =
            progressWindow.add(
                "statictext",
                undefined,
                "Character Style Mapping Tool"
            );


        titleText.graphics.font =
            ScriptUI.newFont(
                "dialog",
                "BOLD",
                14
            );


        var stepText =
            progressWindow.add(
                "statictext",
                undefined,
                "Starting..."
            );


        var progressBar =
            progressWindow.add(
                "progressbar",
                undefined,
                0,
                100
            );


        progressBar.preferredSize.width = 400;


        var percentText =
            progressWindow.add(
                "statictext",
                undefined,
                "0%"
            );


        percentText.alignment = "center";


        function updateProgress(percent, message)
        {
            try
            {
                progressBar.value = percent;
                percentText.text =
                    Math.round(percent) + "%";
                stepText.text = message;
                progressWindow.update();
            }
            catch (e)
            {
            }
        }


        progressWindow.show();


        //====================================================
        // REPORT DATA
        //====================================================

        var unknownTags = [];
        var unknownLookup = {};

        var malformedTags = [];

        var missingCharacterStyles = [];
        var missingCharacterStyleLookup = {};

        var failedApplications = [];

        var appliedCount = 0;
        var skippedCount = 0;
        var missingMappingCount = 0;
        var missingStyleCount = 0;
        var emptyContentCount = 0;
        var duplicateMappings = 0;
        var deletedCount = 0;


        //====================================================
        // SUCCESSFUL PAIRS
        //
        // ONLY THESE PAIRS ARE ALLOWED TO BE DELETED.
        //====================================================

        var successfulPairs = [];


        //====================================================
        // DOCUMENT NUMBER
        //====================================================

        updateProgress(
            5,
            "Reading document..."
        );


        var documentName = doc.name;


        var numberMatch =
            documentName.match(/\d{13}/);


        if (!numberMatch)
        {
            progressWindow.close();


            alert(
                "No 13-digit number was found in the InDesign document name.\r\r" +
                documentName
            );


            return;
        }


        var applicationNumber =
            numberMatch[0];


        //====================================================
        // STYLEMAP ROOT
        //====================================================

        updateProgress(
            8,
            "Locating STYLEMAP folder..."
        );


        var styleMapRoot =
            new Folder(
                "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
            );


        if (!styleMapRoot.exists)
        {
            progressWindow.close();


            alert(
                "STYLEMAP folder was not found.\r\r" +
                styleMapRoot.fsName
            );


            return;
        }


        //====================================================
        // APPLICATION FOLDER
        //====================================================

        updateProgress(
            10,
            "Locating application mapping folder..."
        );


        var mappingFolder =
            new Folder(
                styleMapRoot.fsName +
                "\\" +
                applicationNumber
            );


        if (!mappingFolder.exists)
        {
            progressWindow.close();


            alert(
                "13-digit STYLEMAP folder was not found.\r\r" +
                "Number : " +
                applicationNumber
            );


            return;
        }


        //====================================================
        // MAPPING FILE
        //====================================================

        var mapFile =
            new File(
                mappingFolder.fsName +
                "\\character_mapping.txt"
            );


        if (!mapFile.exists)
        {
            progressWindow.close();


            alert(
                "character_mapping.txt was not found.\r\r" +
                mapFile.fsName
            );


            return;
        }


        //====================================================
        // READ MAP
        //====================================================

        updateProgress(
            15,
            "Loading Character Style mappings..."
        );


        function readMap(file)
        {
            var result = [];


            file.encoding = "UTF-8";


            if (!file.open("r"))
            {
                return result;
            }


            try
            {
                while (!file.eof)
                {
                    var line = file.readln();


                    if (!line)
                    {
                        continue;
                    }


                    line =
                        line.replace(
                            /^\s+|\s+$/g,
                            ""
                        );


                    if (!line)
                    {
                        continue;
                    }


                    if (line.charAt(0) === "#")
                    {
                        continue;
                    }


                    var parts =
                        line.split("|");


                    if (parts.length < 3)
                    {
                        continue;
                    }


                    var type =
                        parts[0].replace(
                            /^\s+|\s+$/g,
                            ""
                        );


                    var tag =
                        parts[1].replace(
                            /^\s+|\s+$/g,
                            ""
                        );


                    var style =
                        parts
                            .slice(2)
                            .join("|")
                            .replace(
                                /^\s+|\s+$/g,
                                ""
                            );


                    //================================================
                    // ONLY C_ MAPPINGS
                    //================================================

                    if (
                        type === "C" &&
                        tag &&
                        style &&
                        tag.indexOf("C_") === 0
                    )
                    {
                        result.push(
                        {
                            tag: tag,
                            style: style
                        });
                    }
                }
            }
            finally
            {
                try
                {
                    file.close();
                }
                catch (e)
                {
                }
            }


            return result;
        }


        var mappings =
            readMap(mapFile);


        if (mappings.length === 0)
        {
            progressWindow.close();


            alert(
                "No valid C_ Character Style mappings were found.\r\r" +
                mapFile.fsName
            );


            return;
        }


        //====================================================
        // BUILD MAP
        //====================================================

        updateProgress(
            20,
            "Building Character Style mapping..."
        );


        var characterMap = {};


        for (
            var m = 0;
            m < mappings.length;
            m++
        )
        {
            var mapTag =
                mappings[m].tag;


            var mapStyle =
                mappings[m].style;


            if (
                characterMap[mapTag] !== undefined
            )
            {
                duplicateMappings++;
            }


            // Last mapping wins.
            characterMap[mapTag] =
                mapStyle;
        }


        //====================================================
        // GET CHARACTER STYLE
        //
        // [None] MUST COME FROM characterStyles[0].
        //====================================================

        function getCharacterStyle(styleName)
        {
            //================================================
            // SPECIAL BUILT-IN [None]
            //================================================

            if (
                styleName === "[None]"
            )
            {
                try
                {
                    var noneStyle =
                        doc.characterStyles[0];


                    if (
                        noneStyle &&
                        noneStyle.isValid
                    )
                    {
                        return noneStyle;
                    }
                }
                catch (noneError)
                {
                }


                return null;
            }


            //================================================
            // NORMAL CHARACTER STYLE
            //================================================

            try
            {
                var normalStyle =
                    doc.characterStyles.itemByName(
                        styleName
                    );


                if (
                    normalStyle &&
                    normalStyle.isValid
                )
                {
                    return normalStyle;
                }
            }
            catch (styleLookupError)
            {
            }


            return null;
        }


        //====================================================
        // VERIFY CHARACTER STYLES
        //====================================================

        updateProgress(
            25,
            "Checking Character Styles..."
        );


        for (
            var cs = 0;
            cs < mappings.length;
            cs++
        )
        {
            var mappingTag =
                mappings[cs].tag;


            var mappingStyle =
                mappings[cs].style;


            var characterStyle =
                getCharacterStyle(
                    mappingStyle
                );


            if (
                !characterStyle
            )
            {
                if (
                    !missingCharacterStyleLookup[
                        mappingStyle
                    ]
                )
                {
                    missingCharacterStyleLookup[
                        mappingStyle
                    ] = true;


                    missingCharacterStyles.push(
                        mappingTag +
                        " -> " +
                        mappingStyle
                    );
                }
            }
        }


        missingStyleCount =
            missingCharacterStyles.length;


        //====================================================
        // GREP RESET
        //====================================================

        function resetGrep()
        {
            app.findGrepPreferences =
                NothingEnum.nothing;


            app.changeGrepPreferences =
                NothingEnum.nothing;
        }


        //====================================================
        // TAG NAME
        //====================================================

        function getTagName(value)
        {
            if (!value)
            {
                return "";
            }


            var result = value;


            if (
                result.charAt(0) === "<"
            )
            {
                result =
                    result.substring(1);
            }


            if (
                result.charAt(
                    result.length - 1
                ) === ">"
            )
            {
                result =
                    result.substring(
                        0,
                        result.length - 1
                    );
            }


            if (
                result.charAt(0) === "/"
            )
            {
                result =
                    result.substring(1);
            }


            return result;
        }


        //====================================================
        // CLOSING TAG
        //====================================================

        function isClosingTag(value)
        {
            return /^<\/C_[A-Za-z0-9_-]+>$/.test(
                value
            );
        }


        //====================================================
        // FIND ALL C_ TAGS
        //====================================================

        updateProgress(
            30,
            "Scanning C_ tags..."
        );


        resetGrep();


        app.findGrepPreferences.findWhat =
            "</?C_[A-Za-z0-9_-]+>";


        var tagObjects =
            story.findGrep();


        resetGrep();


        if (
            !tagObjects ||
            tagObjects.length === 0
        )
        {
            progressWindow.close();


            alert(
                "No C_ tags were found.\r\r" +
                "No character styles were changed."
            );


            return;
        }


        //====================================================
        // UNKNOWN TAGS
        //====================================================

        updateProgress(
            35,
            "Checking unknown C_ tags..."
        );


        for (
            var u = 0;
            u < tagObjects.length;
            u++
        )
        {
            var unknownObject =
                tagObjects[u];


            if (
                !unknownObject ||
                !unknownObject.isValid
            )
            {
                continue;
            }


            var unknownName =
                getTagName(
                    unknownObject.contents
                );


            if (
                unknownName.indexOf("C_") !== 0
            )
            {
                continue;
            }


            if (
                characterMap[
                    unknownName
                ] === undefined
            )
            {
                if (
                    !unknownLookup[
                        unknownName
                    ]
                )
                {
                    unknownLookup[
                        unknownName
                    ] = true;


                    unknownTags.push(
                        unknownName
                    );
                }
            }
        }


        unknownTags.sort();


        //====================================================
        // BUILD PAIRS
        //
        // STRICT STACK MATCHING
        //
        // <C_A>
        //     <C_B>
        //     </C_B>
        // </C_A>
        //
        // is valid.
        //
        // <C_A>
        //     <C_B>
        // </C_A>
        // </C_B>
        //
        // is reported as malformed.
        //====================================================

        updateProgress(
            40,
            "Building C_ tag pairs..."
        );


        var stack = [];
        var pairs = [];


        for (
            var t = 0;
            t < tagObjects.length;
            t++
        )
        {
            var tagObject =
                tagObjects[t];


            if (
                !tagObject ||
                !tagObject.isValid
            )
            {
                continue;
            }


            var contents =
                tagObject.contents;


            var tagName =
                getTagName(contents);


            if (
                tagName.indexOf("C_") !== 0
            )
            {
                continue;
            }


            //================================================
            // OPENING TAG
            //================================================

            if (
                !isClosingTag(contents)
            )
            {
                stack.push(
                {
                    tag: tagName,
                    object: tagObject
                });


                continue;
            }


            //================================================
            // CLOSING TAG WITHOUT OPENING TAG
            //================================================

            if (
                stack.length === 0
            )
            {
                malformedTags.push(
                    "Closing tag without opening tag: </" +
                    tagName +
                    ">"
                );


                continue;
            }


            //================================================
            // TOP OF STACK MUST MATCH
            //================================================

            var opening =
                stack[
                    stack.length - 1
                ];


            if (
                opening.tag !== tagName
            )
            {
                malformedTags.push(
                    "Mismatched closing tag: </" +
                    tagName +
                    ">; expected </" +
                    opening.tag +
                    ">"
                );


                continue;
            }


            //================================================
            // VALID PAIR
            //================================================

            stack.pop();


            pairs.push(
            {
                tag: tagName,
                open: opening.object,
                close: tagObject
            });
        }


        //====================================================
        // REMAINING OPEN TAGS
        //====================================================

        for (
            var rs = 0;
            rs < stack.length;
            rs++
        )
        {
            malformedTags.push(
                "Unclosed tag: <" +
                stack[rs].tag +
                ">"
            );
        }


        if (
            pairs.length === 0
        )
        {
            progressWindow.close();


            alert(
                "No matching C_ tag pairs were found.\r\r" +
                "Application Number : " +
                applicationNumber
            );


            return;
        }


        //====================================================
        // OUTERMOST FIRST
        //
        // IMPORTANT:
        //
        // Outer style is applied first.
        // Inner style is applied afterward.
        //
        // Therefore:
        //
        // <C_A>Hello <C_B>world</C_B></C_A>
        //
        // C_A is applied first.
        // C_B is applied second.
        //
        // Final:
        // Hello  = Style A
        // world  = Style B
        //====================================================

        updateProgress(
            45,
            "Sorting nested C_ tags..."
        );


        pairs.sort(
            function (a, b)
            {
                var aSize =
                    a.close.index -
                    a.open.index;


                var bSize =
                    b.close.index -
                    b.open.index;


                if (
                    aSize !== bSize
                )
                {
                    // LARGER RANGE FIRST.
                    return bSize - aSize;
                }


                return (
                    a.open.index -
                    b.open.index
                );
            }
        );


        //====================================================
        // GET EXACT CONTENT CHARACTERS
        //
        // THIS IS THE IMPORTANT FIX.
        //
        // We do NOT mix:
        //
        // insertionPoint.index
        //
        // with:
        //
        // characters.itemByRange(number, number)
        //
        // Instead:
        //
        // 1. Get the character immediately AFTER
        //    the opening tag.
        //
        // 2. Get the character immediately BEFORE
        //    the closing tag.
        //
        // 3. Use those actual Character objects
        //    with characters.itemByRange().
        //
        // Example:
        //
        // <C_email>john@example.com</C_email>
        //          ^                 ^
        //          J                 m
        //
        // First Character = J
        // Last Character  = m
        //====================================================

        function getContentRange(pair)
        {
            if (
                !pair.open.isValid ||
                !pair.close.isValid
            )
            {
                return null;
            }


            var openIPs =
                pair.open.insertionPoints;


            var closeIPs =
                pair.close.insertionPoints;


            if (
                openIPs.length === 0 ||
                closeIPs.length === 0
            )
            {
                return null;
            }


            var startIP =
                openIPs[
                    openIPs.length - 1
                ];


            var finishIP =
                closeIPs[0];


            if (
                !startIP.isValid ||
                !finishIP.isValid
            )
            {
                return null;
            }


            //================================================
            // THE CHARACTER AFTER OPENING TAG
            //
            // <C_email>|john...
            //          ^
            //          startIP
            //
            // startIP.index identifies J.
            //================================================

            var firstCharacter =
                startIP.parent.characters.item(
                    startIP.index
                );


            //================================================
            // THE CHARACTER BEFORE CLOSING TAG
            //
            // ...m|</C_email>
            //      ^
            //      finishIP
            //
            // finishIP.index - 1 identifies m.
            //================================================

            var lastCharacter =
                finishIP.parent.characters.item(
                    finishIP.index - 1
                );


            if (
                !firstCharacter ||
                !firstCharacter.isValid ||
                !lastCharacter ||
                !lastCharacter.isValid
            )
            {
                return null;
            }


            //================================================
            // MUST BE IN SAME STORY
            //================================================

            if (
                firstCharacter.parentStory !==
                lastCharacter.parentStory
            )
            {
                return null;
            }


            //================================================
            // EMPTY CONTENT
            //
            // If opening and closing tags touch:
            //
            // <C_email></C_email>
            //
            // there is no first content character.
            //================================================

            if (
                firstCharacter.index >
                lastCharacter.index
            )
            {
                return null;
            }


            //================================================
            // EXACT CHARACTER RANGE
            //
            // Character objects are used at BOTH ends.
            //================================================

            var content =
                firstCharacter.parent.characters.itemByRange(
                    firstCharacter,
                    lastCharacter
                );


            if (
                !content ||
                !content.isValid ||
                content.length === 0
            )
            {
                return null;
            }


            return content;
        }


        //====================================================
        // VERIFY STYLE
        //====================================================

        function verifyCharacterStyle(
            content,
            characterStyle
        )
        {
            if (
                !content ||
                !content.isValid ||
                !characterStyle ||
                !characterStyle.isValid
            )
            {
                return false;
            }


            try
            {
                var chars =
                    content
                        .characters
                        .everyItem()
                        .getElements();


                if (
                    chars.length === 0
                )
                {
                    return false;
                }


                for (
                    var v = 0;
                    v < chars.length;
                    v++
                )
                {
                    var currentCharacter =
                        chars[v];


                    if (
                        !currentCharacter ||
                        !currentCharacter.isValid
                    )
                    {
                        return false;
                    }


                    var currentStyle =
                        currentCharacter
                            .appliedCharacterStyle;


                    if (
                        !currentStyle ||
                        !currentStyle.isValid
                    )
                    {
                        return false;
                    }


                    //================================================
                    // COMPARE ACTUAL STYLE ID.
                    //
                    // This also works for [None].
                    //================================================

                    if (
                        currentStyle.id !==
                        characterStyle.id
                    )
                    {
                        return false;
                    }
                }


                return true;
            }
            catch (e)
            {
                return false;
            }
        }


        //====================================================
        // APPLY CHARACTER STYLES
        //====================================================

        updateProgress(
            50,
            "Applying Character Styles..."
        );


        for (
            var p = 0;
            p < pairs.length;
            p++
        )
        {
            updateProgress(
                50 +
                (
                    (p + 1) /
                    pairs.length
                ) * 35,
                "Processing C_ tag " +
                (p + 1) +
                " of " +
                pairs.length +
                "..."
            );


            var pair =
                pairs[p];


            //================================================
            // MAPPING
            //================================================

            if (
                characterMap[
                    pair.tag
                ] === undefined
            )
            {
                missingMappingCount++;
                skippedCount++;
                continue;
            }


            var styleName =
                characterMap[
                    pair.tag
                ];


            //================================================
            // GET CHARACTER STYLE
            //================================================

            var characterStyle =
                getCharacterStyle(
                    styleName
                );


            if (
                !characterStyle
            )
            {
                missingStyleCount++;
                skippedCount++;
                continue;
            }


            try
            {
                //============================================
                // FIND EXACT CONTENT
                //============================================

                var content =
                    getContentRange(
                        pair
                    );


                if (!content)
                {
                    emptyContentCount++;
                    skippedCount++;
                    continue;
                }


                //============================================
                // APPLY STYLE
                //
                // This applies ONLY to:
                //
                // J through m
                //
                // NOT the C_ tags.
                //============================================

                content.appliedCharacterStyle =
                    characterStyle;


                //============================================
                // VERIFY
                //============================================

                var verified =
                    verifyCharacterStyle(
                        content,
                        characterStyle
                    );


                if (!verified)
                {
                    failedApplications.push(
                        "C|" +
                        pair.tag +
                        "|" +
                        styleName +
                        " - Verification failed."
                    );


                    skippedCount++;
                    continue;
                }


                //============================================
                // SUCCESS
                //
                // IMPORTANT:
                //
                // We DO NOT remove tags here.
                //
                // We record this pair as successful.
                // Tags are removed only after ALL styles
                // have been applied.
                //============================================

                successfulPairs.push(
                    pair
                );


                appliedCount++;
            }
            catch (styleError)
            {
                failedApplications.push(
                    "C|" +
                    pair.tag +
                    "|" +
                    styleName +
                    " - " +
                    styleError.toString()
                );


                skippedCount++;
            }
        }


        //====================================================
        // REMOVE TAGS
        //
        // ONLY SUCCESSFULLY APPLIED PAIRS.
        //
        // We wait until ALL styling is complete.
        //
        // This prevents deletion from changing character
        // positions while other pairs are still being styled.
        //====================================================

        updateProgress(
            87,
            "Removing successfully processed C_ tags..."
        );


        var deleteList = [];


        for (
            var sp = 0;
            sp < successfulPairs.length;
            sp++
        )
        {
            var successfulPair =
                successfulPairs[sp];


            if (
                successfulPair.open &&
                successfulPair.open.isValid
            )
            {
                deleteList.push(
                    successfulPair.open
                );
            }


            if (
                successfulPair.close &&
                successfulPair.close.isValid
            )
            {
                deleteList.push(
                    successfulPair.close
                );
            }
        }


        //====================================================
        // DELETE RIGHT TO LEFT
        //
        // This is important because removing a tag changes
        // positions of text occurring after it.
        //====================================================

        deleteList.sort(
            function (a, b)
            {
                return b.index - a.index;
            }
        );


        for (
            var r = 0;
            r < deleteList.length;
            r++
        )
        {
            try
            {
                updateProgress(
                    87 +
                    (
                        (r + 1) /
                        Math.max(
                            deleteList.length,
                            1
                        )
                    ) * 8,
                    "Removing tags " +
                    (r + 1) +
                    " of " +
                    deleteList.length +
                    "..."
                );


                if (
                    deleteList[r] &&
                    deleteList[r].isValid
                )
                {
                    deleteList[r].remove();
                    deletedCount++;
                }
            }
            catch (deleteError)
            {
                failedApplications.push(
                    "Unable to delete C_ tag: " +
                    deleteError.toString()
                );
            }
        }


        //====================================================
        // CLEANUP
        //====================================================

        updateProgress(
            95,
            "Final cleanup..."
        );


        resetGrep();


        //====================================================
        // REPORT
        //====================================================

        updateProgress(
            97,
            "Creating report..."
        );


        var report =
            "STYLE MAPPING TOOL REPORT\r\r";


        report +=
            "Document : " +
            documentName +
            "\r";


        report +=
            "Application Number : " +
            applicationNumber +
            "\r";


        report +=
            "Mapping File : " +
            mapFile.fsName +
            "\r";


        report +=
            "Scope : COMPLETE THREADED STORY\r";


        report +=
            "Mapping Types : C = Character Style\r\r";


        //====================================================
        // SUMMARY
        //====================================================

        report +=
            "================================\r" +
            "SUMMARY\r" +
            "================================\r";


        report +=
            "C_ Mappings Read : " +
            mappings.length +
            "\r";


        report +=
            "C_ Tag Pairs Found : " +
            pairs.length +
            "\r";


        report +=
            "Character Styles Applied : " +
            appliedCount +
            "\r";


        report +=
            "C_ Tags Deleted : " +
            deletedCount +
            "\r";


        report +=
            "Skipped C_ Tags : " +
            skippedCount +
            "\r";


        report +=
            "Missing Mappings : " +
            missingMappingCount +
            "\r";


        report +=
            "Missing Character Styles : " +
            missingStyleCount +
            "\r";


        report +=
            "Empty C_ Content : " +
            emptyContentCount +
            "\r";


        report +=
            "Duplicate Mappings : " +
            duplicateMappings +
            "\r";


        report +=
            "Failed Applications : " +
            failedApplications.length +
            "\r\r";


        //====================================================
        // UNKNOWN TAGS
        //====================================================

        report +=
            "================================\r" +
            "UNKNOWN C_ TAGS\r" +
            "================================\r";


        if (
            unknownTags.length === 0
        )
        {
            report += "None\r";
        }
        else
        {
            for (
                var ru = 0;
                ru < unknownTags.length;
                ru++
            )
            {
                report +=
                    "<" +
                    unknownTags[ru] +
                    ">\r";
            }
        }


        report += "\r";


        //====================================================
        // MISSING CHARACTER STYLES
        //====================================================

        report +=
            "================================\r" +
            "MISSING CHARACTER STYLES\r" +
            "================================\r";


        if (
            missingCharacterStyles.length === 0
        )
        {
            report += "None\r";
        }
        else
        {
            missingCharacterStyles.sort();


            for (
                var rm = 0;
                rm < missingCharacterStyles.length;
                rm++
            )
            {
                report +=
                    missingCharacterStyles[rm] +
                    "\r";
            }
        }


        report += "\r";


        //====================================================
        // MALFORMED TAGS
        //====================================================

        report +=
            "================================\r" +
            "MALFORMED TAGS\r" +
            "================================\r";


        if (
            malformedTags.length === 0
        )
        {
            report += "None\r";
        }
        else
        {
            for (
                var rmt = 0;
                rmt < malformedTags.length;
                rmt++
            )
            {
                report +=
                    malformedTags[rmt] +
                    "\r";
            }
        }


        report += "\r";


        //====================================================
        // FAILED APPLICATIONS
        //====================================================

        report +=
            "================================\r" +
            "FAILED APPLICATIONS\r" +
            "================================\r";


        if (
            failedApplications.length === 0
        )
        {
            report += "None\r";
        }
        else
        {
            for (
                var rf = 0;
                rf < failedApplications.length;
                rf++
            )
            {
                report +=
                    failedApplications[rf] +
                    "\r";
            }
        }


        report += "\r";


        //====================================================
        // SAVE REPORT
        //====================================================

        var reportCreated = false;


        var baseName =
            documentName.replace(
                /\.indd$/i,
                ""
            );


        if (doc.saved)
        {
            var reportFile =
                new File(
                    doc.filePath.fsName +
                    "/CharacterStyle_Mapping_Tag_Report_" +
                    baseName +
                    ".txt"
                );


            reportFile.encoding = "UTF-8";


            if (
                reportFile.open("w")
            )
            {
                reportFile.write(report);
                reportFile.close();

                reportCreated = true;
            }
        }


        //====================================================
        // COMPLETE
        //====================================================

        updateProgress(
            100,
            "Completed."
        );


        $.sleep(500);


        progressWindow.close();


        //====================================================
        // FINAL MESSAGE
        //====================================================

        var message =
            "Character Style Mapping completed.";


        if (reportCreated)
        {
            message +=
                "Report saved as:\r" +
                "CharacterStyle_Mapping_Tag_Report_" +
                baseName +
                ".txt";
        }
        else if (!doc.saved)
        {
            message +=
                "Document is not saved, so the report could not be created.";
        }
        else
        {
            message +=
                "Report could not be created.";
        }


    }


    //========================================================
    // ERROR HANDLER
    //========================================================

    catch (error)
    {
        try
        {
            app.findGrepPreferences =
                NothingEnum.nothing;


            app.changeGrepPreferences =
                NothingEnum.nothing;
        }
        catch (cleanupError)
        {
        }


        try
        {
            if (progressWindow)
            {
                progressWindow.close();
            }
        }
        catch (windowError)
        {
        }


        alert(
            "Character Style Mapping Tool Error.\r\r" +
            "Error : " +
            error.message +
            "\r\r" +
            "Error Number : " +
            error.number +
            "\r" +
            "Line : " +
            error.line
        );
    }

})();
#target "InDesign"

(function ()
{
    //========================================================
    // PARAGRAPH + CHARACTER STYLE MAPPING TOOL
    //
    // LOG:
    // ParaStyle_Mapping_Tag_Report_<document>.txt
    //
    // IMPORTANT:
    // - Processing logic remains unchanged.
    // - Log is ALWAYS created when document is saved.
    // - Missing styles are reported only when the mapped tag
    //   is actually present in the document scope.
    // - Log shows STYLE NAME ONLY.
    //========================================================


    //========================================================
    // INITIAL VALIDATION
    //========================================================

    if (app.documents.length === 0)
    {
        alert("No InDesign document is open.");
        return;
    }


    if (
        app.selection.length === 0 ||
        !(app.selection[0] instanceof TextFrame)
    )
    {
        alert(
            "Please select a text frame containing tagged text."
        );
        return;
    }


    var doc =
        app.activeDocument;


    var selectedFrame =
        app.selection[0];


    var mainStory =
        selectedFrame.parentStory;


    var progressWindow =
        null;


    //========================================================
    // MAIN PROCESS
    //========================================================

    try
    {
        //====================================================
        // PROGRESS WINDOW
        //====================================================

        progressWindow =
            new Window(
                "palette",
                "Style Mapping Tool"
            );


        progressWindow.orientation =
            "column";


        progressWindow.alignChildren =
            "fill";


        progressWindow.spacing =
            10;


        progressWindow.margins =
            15;


        var titleText =
            progressWindow.add(
                "statictext",
                undefined,
                "Paragraph + Character Style Mapping Tool"
            );


        titleText.graphics.font =
            ScriptUI.newFont(
                "dialog",
                "BOLD",
                14
            );


        var stepText =
            progressWindow.add(
                "statictext",
                undefined,
                "Starting..."
            );


        var progressBar =
            progressWindow.add(
                "progressbar",
                undefined,
                0,
                100
            );


        progressBar.preferredSize.width =
            400;


        var percentText =
            progressWindow.add(
                "statictext",
                undefined,
                "0%"
            );


        percentText.alignment =
            "center";


        function updateProgress(
            percent,
            message
        )
        {
            try
            {
                progressBar.value =
                    percent;

                percentText.text =
                    Math.round(percent) +
                    "%";

                stepText.text =
                    message;

                progressWindow.update();
            }
            catch (e)
            {
            }
        }


        progressWindow.show();


        //====================================================
        // LOG STORAGE
        //====================================================

        var unknownTags =
            [];


        var unknownLookup =
            {};


        var malformedTags =
            [];


        var missingParagraphStyles =
            [];


        var missingParagraphStyleLookup =
            {};


        var missingCharacterStyles =
            [];


        var missingCharacterStyleLookup =
            {};


        var failedApplications =
            [];


        var paragraphProcessedCount =
            0;


        var characterProcessedCount =
            0;


        var footnoteCount =
            0;


        var footnoteProcessedCount =
            0;


        //====================================================
        // TRACK TAGS ACTUALLY USED
        //====================================================

        var usedParagraphTags =
            {};


        var usedCharacterTags =
            {};


        //====================================================
        // DOCUMENT NUMBER
        //====================================================

        updateProgress(
            5,
            "Reading document..."
        );


        var documentName =
            doc.name;


        var numberMatch =
            documentName.match(
                /\d{13}/
            );


        if (!numberMatch)
        {
            progressWindow.close();


            alert(
                "No 13-digit number was found in the InDesign document name.\r\r" +
                documentName
            );


            return;
        }


        var applicationNumber =
            numberMatch[0];


        //====================================================
        // STYLEMAP ROOT
        //====================================================

        var styleMapRoot =
            new Folder(
                "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
            );


        if (!styleMapRoot.exists)
        {
            progressWindow.close();


            alert(
                "STYLEMAP folder was not found.\r\r" +
                styleMapRoot.fsName
            );


            return;
        }


        //====================================================
        // APPLICATION FOLDER
        //====================================================

        var mappingFolder =
            new Folder(
                styleMapRoot.fsName +
                "\\" +
                applicationNumber
            );


        if (!mappingFolder.exists)
        {
            progressWindow.close();


            alert(
                "13-digit STYLEMAP folder was not found.\r\r" +
                "Number : " +
                applicationNumber
            );


            return;
        }


        //====================================================
        // MAPPING FILE
        //====================================================

        var mapFile =
            new File(
                mappingFolder.fsName +
                "\\paragraph_mapping.txt"
            );


        if (!mapFile.exists)
        {
            progressWindow.close();


            alert(
                "paragraph_mapping.txt was not found.\r\r" +
                mapFile.fsName
            );


            return;
        }


        //====================================================
        // READ MAPPING FILE
        //====================================================

        updateProgress(
            10,
            "Loading Paragraph and Character Style mappings..."
        );


        function readMap(file)
        {
            var result =
                [];


            file.encoding =
                "UTF-8";


            if (!file.open("r"))
            {
                return result;
            }


            while (!file.eof)
            {
                var line =
                    file.readln();


                if (!line)
                    continue;


                line =
                    line.replace(
                        /^\s+|\s+$/g,
                        ""
                    );


                if (!line)
                    continue;


                if (line.charAt(0) === "#")
                    continue;


                var parts =
                    line.split("|");


                if (parts.length < 3)
                    continue;


                var type =
                    parts[0].replace(
                        /^\s+|\s+$/g,
                        ""
                    );


                var tagField =
                    parts[1].replace(
                        /^\s+|\s+$/g,
                        ""
                    );


                var style =
                    parts
                        .slice(2)
                        .join("|")
                        .replace(
                            /^\s+|\s+$/g,
                            ""
                        );


                if (
                    (
                        type === "P" ||
                        type === "C"
                    ) &&
                    tagField &&
                    style
                )
                {
                    var tags =
                        tagField.split(",");


                    for (
                        var t = 0;
                        t < tags.length;
                        t++
                    )
                    {
                        var tag =
                            tags[t].replace(
                                /^\s+|\s+$/g,
                                ""
                            );


                        if (!tag)
                            continue;


                        result.push(
                        {
                            type: type,
                            tag: tag,
                            style: style
                        });
                    }
                }
            }


            file.close();


            return result;
        }


        var mappings =
            readMap(mapFile);


        if (mappings.length === 0)
        {
            progressWindow.close();


            alert(
                "No valid Paragraph or Character Style mappings were found.\r\r" +
                mapFile.fsName
            );


            return;
        }


        //====================================================
        // BUILD LOOKUP MAPS
        //====================================================

        var paragraphMap =
            {};


        var characterMap =
            {};


        var paragraphTags =
            [];


        var characterTags =
            [];


        var allMappedTags =
            {};


        for (
            var i = 0;
            i < mappings.length;
            i++
        )
        {
            var mapping =
                mappings[i];


            allMappedTags[
                mapping.tag
            ] = true;


            if (mapping.type === "P")
            {
                paragraphMap[
                    mapping.tag
                ] =
                    mapping.style;


                paragraphTags.push(
                    mapping.tag
                );
            }
            else
            if (mapping.type === "C")
            {
                characterMap[
                    mapping.tag
                ] =
                    mapping.style;


                characterTags.push(
                    mapping.tag
                );
            }
        }


        //====================================================
        // FIND PARAGRAPH STYLE
        //====================================================

        function findParagraphStyle(
            document,
            styleName
        )
        {
            try
            {
                var topStyles =
                    document.paragraphStyles;


                for (
                    var s = 0;
                    s < topStyles.length;
                    s++
                )
                {
                    try
                    {
                        var topStyle =
                            topStyles[s];


                        if (
                            topStyle.isValid &&
                            topStyle.name === styleName
                        )
                        {
                            return topStyle;
                        }
                    }
                    catch (e1)
                    {
                    }
                }
            }
            catch (e2)
            {
            }


            function searchGroup(group)
            {
                try
                {
                    var groupStyles =
                        group.paragraphStyles;


                    for (
                        var gs = 0;
                        gs < groupStyles.length;
                        gs++
                    )
                    {
                        try
                        {
                            var groupStyle =
                                groupStyles[gs];


                            if (
                                groupStyle.isValid &&
                                groupStyle.name === styleName
                            )
                            {
                                return groupStyle;
                            }
                        }
                        catch (e3)
                        {
                        }
                    }
                }
                catch (e4)
                {
                }


                try
                {
                    var childGroups =
                        group.paragraphStyleGroups;


                    for (
                        var cg = 0;
                        cg < childGroups.length;
                        cg++
                    )
                    {
                        try
                        {
                            var nestedResult =
                                searchGroup(
                                    childGroups[cg]
                                );


                            if (nestedResult)
                            {
                                return nestedResult;
                            }
                        }
                        catch (e5)
                        {
                        }
                    }
                }
                catch (e6)
                {
                }


                return null;
            }


            try
            {
                var rootGroups =
                    document.paragraphStyleGroups;


                for (
                    var rg = 0;
                    rg < rootGroups.length;
                    rg++
                )
                {
                    try
                    {
                        var result =
                            searchGroup(
                                rootGroups[rg]
                            );


                        if (result)
                        {
                            return result;
                        }
                    }
                    catch (e7)
                    {
                    }
                }
            }
            catch (e8)
            {
            }


            return null;
        }


        //====================================================
        // GENERIC TAG NAME
        //====================================================

        function getTagName(text)
        {
            var value =
                text.substring(
                    1,
                    text.length - 1
                );


            if (
                value.charAt(0) === "/"
            )
            {
                value =
                    value.substring(1);
            }


            return value;
        }


        //====================================================
        // C_ INDICATOR
        //====================================================

        function isCIndicatorTag(tag)
        {
            return (
                tag.indexOf("C_") === 0
            );
        }


        //====================================================
        // PROCESS ONE TEXT SCOPE
        //====================================================

        function processTextScope(
            scope,
            isFootnote,
            scopeName
        )
        {
            var tagPairs =
                [];


            var stack =
                [];


            var deleteList =
                {};


            var deleteArray =
                [];


            function markDelete(obj)
            {
                var key =
                    String(obj.index);


                if (!deleteList[key])
                {
                    deleteList[key] =
                        true;


                    deleteArray.push(
                    {
                        index:
                            obj.index,

                        length:
                            obj.contents.length,

                        object:
                            obj
                    });
                }
            }


            //================================================
            // FIND TAGS
            //================================================

            app.findGrepPreferences =
                NothingEnum.nothing;


            app.changeGrepPreferences =
                NothingEnum.nothing;


            app.findGrepPreferences.findWhat =
                "</?[A-Za-z0-9_-]+>";


            var tagObjects;


            try
            {
                tagObjects =
                    scope.findGrep();
            }
            catch (e)
            {
                failedApplications.push(
                    scopeName +
                    " - Unable to scan text scope: " +
                    e.toString()
                );


                app.findGrepPreferences =
                    NothingEnum.nothing;


                app.changeGrepPreferences =
                    NothingEnum.nothing;


                return;
            }


            app.findGrepPreferences =
                NothingEnum.nothing;


            app.changeGrepPreferences =
                NothingEnum.nothing;


            //================================================
            // BUILD TAG PAIRS
            //================================================

            for (
                var i = 0;
                i < tagObjects.length;
                i++
            )
            {
                var obj =
                    tagObjects[i];


                var text =
                    obj.contents;


                var closing =
                    text.charAt(1) === "/";


                var tag =
                    getTagName(text);


                if (!tag)
                    continue;


                //============================================
                // RECORD ACTUALLY USED MAPPED TAGS
                //============================================

                if (!closing)
                {
                    if (paragraphMap[tag] !== undefined)
                    {
                        usedParagraphTags[tag] =
                            true;
                    }


                    if (characterMap[tag] !== undefined)
                    {
                        usedCharacterTags[tag] =
                            true;
                    }
                }


                //============================================
                // UNKNOWN TAG
                //============================================

                if (
                    !allMappedTags[tag] &&
                    !isCIndicatorTag(tag)
                )
                {
                    if (
                        !unknownLookup[tag]
                    )
                    {
                        unknownLookup[tag] =
                            true;


                        unknownTags.push(
                            tag
                        );
                    }
                }


                //============================================
                // OPENING
                //============================================

                if (!closing)
                {
                    stack.push(
                    {
                        tag: tag,
                        object: obj
                    });


                    continue;
                }


                //============================================
                // CLOSING WITHOUT OPENING
                //============================================

                if (stack.length === 0)
                {
                    if (
                        !isCIndicatorTag(tag)
                    )
                    {
                        malformedTags.push(
                            scopeName +
                            " - Closing tag without opening tag: </" +
                            tag +
                            ">"
                        );
                    }


                    continue;
                }


                var top =
                    stack[
                        stack.length - 1
                    ];


                //============================================
                // NORMAL MATCH
                //============================================

                if (
                    top.tag === tag
                )
                {
                    stack.pop();


                    tagPairs.push(
                    {
                        tag: tag,
                        open: top.object,
                        close: obj
                    });


                    continue;
                }


                //============================================
                // UNMAPPED C_ TAG
                //============================================

                if (
                    isCIndicatorTag(tag) &&
                    !allMappedTags[tag]
                )
                {
                    var cMatchIndex =
                        -1;


                    for (
                        var cs =
                            stack.length - 1;
                        cs >= 0;
                        cs--
                    )
                    {
                        if (
                            stack[cs].tag === tag
                        )
                        {
                            cMatchIndex =
                                cs;


                            break;
                        }
                    }


                    if (cMatchIndex >= 0)
                    {
                        var cMatchingOpen =
                            stack[cMatchIndex];


                        stack.splice(
                            cMatchIndex,
                            1
                        );


                        tagPairs.push(
                        {
                            tag: tag,
                            open:
                                cMatchingOpen.object,
                            close: obj
                        });


                        continue;
                    }


                    continue;
                }


                //============================================
                // MISMATCHED CLOSING
                //============================================

                malformedTags.push(
                    scopeName +
                    " - Mismatched closing tag: </" +
                    tag +
                    "> after <" +
                    top.tag +
                    ">"
                );


                var matchIndex =
                    -1;


                for (
                    var s =
                        stack.length - 2;
                    s >= 0;
                    s--
                )
                {
                    if (
                        stack[s].tag === tag
                    )
                    {
                        matchIndex =
                            s;


                        break;
                    }
                }


                if (matchIndex >= 0)
                {
                    for (
                        var x =
                            stack.length - 1;
                        x > matchIndex;
                        x--
                    )
                    {
                        if (
                            !isCIndicatorTag(
                                stack[x].tag
                            )
                        )
                        {
                            malformedTags.push(
                                scopeName +
                                " - Unclosed tag: <" +
                                stack[x].tag +
                                ">"
                            );
                        }
                    }


                    var matchingOpen =
                        stack[matchIndex];


                    stack.length =
                        matchIndex;


                    tagPairs.push(
                    {
                        tag: tag,
                        open:
                            matchingOpen.object,
                        close: obj
                    });
                }
            }


            //================================================
            // REMAINING OPEN TAGS
            //================================================

            for (
                var s = 0;
                s < stack.length;
                s++
            )
            {
                if (
                    !isCIndicatorTag(
                        stack[s].tag
                    )
                )
                {
                    malformedTags.push(
                        scopeName +
                        " - Unclosed tag: <" +
                        stack[s].tag +
                        ">"
                    );
                }
            }


            //================================================
            // GET PARAGRAPH
            //================================================

            function getParagraph(
                tagObject
            )
            {
                try
                {
                    var character =
                        scope.characters[
                            tagObject.index
                        ];


                    var paras =
                        character.paragraphs
                            .everyItem()
                            .getElements();


                    if (
                        paras.length > 0
                    )
                    {
                        return paras[0];
                    }
                }
                catch (e)
                {
                }


                return null;
            }


            //================================================
            // APPLY PARAGRAPH STYLES
            //================================================

            for (
                var p = 0;
                p < tagPairs.length;
                p++
            )
            {
                var pair =
                    tagPairs[p];


                var tag =
                    pair.tag;


                if (
                    paragraphMap[tag] === undefined
                )
                {
                    continue;
                }


                var styleName =
                    paragraphMap[tag];


                var style =
                    findParagraphStyle(
                        doc,
                        styleName
                    );


                if (!style)
                {
                    continue;
                }


                try
                {
                    var openObj =
                        pair.open;


                    var closeObj =
                        pair.close;


                    var openPara =
                        getParagraph(
                            openObj
                        );


                    var closePara =
                        getParagraph(
                            closeObj
                        );


                    if (
                        !openPara ||
                        !closePara
                    )
                    {
                        failedApplications.push(
                            scopeName +
                            " - P|" +
                            tag +
                            "|" +
                            styleName +
                            " - Paragraph not found."
                        );


                        continue;
                    }


                    var openingTag =
                        "<" +
                        tag +
                        ">";


                    var closingTag =
                        "</" +
                        tag +
                        ">";


                    var openParagraphRaw =
                        openPara.contents;


                    var closeParagraphRaw =
                        closePara.contents;


                    //================================================
                    // P_FN SPECIAL HANDLING
                    //================================================

                    if (
                        tag === "P_FN" &&
                        isFootnote
                    )
                    {
                        if (
                            openParagraphRaw.indexOf(
                                openingTag
                            ) < 0
                        )
                        {
                            continue;
                        }


                        if (
                            closeParagraphRaw.indexOf(
                                closingTag
                            ) < 0
                        )
                        {
                            continue;
                        }
                    }
                    else
                    {
                        var openParagraphForCheck =
                            openParagraphRaw.replace(
                                /^[\s\u00A0\u2007\u202F\uFEFF]+/,
                                ""
                            );


                        if (
                            openParagraphForCheck.indexOf(
                                openingTag
                            ) !== 0
                        )
                        {
                            continue;
                        }


                        var closeParagraphForCheck =
                            closeParagraphRaw.replace(
                                /[\s\u00A0\u2007\u202F\uFEFF]+$/,
                                ""
                            );


                        if (
                            closeParagraphForCheck.lastIndexOf(
                                closingTag
                            ) !==
                            closeParagraphForCheck.length -
                            closingTag.length
                        )
                        {
                            continue;
                        }
                    }


                    openPara.applyParagraphStyle(
                        style,
                        false
                    );


                    var appliedStyle =
                        openPara.appliedParagraphStyle;


                    if (
                        !appliedStyle ||
                        appliedStyle.name !==
                        style.name
                    )
                    {
                        failedApplications.push(
                            scopeName +
                            " - P|" +
                            tag +
                            "|" +
                            styleName +
                            " - Verification failed."
                        );


                        continue;
                    }


                    paragraphProcessedCount++;


                    if (isFootnote)
                    {
                        footnoteProcessedCount++;
                    }


                    markDelete(
                        openObj
                    );


                    markDelete(
                        closeObj
                    );
                }
                catch (e)
                {
                    failedApplications.push(
                        scopeName +
                        " - P|" +
                        tag +
                        "|" +
                        styleName +
                        " - " +
                        e.toString()
                    );
                }
            }


            //================================================
            // APPLY CHARACTER STYLES
            //================================================

            for (
                var c = 0;
                c < tagPairs.length;
                c++
            )
            {
                var cPair =
                    tagPairs[c];


                var cTag =
                    cPair.tag;


                if (
                    characterMap[cTag] === undefined
                )
                {
                    continue;
                }


                var characterStyleName =
                    characterMap[cTag];


                var characterStyle =
                    doc.characterStyles.itemByName(
                        characterStyleName
                    );


                if (!characterStyle.isValid)
                {
                    continue;
                }


                try
                {
                    var openObj =
                        cPair.open;


                    var closeObj =
                        cPair.close;


                    var startIndex =
                        openObj.index +
                        openObj.contents.length;


                    var endIndex =
                        closeObj.index -
                        1;


                    if (
                        endIndex <
                        startIndex
                    )
                    {
                        failedApplications.push(
                            scopeName +
                            " - C|" +
                            cTag +
                            "|" +
                            characterStyleName +
                            " - No text between tags."
                        );


                        continue;
                    }


                    var contentRange =
                        scope.characters.itemByRange(
                            startIndex,
                            endIndex
                        );


                    contentRange.appliedCharacterStyle =
                        characterStyle;


                    var verification =
                        scope.characters.itemByRange(
                            startIndex,
                            endIndex
                        );


                    var verificationCharacters =
                        verification.characters
                            .everyItem()
                            .getElements();


                    var verified =
                        true;


                    for (
                        var v = 0;
                        v <
                        verificationCharacters.length;
                        v++
                    )
                    {
                        var currentCharacter =
                            verificationCharacters[v];


                        if (
                            !currentCharacter.appliedCharacterStyle ||
                            currentCharacter
                                .appliedCharacterStyle
                                .name !==
                            characterStyle.name
                        )
                        {
                            verified =
                                false;


                            break;
                        }
                    }


                    if (!verified)
                    {
                        failedApplications.push(
                            scopeName +
                            " - C|" +
                            cTag +
                            "|" +
                            characterStyleName +
                            " - Verification failed."
                        );


                        continue;
                    }


                    characterProcessedCount++;


                    markDelete(
                        openObj
                    );


                    markDelete(
                        closeObj
                    );
                }
                catch (e)
                {
                    failedApplications.push(
                        scopeName +
                        " - C|" +
                        cTag +
                        "|" +
                        characterStyleName +
                        " - " +
                        e.toString()
                    );
                }
            }


            //================================================
            // DELETE SUCCESSFULLY PROCESSED TAGS
            //================================================

            deleteArray.sort(
                function(a, b)
                {
                    return b.index -
                        a.index;
                }
            );


            for (
                var d = 0;
                d < deleteArray.length;
                d++
            )
            {
                try
                {
                    deleteArray[d].object.contents =
                        "";
                }
                catch (e)
                {
                }
            }
        }


        //====================================================
        // TABLE PROCESSING
        //====================================================

        function processMainStoryTables(
            story
        )
        {
            try
            {
                var tables =
                    story.tables
                        .everyItem()
                        .getElements();


                for (
                    var t = 0;
                    t < tables.length;
                    t++
                )
                {
                    try
                    {
                        var table =
                            tables[t];


                        if (
                            !table ||
                            !table.isValid
                        )
                        {
                            continue;
                        }


                        var cells =
                            table.cells
                                .everyItem()
                                .getElements();


                        for (
                            var c = 0;
                            c < cells.length;
                            c++
                        )
                        {
                            try
                            {
                                var cell =
                                    cells[c];


                                if (
                                    !cell ||
                                    !cell.isValid
                                )
                                {
                                    continue;
                                }


                                processTextScope(
                                    cell,
                                    false,
                                    "TABLE " +
                                    (t + 1) +
                                    " CELL " +
                                    (c + 1)
                                );
                            }
                            catch (cellError)
                            {
                                failedApplications.push(
                                    "TABLE " +
                                    (t + 1) +
                                    " CELL " +
                                    (c + 1) +
                                    " - " +
                                    cellError.toString()
                                );
                            }
                        }
                    }
                    catch (tableError)
                    {
                        failedApplications.push(
                            "TABLE " +
                            (t + 1) +
                            " - " +
                            tableError.toString()
                        );
                    }
                }
            }
            catch (e)
            {
                failedApplications.push(
                    "TABLE PROCESSING - " +
                    e.toString()
                );
            }
        }


        //====================================================
        // PROCESS TABLES
        //====================================================

        updateProgress(
            22,
            "Processing tables inside main story..."
        );


        processMainStoryTables(
            mainStory
        );


        //====================================================
        // PROCESS MAIN STORY
        //====================================================

        updateProgress(
            30,
            "Scanning complete threaded main story..."
        );


        processTextScope(
            mainStory,
            false,
            "MAIN STORY"
        );


        //====================================================
        // PROCESS FOOTNOTES
        //====================================================

        updateProgress(
            60,
            "Scanning native InDesign footnotes..."
        );


        var footnotes =
            [];


        try
        {
            footnotes =
                mainStory.footnotes
                    .everyItem()
                    .getElements();
        }
        catch (e)
        {
            try
            {
                var footnoteCollection =
                    mainStory.footnotes;


                var footnoteLength =
                    footnoteCollection.length;


                for (
                    var fn = 0;
                    fn < footnoteLength;
                    fn++
                )
                {
                    try
                    {
                        footnotes.push(
                            footnoteCollection.item(fn)
                        );
                    }
                    catch (e2)
                    {
                    }
                }
            }
            catch (e3)
            {
                footnotes =
                    [];
            }
        }


        footnoteCount =
            footnotes.length;


        for (
            var fn = 0;
            fn < footnotes.length;
            fn++
        )
        {
            try
            {
                var currentFootnote =
                    footnotes[fn];


                if (
                    !currentFootnote ||
                    !currentFootnote.isValid
                )
                {
                    continue;
                }


                var footnoteTexts =
                    currentFootnote.texts;


                if (
                    !footnoteTexts ||
                    footnoteTexts.length === 0
                )
                {
                    continue;
                }


                var footnoteText =
                    footnoteTexts[0];


                if (
                    !footnoteText ||
                    !footnoteText.isValid
                )
                {
                    continue;
                }


                processTextScope(
                    footnoteText,
                    true,
                    "FOOTNOTE " +
                    (fn + 1)
                );
            }
            catch (e)
            {
                failedApplications.push(
                    "FOOTNOTE " +
                    (fn + 1) +
                    " - Processing error: " +
                    e.toString()
                );
            }


            updateProgress(
                60 +
                (
                    footnotes.length > 0 ?
                    (fn + 1) /
                    footnotes.length *
                    20 :
                    20
                ),
                "Processing native footnote " +
                (fn + 1) +
                " of " +
                footnotes.length +
                "..."
            );
        }


        //====================================================
        // CHECK MISSING STYLES ONLY FOR USED TAGS
        //====================================================

        updateProgress(
            80,
            "Checking missing styles..."
        );


        for (
            var mp = 0;
            mp < paragraphTags.length;
            mp++
        )
        {
            var actualPTag =
                paragraphTags[mp];


            if (
                !usedParagraphTags[actualPTag]
            )
            {
                continue;
            }


            var actualPStyle =
                findParagraphStyle(
                    doc,
                    paragraphMap[actualPTag]
                );


            if (!actualPStyle)
            {
                var missingPStyle =
                    paragraphMap[actualPTag];


                if (
                    !missingParagraphStyleLookup[
                        missingPStyle
                    ]
                )
                {
                    missingParagraphStyleLookup[
                        missingPStyle
                    ] = true;


                    missingParagraphStyles.push(
                        missingPStyle
                    );
                }
            }
        }


        for (
            var mc = 0;
            mc < characterTags.length;
            mc++
        )
        {
            var actualCTag =
                characterTags[mc];


            if (
                !usedCharacterTags[actualCTag]
            )
            {
                continue;
            }


            var actualCStyle =
                doc.characterStyles.itemByName(
                    characterMap[actualCTag]
                );


            if (!actualCStyle.isValid)
            {
                var missingCStyle =
                    characterMap[actualCTag];


                if (
                    !missingCharacterStyleLookup[
                        missingCStyle
                    ]
                )
                {
                    missingCharacterStyleLookup[
                        missingCStyle
                    ] = true;


                    missingCharacterStyles.push(
                        missingCStyle
                    );
                }
            }
        }


        //====================================================
        // CLEAR OVERRIDES
        //====================================================

        updateProgress(
            82,
            "Clearing overrides from story and footnotes..."
        );


        app.doScript(
            function ()
            {
                try
                {
                    mainStory.texts
                        .everyItem()
                        .clearOverrides(
                            OverrideType.ALL
                        );
                }
                catch (e)
                {
                    failedApplications.push(
                        "MAIN STORY - Unable to clear overrides: " +
                        e.toString()
                    );
                }


                try
                {
                    var overrideFootnotes =
                        mainStory.footnotes
                            .everyItem()
                            .getElements();


                    for (
                        var ofn = 0;
                        ofn < overrideFootnotes.length;
                        ofn++
                    )
                    {
                        try
                        {
                            var overrideFootnote =
                                overrideFootnotes[ofn];


                            if (
                                overrideFootnote &&
                                overrideFootnote.isValid
                            )
                            {
                                overrideFootnote.texts
                                    .everyItem()
                                    .clearOverrides(
                                        OverrideType.ALL
                                    );
                            }
                        }
                        catch (e2)
                        {
                            failedApplications.push(
                                "FOOTNOTE " +
                                (ofn + 1) +
                                " - Unable to clear overrides: " +
                                e2.toString()
                            );
                        }
                    }
                }
                catch (e3)
                {
                    failedApplications.push(
                        "FOOTNOTES - Unable to clear overrides: " +
                        e3.toString()
                    );
                }
            },
            ScriptLanguage.JAVASCRIPT,
            undefined,
            UndoModes.ENTIRE_SCRIPT,
            "Clear Overrides - Selected Story + Footnotes"
        );


        //====================================================
        // CLEAR GREP
        //====================================================

        app.findGrepPreferences =
            NothingEnum.nothing;


        app.changeGrepPreferences =
            NothingEnum.nothing;


        //====================================================
        // CREATE LOG - ALWAYS
        //====================================================

        updateProgress(
            88,
            "Creating log file..."
        );


        var report =
            "STYLE MAPPING REPORT\r\r";


        report +=
            "Document: " +
            doc.name +
            "\r";


        report +=
            "Application: " +
            applicationNumber +
            "\r\r";


        //====================================================
        // MISSING PARAGRAPH STYLES
        //====================================================

        report +=
            "MISSING PARAGRAPH STYLES\r";


        if (
            missingParagraphStyles.length === 0
        )
        {
            report +=
                "None\r";
        }
        else
        {
            for (
                var rmp = 0;
                rmp < missingParagraphStyles.length;
                rmp++
            )
            {
                report +=
                    missingParagraphStyles[rmp] +
                    "\r";
            }
        }


        report +=
            "\r";


        //====================================================
        // MISSING CHARACTER STYLES
        //====================================================

        report +=
            "MISSING CHARACTER STYLES\r";


        if (
            missingCharacterStyles.length === 0
        )
        {
            report +=
                "None\r";
        }
        else
        {
            for (
                var rmc = 0;
                rmc < missingCharacterStyles.length;
                rmc++
            )
            {
                report +=
                    missingCharacterStyles[rmc] +
                    "\r";
            }
        }


        report +=
            "\r";


        //====================================================
        // UNKNOWN TAGS
        //====================================================

        report +=
            "UNKNOWN TAGS\r";


        if (
            unknownTags.length === 0
        )
        {
            report +=
                "None\r";
        }
        else
        {
            for (
                var rut = 0;
                rut < unknownTags.length;
                rut++
            )
            {
                report +=
                    "<" +
                    unknownTags[rut] +
                    ">\r";
            }
        }


        report +=
            "\r";


        //====================================================
        // MALFORMED TAGS
        //====================================================

        report +=
            "MALFORMED TAGS\r";


        if (
            malformedTags.length === 0
        )
        {
            report +=
                "None\r";
        }
        else
        {
            for (
                var rmt = 0;
                rmt < malformedTags.length;
                rmt++
            )
            {
                report +=
                    malformedTags[rmt] +
                    "\r";
            }
        }


        report +=
            "\r";


        //====================================================
        // FAILED APPLICATIONS
        //====================================================

        report +=
            "FAILED APPLICATIONS\r";


        if (
            failedApplications.length === 0
        )
        {
            report +=
                "None\r";
        }
        else
        {
            for (
                var rfa = 0;
                rfa < failedApplications.length;
                rfa++
            )
            {
                report +=
                    failedApplications[rfa] +
                    "\r";
            }
        }


        report +=
            "\r";


        //====================================================
        // RESULT
        //====================================================

        report +=
            "RESULT\r";


        if (
            missingParagraphStyles.length > 0 ||
            missingCharacterStyles.length > 0 ||
            unknownTags.length > 0 ||
            malformedTags.length > 0 ||
            failedApplications.length > 0
        )
        {
            report +=
                "STATUS : COMPLETED WITH WARNINGS\r";
        }
        else
        {
            report +=
                "STATUS : COMPLETED\r";
        }


        //====================================================
        // SAVE TXT LOG
        //====================================================

        var reportCreated =
            false;


        var baseName =
            doc.name.replace(
                /\.indd$/i,
                ""
            );


        if (doc.saved)
        {
            var reportFile =
                new File(
                    doc.filePath.fsName +
                    "/ParaStyle_Mapping_Tag_Report_" +
                    baseName +
                    ".txt"
                );


            reportFile.encoding =
                "UTF-8";


            if (
                reportFile.open("w")
            )
            {
                reportFile.write(
                    report
                );


                reportFile.close();


                reportCreated =
                    true;
            }
        }


        //====================================================
        // COMPLETE
        //====================================================

        updateProgress(
            100,
            "Completed."
        );


        $.sleep(300);


        progressWindow.close();


        //====================================================
        // FINAL MESSAGE
        //====================================================

        var message =
            "Style processing completed.";
    }


    //========================================================
    // ERROR HANDLER
    //========================================================

    catch (error)
    {
        try
        {
            app.findGrepPreferences =
                NothingEnum.nothing;


            app.changeGrepPreferences =
                NothingEnum.nothing;
        }
        catch (e1)
        {
        }


        try
        {
            if (progressWindow)
                progressWindow.close();
        }
        catch (e2)
        {
        }


        alert(
            "Style Mapping Tool encountered an error.\r\r" +
            "Error : " +
            error.message +
            "\r\r" +
            "Line : " +
            error.line
        );
    }

})();

#target indesign

(function () {

    //--------------------------------------------------
    // CHECK DOCUMENT
    //--------------------------------------------------

    if (app.documents.length === 0) {
        alert("Open an InDesign document.");
        return;
    }

    var doc = app.activeDocument;


    //--------------------------------------------------
    // FILE NAME / ISBN
    //--------------------------------------------------

    var indesignFileName = doc.name;
    var isbnMatch = indesignFileName.match(/\d{13}/);

    if (!isbnMatch) {
        alert(
            "13-digit number not found in InDesign file name.\n\n" +
            "File:\n" + indesignFileName +
            "\n\nScript stopped."
        );
        return;
    }

    var isbn13 = isbnMatch[0];


    //--------------------------------------------------
    // STYLEMAP ROOT
    //--------------------------------------------------

    var styleMapRoot = new Folder(
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
    );

    if (!styleMapRoot.exists) {
        alert(
            "STYLEMAP folder not found:\n\n" +
            styleMapRoot.fsName +
            "\n\nScript stopped."
        );
        return;
    }


    //--------------------------------------------------
    // ISBN FOLDER
    //--------------------------------------------------

    var isbnFolder = new Folder(
        styleMapRoot.fsName + "/" + isbn13
    );

    if (!isbnFolder.exists) {
        alert(
            "Matching STYLEMAP folder not found.\n\n" +
            "13-digit number:\n" +
            isbn13 +
            "\n\nExpected folder:\n" +
            isbnFolder.fsName +
            "\n\nScript stopped."
        );
        return;
    }


    //--------------------------------------------------
    // RULE FILE
    //--------------------------------------------------

    var file = new File(
        isbnFolder.fsName + "/Liststyle_mapping.txt"
    );

    if (!file.exists) {
        alert(
            "Rule TXT file not found.\n\n" +
            "Expected file:\n" +
            file.fsName +
            "\n\nScript stopped."
        );
        return;
    }


    //--------------------------------------------------
    // LOG FILE
    //--------------------------------------------------

    var logFile = new File(
        doc.filePath + "/StyleErrorLog.txt"
    );


    function writeLog(message) {

        try {

            if (logFile.open("a")) {
                logFile.writeln(message);
                logFile.close();
            }

        }
        catch (e) {}

    }


    //--------------------------------------------------
    // CLEAR LOG
    //--------------------------------------------------

    try {

        if (logFile.open("w")) {

            logFile.writeln(
                "Paragraph Style Conversion Log"
            );

            logFile.writeln(
                "================================"
            );

            logFile.writeln(
                "InDesign File : " +
                indesignFileName
            );

            logFile.writeln(
                "13-Digit Number : " +
                isbn13
            );

            logFile.writeln(
                "Rule File : " +
                file.fsName
            );

            logFile.writeln("");

            logFile.close();
        }

    }
    catch (e) {}


    //--------------------------------------------------
    // NORMALIZE NAME
    //--------------------------------------------------

    function normalizeName(name) {

        if (
            name === undefined ||
            name === null
        ) {
            return "";
        }

        name = String(name);

        name = name.replace(/^\uFEFF/, "");
        name = name.replace(/\u00A0/g, " ");
        name = name.replace(/\t/g, " ");
        name = name.replace(/ +/g, " ");
        name = name.replace(/^\s+|\s+$/g, "");

        return name;
    }


    //--------------------------------------------------
    // READ RULES
    //--------------------------------------------------

    var rules = [];

    file.encoding = "UTF-8";

    if (!file.open("r")) {

        alert(
            "Unable to open rule TXT file:\n\n" +
            file.fsName
        );

        return;
    }


    while (!file.eof) {

        var line = file.readln();

        line = line.replace(/^\uFEFF/, "");
        line = line.replace(/^\s+|\s+$/g, "");

        if (line === "") {
            continue;
        }

        if (line.charAt(0) === "#") {
            continue;
        }

        var parts = line.split("|");

        if (parts.length !== 2) {

            writeLog(
                "INVALID RULE : " +
                line
            );

            continue;
        }

        var source =
            normalizeName(parts[0]);

        var styles =
            parts[1].split(",");

        if (styles.length !== 4) {

            writeLog(
                "INVALID STYLE COUNT : " +
                line
            );

            continue;
        }

        rules.push({

            source: source,

            first:
                normalizeName(styles[0]),

            middle:
                normalizeName(styles[1]),

            last:
                normalizeName(styles[2]),

            single:
                normalizeName(styles[3])

        });

    }

    file.close();


    if (rules.length === 0) {

        alert(
            "No valid rules found.\n\n" +
            file.fsName
        );

        return;
    }


    //--------------------------------------------------
    // BUILD STYLE FAMILY MAP
    //
    // Every source + first + middle + last + single
    // belongs to the same logical family.
    //
    // Example:
    //
    // UL|ULF,ULM,ULL,UL
    //
    // UL  -> UL
    // ULF -> UL
    // ULM -> UL
    // ULL -> UL
    //--------------------------------------------------

    var styleFamilyMap = {};


    function addFamilyStyle(styleName, sourceName) {

        styleName =
            normalizeName(styleName);

        sourceName =
            normalizeName(sourceName);

        if (styleName === "") {
            return;
        }

        styleFamilyMap[styleName] =
            sourceName;
    }


    for (
        r = 0;
        r < rules.length;
        r++
    ) {

        addFamilyStyle(
            rules[r].source,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].first,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].middle,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].last,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].single,
            rules[r].source
        );

    }


    //--------------------------------------------------
    // FIND STYLE IN GROUP
    //--------------------------------------------------

    function findStyleInGroup(
        group,
        targetName
    ) {

        var style;
        var i;
        var nestedGroup;
        var result;

        try {

            for (
                i = 0;
                i < group.paragraphStyles.length;
                i++
            ) {

                style =
                    group.paragraphStyles[i];

                if (
                    normalizeName(style.name) ===
                    targetName
                ) {

                    return style;
                }
            }

        }
        catch (e) {

            return null;
        }


        try {

            for (
                i = 0;
                i < group.paragraphStyleGroups.length;
                i++
            ) {

                nestedGroup =
                    group.paragraphStyleGroups[i];

                result =
                    findStyleInGroup(
                        nestedGroup,
                        targetName
                    );

                if (result !== null) {
                    return result;
                }
            }

        }
        catch (e) {}


        return null;
    }


    //--------------------------------------------------
    // GET PARAGRAPH STYLE
    //--------------------------------------------------

    var missingStyles = [];
    var missingStyleMap = {};


    function getStyle(styleName) {

        var targetName =
            normalizeName(styleName);

        var style;
        var i;

        if (targetName === "") {
            return null;
        }


        //--------------------------------------------------
        // ROOT STYLES
        //--------------------------------------------------

        try {

            for (
                i = 0;
                i < doc.paragraphStyles.length;
                i++
            ) {

                style =
                    doc.paragraphStyles[i];

                if (
                    normalizeName(style.name) ===
                    targetName
                ) {

                    return style;
                }
            }

        }
        catch (e) {}


        //--------------------------------------------------
        // STYLE GROUPS
        //--------------------------------------------------

        try {

            for (
                i = 0;
                i < doc.paragraphStyleGroups.length;
                i++
            ) {

                style =
                    findStyleInGroup(
                        doc.paragraphStyleGroups[i],
                        targetName
                    );

                if (style !== null) {
                    return style;
                }
            }

        }
        catch (e) {}


        //--------------------------------------------------
        // MISSING
        //--------------------------------------------------

        if (!missingStyleMap[targetName]) {

            missingStyleMap[targetName] = true;

            missingStyles.push(
                targetName
            );
        }

        return null;
    }


    //--------------------------------------------------
    // RESOLVE TARGET STYLES
    //--------------------------------------------------

    for (
        r = 0;
        r < rules.length;
        r++
    ) {

        rules[r].firstStyle =
            getStyle(rules[r].first);

        rules[r].middleStyle =
            getStyle(rules[r].middle);

        rules[r].lastStyle =
            getStyle(rules[r].last);

        rules[r].singleStyle =
            getStyle(rules[r].single);

    }


    //--------------------------------------------------
    // GET ACTUAL PARAGRAPH STYLE
    //--------------------------------------------------

    function getCurrentStyle(paragraph) {

        try {

            return normalizeName(
                paragraph
                    .appliedParagraphStyle
                    .name
            );

        }
        catch (e) {

            return "";
        }
    }


    //--------------------------------------------------
    // GET LOGICAL BASE STYLE
    //
    // UL / ULF / ULM / ULL
    // all return UL
    //
    // BL / BLF / BLL
    // all return BL
    //--------------------------------------------------

    function getBaseStyle(styleName) {

        styleName =
            normalizeName(styleName);

        if (
            styleFamilyMap[styleName] !==
            undefined
        ) {

            return styleFamilyMap[styleName];
        }

        return styleName;
    }


    //--------------------------------------------------
    // FIND RULE BY BASE STYLE
    //--------------------------------------------------

    function getRuleBySource(sourceName) {

        sourceName =
            normalizeName(sourceName);

        for (
            var x = 0;
            x < rules.length;
            x++
        ) {

            if (
                rules[x].source ===
                sourceName
            ) {

                return rules[x];
            }
        }

        return null;
    }


    //--------------------------------------------------
    // COUNTERS
    //--------------------------------------------------

    var changedCount = 0;

    var singleCount = 0;
    var firstCount = 0;
    var middleCount = 0;
    var lastCount = 0;

    var alreadyCorrectCount = 0;
    var alreadyBaseCount = 0;


    //--------------------------------------------------
    // APPLY STYLE
    //--------------------------------------------------

    function applyStyle(
        paragraph,
        targetStyle,
        targetName,
        type,
        sourceName
    ) {

        if (!targetStyle) {
            return;
        }

        var current =
            getCurrentStyle(paragraph);


        //--------------------------------------------------
        // ALREADY EXACT TARGET
        //--------------------------------------------------

        if (
            current ===
            normalizeName(targetName)
        ) {

            alreadyCorrectCount++;

            writeLog(
                "ALREADY CORRECT : " +
                type +
                " : " +
                sourceName +
                " -> " +
                targetName
            );

            return;
        }


        //--------------------------------------------------
        // APPLY
        //--------------------------------------------------

        try {

            paragraph.appliedParagraphStyle =
                targetStyle;

            changedCount++;


            if (type === "Single") {
                singleCount++;
            }
            else if (type === "First") {
                firstCount++;
            }
            else if (type === "Middle") {
                middleCount++;
            }
            else if (type === "Last") {
                lastCount++;
            }


            writeLog(
                "CHANGED : " +
                type +
                " : " +
                current +
                " -> " +
                targetName
            );

        }
        catch (e) {

            writeLog(
                "ERROR : " +
                type +
                " : " +
                sourceName +
                " -> " +
                targetName
            );

            writeLog(
                String(e)
            );

        }
    }


    //--------------------------------------------------
    // SCAN ALL STORIES
    //--------------------------------------------------

    var storyIndex;
    var paras;
    var i;
    var j;

    for (
        storyIndex = 0;
        storyIndex < doc.stories.length;
        storyIndex++
    ) {

        paras =
            doc.stories[storyIndex].paragraphs;

        i = 0;


        while (i < paras.length) {

            //--------------------------------------------------
            // CURRENT ACTUAL STYLE
            //--------------------------------------------------

            var actualStyle =
                getCurrentStyle(paras[i]);


            //--------------------------------------------------
            // CONVERT ACTUAL STYLE TO LOGICAL BASE
            //--------------------------------------------------

            var baseStyle =
                getBaseStyle(actualStyle);


            //--------------------------------------------------
            // FIND RULE
            //--------------------------------------------------

            var rule =
                getRuleBySource(baseStyle);


            //--------------------------------------------------
            // NOT A MAPPED LIST STYLE
            //--------------------------------------------------

            if (rule === null) {

                i++;
                continue;
            }


            //--------------------------------------------------
            // FIND COMPLETE LOGICAL FAMILY GROUP
            //
            // IMPORTANT:
            //
            // UL
            // ULF
            // ULM
            // ULL
            // UL
            //
            // is treated as:
            //
            // UL
            // UL
            // UL
            // UL
            // UL
            //--------------------------------------------------

            var start = i;
            var count = 0;


            while (i < paras.length) {

                var paragraphStyle =
                    getCurrentStyle(
                        paras[i]
                    );

                var paragraphBase =
                    getBaseStyle(
                        paragraphStyle
                    );


                if (
                    paragraphBase !==
                    rule.source
                ) {

                    break;
                }


                count++;
                i++;
            }


            //--------------------------------------------------
            // SINGLE
            //--------------------------------------------------

            if (count === 1) {

                applyStyle(
                    paras[start],
                    rule.singleStyle,
                    rule.single,
                    "Single",
                    rule.source
                );

                continue;
            }


            //--------------------------------------------------
            // MULTIPLE
            //--------------------------------------------------

            //--------------------------------------------------
            // FIRST
            //--------------------------------------------------

            applyStyle(
                paras[start],
                rule.firstStyle,
                rule.first,
                "First",
                rule.source
            );


            //--------------------------------------------------
            // MIDDLE
            //--------------------------------------------------

            for (
                j = start + 1;
                j < start + count - 1;
                j++
            ) {

                applyStyle(
                    paras[j],
                    rule.middleStyle,
                    rule.middle,
                    "Middle",
                    rule.source
                );
            }


            //--------------------------------------------------
            // LAST
            //--------------------------------------------------

            applyStyle(
                paras[start + count - 1],
                rule.lastStyle,
                rule.last,
                "Last",
                rule.source
            );

        }

    }


    //--------------------------------------------------
    // COMPLETION LOG
    //--------------------------------------------------

    writeLog("");
    writeLog("COMPLETED");
    writeLog("---------");

    writeLog(
        "Single Changed : " +
        singleCount
    );

    writeLog(
        "First Changed : " +
        firstCount
    );

    writeLog(
        "Middle Changed : " +
        middleCount
    );

    writeLog(
        "Last Changed : " +
        lastCount
    );

    writeLog(
        "Total Changed : " +
        changedCount
    );

    writeLog(
        "Already Correct : " +
        alreadyCorrectCount
    );

    writeLog(
        "Missing Styles : " +
        missingStyles.length
    );


    //--------------------------------------------------
    // MISSING STYLES TEXT
    //--------------------------------------------------

    var missingText = "";

    if (
        missingStyles.length > 0
    ) {

        missingText =
            "\n\nMissing Styles:\n" +
            missingStyles.join("\n");
    }


    //--------------------------------------------------
    // FINAL ALERT
    //--------------------------------------------------

})();

#target indesign

(function () {

    //--------------------------------------------------
    // CHECK DOCUMENT
    //--------------------------------------------------

    if (app.documents.length === 0) {
        alert("Open an InDesign document.");
        return;
    }

    var doc = app.activeDocument;


    //--------------------------------------------------
    // FILE NAME / ISBN
    //--------------------------------------------------

    var indesignFileName = doc.name;
    var isbnMatch = indesignFileName.match(/\d{13}/);

    if (!isbnMatch) {
        alert(
            "13-digit number not found in InDesign file name.\n\n" +
            "File:\n" + indesignFileName +
            "\n\nScript stopped."
        );
        return;
    }

    var isbn13 = isbnMatch[0];


    //--------------------------------------------------
    // STYLEMAP ROOT
    //--------------------------------------------------

    var styleMapRoot = new Folder(
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
    );

    if (!styleMapRoot.exists) {
        alert(
            "STYLEMAP folder not found:\n\n" +
            styleMapRoot.fsName +
            "\n\nScript stopped."
        );
        return;
    }


    //--------------------------------------------------
    // ISBN FOLDER
    //--------------------------------------------------

    var isbnFolder = new Folder(
        styleMapRoot.fsName + "/" + isbn13
    );

    if (!isbnFolder.exists) {
        alert(
            "Matching STYLEMAP folder not found.\n\n" +
            "13-digit number:\n" +
            isbn13 +
            "\n\nExpected folder:\n" +
            isbnFolder.fsName +
            "\n\nScript stopped."
        );
        return;
    }


    //--------------------------------------------------
    // RULE FILE
    //--------------------------------------------------

    var file = new File(
        isbnFolder.fsName + "/Liststyle_mapping.txt"
    );

    if (!file.exists) {
        alert(
            "Rule TXT file not found.\n\n" +
            "Expected file:\n" +
            file.fsName +
            "\n\nScript stopped."
        );
        return;
    }


    //--------------------------------------------------
    // LOG FILE
    //--------------------------------------------------

    var logFile = new File(
        doc.filePath + "/StyleErrorLog.txt"
    );


    function writeLog(message) {

        try {

            if (logFile.open("a")) {
                logFile.writeln(message);
                logFile.close();
            }

        }
        catch (e) {}

    }


    //--------------------------------------------------
    // CLEAR LOG
    //--------------------------------------------------

    try {

        if (logFile.open("w")) {

            logFile.writeln(
                "Paragraph Style Conversion Log"
            );

            logFile.writeln(
                "================================"
            );

            logFile.writeln(
                "InDesign File : " +
                indesignFileName
            );

            logFile.writeln(
                "13-Digit Number : " +
                isbn13
            );

            logFile.writeln(
                "Rule File : " +
                file.fsName
            );

            logFile.writeln("");

            logFile.close();
        }

    }
    catch (e) {}


    //--------------------------------------------------
    // NORMALIZE NAME
    //--------------------------------------------------

    function normalizeName(name) {

        if (
            name === undefined ||
            name === null
        ) {
            return "";
        }

        name = String(name);

        name = name.replace(/^\uFEFF/, "");
        name = name.replace(/\u00A0/g, " ");
        name = name.replace(/\t/g, " ");
        name = name.replace(/ +/g, " ");
        name = name.replace(/^\s+|\s+$/g, "");

        return name;
    }


    //--------------------------------------------------
    // READ RULES
    //--------------------------------------------------

    var rules = [];

    file.encoding = "UTF-8";

    if (!file.open("r")) {

        alert(
            "Unable to open rule TXT file:\n\n" +
            file.fsName
        );

        return;
    }


    while (!file.eof) {

        var line = file.readln();

        line = line.replace(/^\uFEFF/, "");
        line = line.replace(/^\s+|\s+$/g, "");

        if (line === "") {
            continue;
        }

        if (line.charAt(0) === "#") {
            continue;
        }

        var parts = line.split("|");

        if (parts.length !== 2) {

            writeLog(
                "INVALID RULE : " +
                line
            );

            continue;
        }

        var source =
            normalizeName(parts[0]);

        var styles =
            parts[1].split(",");

        if (styles.length !== 4) {

            writeLog(
                "INVALID STYLE COUNT : " +
                line
            );

            continue;
        }

        rules.push({

            source: source,

            first:
                normalizeName(styles[0]),

            middle:
                normalizeName(styles[1]),

            last:
                normalizeName(styles[2]),

            single:
                normalizeName(styles[3])

        });

    }

    file.close();


    if (rules.length === 0) {

        alert(
            "No valid rules found.\n\n" +
            file.fsName
        );

        return;
    }


    //--------------------------------------------------
    // BUILD STYLE FAMILY MAP
    //
    // Every source + first + middle + last + single
    // belongs to the same logical family.
    //
    // Example:
    //
    // UL|ULF,ULM,ULL,UL
    //
    // UL  -> UL
    // ULF -> UL
    // ULM -> UL
    // ULL -> UL
    //--------------------------------------------------

    var styleFamilyMap = {};


    function addFamilyStyle(styleName, sourceName) {

        styleName =
            normalizeName(styleName);

        sourceName =
            normalizeName(sourceName);

        if (styleName === "") {
            return;
        }

        styleFamilyMap[styleName] =
            sourceName;
    }


    for (
        r = 0;
        r < rules.length;
        r++
    ) {

        addFamilyStyle(
            rules[r].source,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].first,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].middle,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].last,
            rules[r].source
        );

        addFamilyStyle(
            rules[r].single,
            rules[r].source
        );

    }


    //--------------------------------------------------
    // FIND STYLE IN GROUP
    //--------------------------------------------------

    function findStyleInGroup(
        group,
        targetName
    ) {

        var style;
        var i;
        var nestedGroup;
        var result;

        try {

            for (
                i = 0;
                i < group.paragraphStyles.length;
                i++
            ) {

                style =
                    group.paragraphStyles[i];

                if (
                    normalizeName(style.name) ===
                    targetName
                ) {

                    return style;
                }
            }

        }
        catch (e) {

            return null;
        }


        try {

            for (
                i = 0;
                i < group.paragraphStyleGroups.length;
                i++
            ) {

                nestedGroup =
                    group.paragraphStyleGroups[i];

                result =
                    findStyleInGroup(
                        nestedGroup,
                        targetName
                    );

                if (result !== null) {
                    return result;
                }
            }

        }
        catch (e) {}


        return null;
    }


    //--------------------------------------------------
    // GET PARAGRAPH STYLE
    //--------------------------------------------------

    var missingStyles = [];
    var missingStyleMap = {};


    function getStyle(styleName) {

        var targetName =
            normalizeName(styleName);

        var style;
        var i;

        if (targetName === "") {
            return null;
        }


        //--------------------------------------------------
        // ROOT STYLES
        //--------------------------------------------------

        try {

            for (
                i = 0;
                i < doc.paragraphStyles.length;
                i++
            ) {

                style =
                    doc.paragraphStyles[i];

                if (
                    normalizeName(style.name) ===
                    targetName
                ) {

                    return style;
                }
            }

        }
        catch (e) {}


        //--------------------------------------------------
        // STYLE GROUPS
        //--------------------------------------------------

        try {

            for (
                i = 0;
                i < doc.paragraphStyleGroups.length;
                i++
            ) {

                style =
                    findStyleInGroup(
                        doc.paragraphStyleGroups[i],
                        targetName
                    );

                if (style !== null) {
                    return style;
                }
            }

        }
        catch (e) {}


        //--------------------------------------------------
        // MISSING
        //--------------------------------------------------

        if (!missingStyleMap[targetName]) {

            missingStyleMap[targetName] = true;

            missingStyles.push(
                targetName
            );
        }

        return null;
    }


    //--------------------------------------------------
    // RESOLVE TARGET STYLES
    //--------------------------------------------------

    for (
        r = 0;
        r < rules.length;
        r++
    ) {

        rules[r].firstStyle =
            getStyle(rules[r].first);

        rules[r].middleStyle =
            getStyle(rules[r].middle);

        rules[r].lastStyle =
            getStyle(rules[r].last);

        rules[r].singleStyle =
            getStyle(rules[r].single);

    }


    //--------------------------------------------------
    // GET ACTUAL PARAGRAPH STYLE
    //--------------------------------------------------

    function getCurrentStyle(paragraph) {

        try {

            return normalizeName(
                paragraph
                    .appliedParagraphStyle
                    .name
            );

        }
        catch (e) {

            return "";
        }
    }


    //--------------------------------------------------
    // GET LOGICAL BASE STYLE
    //
    // UL / ULF / ULM / ULL
    // all return UL
    //
    // BL / BLF / BLL
    // all return BL
    //--------------------------------------------------

    function getBaseStyle(styleName) {

        styleName =
            normalizeName(styleName);

        if (
            styleFamilyMap[styleName] !==
            undefined
        ) {

            return styleFamilyMap[styleName];
        }

        return styleName;
    }


    //--------------------------------------------------
    // FIND RULE BY BASE STYLE
    //--------------------------------------------------

    function getRuleBySource(sourceName) {

        sourceName =
            normalizeName(sourceName);

        for (
            var x = 0;
            x < rules.length;
            x++
        ) {

            if (
                rules[x].source ===
                sourceName
            ) {

                return rules[x];
            }
        }

        return null;
    }


    //--------------------------------------------------
    // COUNTERS
    //--------------------------------------------------

    var changedCount = 0;

    var singleCount = 0;
    var firstCount = 0;
    var middleCount = 0;
    var lastCount = 0;

    var alreadyCorrectCount = 0;
    var alreadyBaseCount = 0;


    //--------------------------------------------------
    // APPLY STYLE
    //--------------------------------------------------

    function applyStyle(
        paragraph,
        targetStyle,
        targetName,
        type,
        sourceName
    ) {

        if (!targetStyle) {
            return;
        }

        var current =
            getCurrentStyle(paragraph);


        //--------------------------------------------------
        // ALREADY EXACT TARGET
        //--------------------------------------------------

        if (
            current ===
            normalizeName(targetName)
        ) {

            alreadyCorrectCount++;

            writeLog(
                "ALREADY CORRECT : " +
                type +
                " : " +
                sourceName +
                " -> " +
                targetName
            );

            return;
        }


        //--------------------------------------------------
        // APPLY
        //--------------------------------------------------

        try {

            paragraph.appliedParagraphStyle =
                targetStyle;

            changedCount++;


            if (type === "Single") {
                singleCount++;
            }
            else if (type === "First") {
                firstCount++;
            }
            else if (type === "Middle") {
                middleCount++;
            }
            else if (type === "Last") {
                lastCount++;
            }


            writeLog(
                "CHANGED : " +
                type +
                " : " +
                current +
                " -> " +
                targetName
            );

        }
        catch (e) {

            writeLog(
                "ERROR : " +
                type +
                " : " +
                sourceName +
                " -> " +
                targetName
            );

            writeLog(
                String(e)
            );

        }
    }


    //--------------------------------------------------
    // SCAN ALL STORIES
    //--------------------------------------------------

    var storyIndex;
    var paras;
    var i;
    var j;

    for (
        storyIndex = 0;
        storyIndex < doc.stories.length;
        storyIndex++
    ) {

        paras =
            doc.stories[storyIndex].paragraphs;

        i = 0;


        while (i < paras.length) {

            //--------------------------------------------------
            // CURRENT ACTUAL STYLE
            //--------------------------------------------------

            var actualStyle =
                getCurrentStyle(paras[i]);


            //--------------------------------------------------
            // CONVERT ACTUAL STYLE TO LOGICAL BASE
            //--------------------------------------------------

            var baseStyle =
                getBaseStyle(actualStyle);


            //--------------------------------------------------
            // FIND RULE
            //--------------------------------------------------

            var rule =
                getRuleBySource(baseStyle);


            //--------------------------------------------------
            // NOT A MAPPED LIST STYLE
            //--------------------------------------------------

            if (rule === null) {

                i++;
                continue;
            }


            //--------------------------------------------------
            // FIND COMPLETE LOGICAL FAMILY GROUP
            //
            // IMPORTANT:
            //
            // UL
            // ULF
            // ULM
            // ULL
            // UL
            //
            // is treated as:
            //
            // UL
            // UL
            // UL
            // UL
            // UL
            //--------------------------------------------------

            var start = i;
            var count = 0;


            while (i < paras.length) {

                var paragraphStyle =
                    getCurrentStyle(
                        paras[i]
                    );

                var paragraphBase =
                    getBaseStyle(
                        paragraphStyle
                    );


                if (
                    paragraphBase !==
                    rule.source
                ) {

                    break;
                }


                count++;
                i++;
            }


            //--------------------------------------------------
            // SINGLE
            //--------------------------------------------------

            if (count === 1) {

                applyStyle(
                    paras[start],
                    rule.singleStyle,
                    rule.single,
                    "Single",
                    rule.source
                );

                continue;
            }


            //--------------------------------------------------
            // MULTIPLE
            //--------------------------------------------------

            //--------------------------------------------------
            // FIRST
            //--------------------------------------------------

            applyStyle(
                paras[start],
                rule.firstStyle,
                rule.first,
                "First",
                rule.source
            );


            //--------------------------------------------------
            // MIDDLE
            //--------------------------------------------------

            for (
                j = start + 1;
                j < start + count - 1;
                j++
            ) {

                applyStyle(
                    paras[j],
                    rule.middleStyle,
                    rule.middle,
                    "Middle",
                    rule.source
                );
            }


            //--------------------------------------------------
            // LAST
            //--------------------------------------------------

            applyStyle(
                paras[start + count - 1],
                rule.lastStyle,
                rule.last,
                "Last",
                rule.source
            );

        }

    }


    //--------------------------------------------------
    // COMPLETION LOG
    //--------------------------------------------------

    writeLog("");
    writeLog("COMPLETED");
    writeLog("---------");

    writeLog(
        "Single Changed : " +
        singleCount
    );

    writeLog(
        "First Changed : " +
        firstCount
    );

    writeLog(
        "Middle Changed : " +
        middleCount
    );

    writeLog(
        "Last Changed : " +
        lastCount
    );

    writeLog(
        "Total Changed : " +
        changedCount
    );

    writeLog(
        "Already Correct : " +
        alreadyCorrectCount
    );

    writeLog(
        "Missing Styles : " +
        missingStyles.length
    );


    //--------------------------------------------------
    // MISSING STYLES TEXT
    //--------------------------------------------------

    var missingText = "";

    if (
        missingStyles.length > 0
    ) {

        missingText =
            "\n\nMissing Styles:\n" +
            missingStyles.join("\n");
    }


    //--------------------------------------------------
    // FINAL ALERT
    //--------------------------------------------------

})();

#target "InDesign"

if (app.documents.length == 0) {
    alert("Please open an InDesign document.");
    exit();
}

var doc = app.activeDocument;


//--------------------------------------------------
// Get InDesign File Name
//--------------------------------------------------

var indesignFileName = doc.name;


//--------------------------------------------------
// Find 13-Digit Number Anywhere in File Name
//
// Example:
// text_9798216378143_anytext.indd
//
// Result:
// 9798216378143
//--------------------------------------------------

var isbnMatch = indesignFileName.match(/\d{13}/);

if (!isbnMatch) {

    alert(
        "13-digit number not found in InDesign file name.\n\n" +
        "File:\n" +
        indesignFileName +
        "\n\n" +
        "Script stopped."
    );

    exit();
}

var isbn13 = isbnMatch[0];


//--------------------------------------------------
// STYLEMAP Root Folder
//--------------------------------------------------

var styleMapRoot = new Folder(
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
);


//--------------------------------------------------
// Check STYLEMAP Root Folder
//--------------------------------------------------

if (!styleMapRoot.exists) {

    alert(
        "STYLEMAP folder not found:\n\n" +
        styleMapRoot.fsName +
        "\n\n" +
        "Script stopped."
    );

    exit();
}


//--------------------------------------------------
// Find Matching 13-Digit Folder
//
// Example:
//
// STYLEMAP
//    |
//    +-- 9798216378143
//           |
//           +-- staghead.txt
//--------------------------------------------------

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

    exit();
}


//--------------------------------------------------
// Find staghead.txt Automatically
//--------------------------------------------------

var mapFile = new File(
    isbnFolder.fsName + "/staghead.txt"
);

if (!mapFile.exists) {

    alert(
        "Style Mapping File not found.\n\n" +
        "13-digit number:\n" +
        isbn13 +
        "\n\n" +
        "Expected file:\n" +
        mapFile.fsName +
        "\n\n" +
        "Script stopped."
    );

    exit();
}


//--------------------------------------------------
// Log File in Same Folder as INDD
//--------------------------------------------------

var logFile = new File(
    doc.filePath + "/StyleErrorLog.txt"
);


function writeLog(message) {

    if (logFile.open("a")) {
        logFile.writeln(message);
        logFile.close();
    }

}


//--------------------------------------------------
// Clear Old Log
//--------------------------------------------------

if (logFile.open("w")) {

    logFile.writeln("Style Change Log");
    logFile.writeln("----------------");
    logFile.writeln(
        "InDesign File : " + indesignFileName
    );
    logFile.writeln(
        "13-Digit Number : " + isbn13
    );
    logFile.writeln(
        "Mapping Folder : " + isbnFolder.fsName
    );
    logFile.writeln(
        "Mapping File : " + mapFile.fsName
    );
    logFile.writeln("");

    logFile.close();
}


//--------------------------------------------------
// Read Mapping File
//--------------------------------------------------

mapFile.encoding = "UTF-8";

if (!mapFile.open("r")) {

    alert(
        "Unable to open Style Mapping File:\n\n" +
        mapFile.fsName +
        "\n\n" +
        "Script stopped."
    );

    writeLog(
        "Unable to open mapping file : " +
        mapFile.fsName
    );

    exit();
}

var data = mapFile.read();

mapFile.close();


//--------------------------------------------------
// Parse Mapping File
//
// Expected:
//
// ParentStyle|CurrentStyle|ChangeStyle
//--------------------------------------------------

var lines = data.split(/\r?\n/);

var rules = [];

for (var i = 0; i < lines.length; i++) {

    var line = lines[i].replace(
        /^\s+|\s+$/g,
        ""
    );


    // Ignore blank lines
    if (line == "")
        continue;


    // Ignore comments
    if (line.charAt(0) == "#")
        continue;


    var parts = line.split("|");


    if (parts.length == 3) {

        var parentStyle =
            parts[0].replace(
                /^\s+|\s+$/g,
                ""
            );

        var currentStyle =
            parts[1].replace(
                /^\s+|\s+$/g,
                ""
            );

        var changeStyle =
            parts[2].replace(
                /^\s+|\s+$/g,
                ""
            );


        rules.push({
            parentStyle: parentStyle,
            currentStyle: currentStyle,
            changeStyle: changeStyle
        });

    }
    else {

        writeLog(
            "Invalid mapping line : " +
            line
        );

    }
}


//--------------------------------------------------
// Get All Paragraphs
//--------------------------------------------------

var paragraphs = doc.stories.everyItem()
    .paragraphs
    .everyItem()
    .getElements();


//--------------------------------------------------
// Apply Styles
//--------------------------------------------------

var changedCount = 0;

var missingStyleCount = 0;


for (var p = 1; p < paragraphs.length; p++) {

    var previousStyle =
        paragraphs[p - 1]
            .appliedParagraphStyle.name;

    var currentStyle =
        paragraphs[p]
            .appliedParagraphStyle.name;


    //--------------------------------------------------
    // Check Mapping Rules
    //--------------------------------------------------

    for (var r = 0; r < rules.length; r++) {

        if (
            previousStyle ==
                rules[r].parentStyle &&
            currentStyle ==
                rules[r].currentStyle
        ) {

            var targetStyle =
                doc.paragraphStyles.itemByName(
                    rules[r].changeStyle
                );


            //--------------------------------------------------
            // Target Style Exists
            //--------------------------------------------------

            if (targetStyle.isValid) {

                paragraphs[p]
                    .appliedParagraphStyle =
                    targetStyle;

                changedCount++;


                writeLog(
                    "Applied : " +
                    previousStyle +
                    " + " +
                    currentStyle +
                    " -> " +
                    rules[r].changeStyle
                );

            }


            //--------------------------------------------------
            // Target Style Missing
            //--------------------------------------------------

            else {

                missingStyleCount++;


                writeLog(
                    "Missing Style : " +
                    rules[r].changeStyle +
                    " | Previous : " +
                    previousStyle +
                    " | Current : " +
                    currentStyle
                );

            }


            // Stop after first matching rule
            break;
        }
    }
}


//--------------------------------------------------
// Completion Log
//--------------------------------------------------

writeLog("");

writeLog(
    "Completed. Paragraphs checked : " +
    paragraphs.length +
    " | Styles changed : " +
    changedCount +
    " | Missing styles : " +
    missingStyleCount
);


//--------------------------------------------------
// Completion Message
//--------------------------------------------------

#target "InDesign"

(function () {

// =========================================================
// CHECK DOCUMENT
// =========================================================

if (app.documents.length === 0) {
    alert("Please open an InDesign document.");
    return;
}

var doc = app.activeDocument;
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
        "\n\nScript stopped."
    );
    return;
}

var isbn13 = isbnMatch[0];

// =========================================================
// STYLEMAP ROOT
// =========================================================

var styleMapRoot = new Folder(
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
);

if (!styleMapRoot.exists) {
    alert(
        "STYLEMAP folder not found:\n\n" +
        styleMapRoot.fsName +
        "\n\nScript stopped."
    );
    return;
}

// =========================================================
// ISBN FOLDER
// =========================================================

var isbnFolder = new Folder(
    styleMapRoot.fsName + "/" + isbn13
);

if (!isbnFolder.exists) {
    alert(
        "Matching STYLEMAP folder not found.\n\n" +
        "13-digit number:\n" +
        isbn13 +
        "\n\nExpected folder:\n" +
        isbnFolder.fsName +
        "\n\nScript stopped."
    );
    return;
}

// =========================================================
// MAPPING FILE
// =========================================================

var file = new File(
    isbnFolder.fsName + "/charector style changer.txt"
);

if (!file.exists) {
    alert(
        "Style Mapping File not found.\n\n" +
        "Expected file:\n" +
        file.fsName +
        "\n\nScript stopped."
    );
    return;
}

// =========================================================
// LOG FILE
// =========================================================

var logFile;

try {
    logFile = new File(
        doc.filePath + "/StyleErrorLog.txt"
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
// LOG BUFFER
// =========================================================

var logBuffer = [];

function addLog(message) {
    logBuffer.push(message);

    // Flush periodically so memory does not grow forever.
    if (logBuffer.length >= 500) {
        flushLog();
    }
}

function flushLog() {

    if (logBuffer.length === 0) {
        return;
    }

    try {

        if (logFile.open("a")) {

            for (var i = 0; i < logBuffer.length; i++) {
                logFile.writeln(logBuffer[i]);
            }

            logFile.close();

        }

        logBuffer = [];

    }
    catch (e) {
        $.writeln("Log error: " + e);
    }
}

// =========================================================
// CREATE LOG
// =========================================================

try {

    if (logFile.open("w")) {

        logFile.writeln("Style Change Log");
        logFile.writeln("----------------");
        logFile.writeln(
            "InDesign File : " +
            indesignFileName
        );
        logFile.writeln(
            "13-Digit Number : " +
            isbn13
        );
        logFile.writeln(
            "Mapping Folder : " +
            isbnFolder.fsName
        );
        logFile.writeln(
            "Mapping File : " +
            file.fsName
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
// READ MAPPING FILE
// =========================================================

file.encoding = "UTF-8";

if (!file.open("r")) {

    alert(
        "Cannot open mapping file:\n\n" +
        file.fsName
    );

    addLog(
        "Unable to open mapping file : " +
        file.fsName
    );

    flushLog();
    return;
}

var content = file.read();

file.close();

content = content.replace(/\r\n/g, "\n");
content = content.replace(/\r/g, "\n");

var lines = content.split("\n");

// =========================================================
// READ MAPPINGS
// =========================================================

var mappings = {};
var currentParaStyle = null;

for (var i = 0; i < lines.length; i++) {

    var line = lines[i].replace(
        /^\s+|\s+$/g,
        ""
    );

    if (line === "") {
        continue;
    }

    if (line.charAt(0) === "#") {
        continue;
    }

    // -----------------------------------------------------
    // Paragraph style
    // -----------------------------------------------------

    if (line.indexOf("|") === -1) {

        currentParaStyle = line;

        if (!mappings[currentParaStyle]) {
            mappings[currentParaStyle] = {};
        }

        continue;
    }

    // -----------------------------------------------------
    // Character mapping
    // -----------------------------------------------------

    if (currentParaStyle !== null) {

        var parts = line.split("|");

        if (parts.length >= 2) {

            var oldStyle =
                parts[0].replace(
                    /^\s+|\s+$/g,
                    ""
                );

            var newStyle =
                parts[1].replace(
                    /^\s+|\s+$/g,
                    ""
                );

            mappings[currentParaStyle][oldStyle] =
                newStyle;

        }
        else {

            addLog(
                "Invalid mapping line : " +
                line
            );

        }

    }
    else {

        addLog(
            "Mapping found before paragraph style : " +
            line
        );

    }
}

// =========================================================
// CHARACTER STYLE CACHE
// =========================================================

var characterStyleCache = {};

function getCharacterStyle(styleName) {

    if (characterStyleCache[styleName] !== undefined) {
        return characterStyleCache[styleName];
    }

    try {

        var style =
            doc.characterStyles.itemByName(
                styleName
            );

        if (style.isValid) {

            characterStyleCache[styleName] = style;
            return style;

        }

    }
    catch (e) {}

    characterStyleCache[styleName] = null;

    return null;
}

// =========================================================
// NONE STYLE
// =========================================================

var noneStyle = null;

try {

    noneStyle =
        doc.characterStyles.itemByName("[None]");

}
catch (e) {

    noneStyle = null;

}

// =========================================================
// COUNTERS
// =========================================================

var paragraphCount = 0;
var overridesCleared = 0;
var characterStylesChanged = 0;
var changedToNone = 0;
var missingStyles = 0;
var errors = 0;

// =========================================================
// PROGRESS WINDOW
// =========================================================

var progressWindow = new Window(
    "palette",
    "Style Mapping"
);

progressWindow.orientation = "column";
progressWindow.alignChildren = ["fill", "top"];

var statusText = progressWindow.add(
    "statictext",
    undefined,
    "Preparing..."
);

var progressBar = progressWindow.add(
    "progressbar",
    undefined,
    0,
    100
);

progressBar.preferredSize.width = 400;

var stopButton = progressWindow.add(
    "button",
    undefined,
    "Stop"
);

var stopped = false;

stopButton.onClick = function () {
    stopped = true;
    stopButton.enabled = false;
    statusText.text = "Stopping safely...";
};

progressWindow.show();

// =========================================================
// COUNT TOTAL STORIES/PARAGRAPHS
// =========================================================

var totalParagraphs = 0;

for (var ts = 0; ts < doc.stories.length; ts++) {

    if (stopped) {
        break;
    }

    try {

        var storyForCount = doc.stories[ts];

        for (
            var tp = 0;
            tp < storyForCount.paragraphs.length;
            tp++
        ) {

            var countPara =
                storyForCount.paragraphs[tp];

            var countStyle = "";

            try {

                countStyle =
                    countPara.appliedParagraphStyle.name;

            }
            catch (e) {
                continue;
            }

            if (mappings[countStyle]) {
                totalParagraphs++;
            }
        }

    }
    catch (e) {}

}

if (totalParagraphs === 0) {

    progressWindow.close();

    alert(
        "No matching paragraph styles were found.\n\n" +
        "Nothing was changed."
    );

    return;
}

// =========================================================
// PROCESS STORIES
// =========================================================

var processedParagraphs = 0;

for (
    var s = 0;
    s < doc.stories.length;
    s++
) {

    if (stopped) {
        break;
    }

    var story = doc.stories[s];

    var paragraphs;

    try {
        paragraphs = story.paragraphs;
    }
    catch (e) {
        addLog(
            "Could not access story paragraphs : " +
            e
        );
        errors++;
        continue;
    }

    for (
        var p = 0;
        p < paragraphs.length;
        p++
    ) {

        if (stopped) {
            break;
        }

        var para = paragraphs[p];

        var paraStyleName = "";

        try {

            paraStyleName =
                para.appliedParagraphStyle.name;

        }
        catch (e) {
            continue;
        }

        // -------------------------------------------------
        // Only mapped paragraph styles
        // -------------------------------------------------

        if (!mappings[paraStyleName]) {
            continue;
        }

        paragraphCount++;
        processedParagraphs++;

        // -------------------------------------------------
        // Update progress
        // -------------------------------------------------

        var percent =
            Math.round(
                (processedParagraphs /
                    totalParagraphs) * 100
            );

        progressBar.value = percent;

        statusText.text =
            "Processing: " +
            paraStyleName +
            " (" +
            processedParagraphs +
            "/" +
            totalParagraphs +
            ")";

        progressWindow.update();

        // =================================================
        // STEP 1
        // CLEAR PARAGRAPH OVERRIDES
        // =================================================

        try {

            var paraStyle =
                doc.paragraphStyles.itemByName(
                    paraStyleName
                );

            if (paraStyle.isValid) {

                para.applyParagraphStyle(
                    paraStyle,
                    true
                );

                overridesCleared++;
            }

        }
        catch (e) {

            errors++;

            addLog(
                "Could not clear overrides for : " +
                paraStyleName +
                " | Error : " +
                e
            );

        }

        // =================================================
        // STEP 2
        // CHARACTER STYLE MAPPING
        //
        // Use FIND/CHANGE instead of examining every
        // character individually.
        // =================================================

        var styleMap =
            mappings[paraStyleName];

        for (
            var oldStyleName in styleMap
        ) {

            if (stopped) {
                break;
            }

            var newStyleName =
                styleMap[oldStyleName];

            var oldStyle =
                getCharacterStyle(
                    oldStyleName
                );

            if (oldStyle === null) {

                missingStyles++;

                addLog(
                    "Character style not found : " +
                    oldStyleName +
                    " | Paragraph Style : " +
                    paraStyleName
                );

                continue;
            }

            var destinationStyle = null;

            if (
                newStyleName === "[None]"
            ) {

                destinationStyle = noneStyle;

                if (destinationStyle === null) {

                    errors++;

                    addLog(
                        "Could not find [None] character style."
                    );

                    continue;
                }

            }
            else {

                destinationStyle =
                    getCharacterStyle(
                        newStyleName
                    );

                if (
                    destinationStyle === null
                ) {

                    missingStyles++;

                    addLog(
                        "Character style not found : " +
                        newStyleName +
                        " | Paragraph Style : " +
                        paraStyleName
                    );

                    continue;
                }
            }

            // ------------------------------------------------
            // Restrict find/change to current paragraph
            // ------------------------------------------------

            try {

                app.findTextPreferences =
                    NothingEnum.nothing;

                app.changeTextPreferences =
                    NothingEnum.nothing;

                app.findTextPreferences
                    .appliedCharacterStyle =
                    oldStyle;

                app.changeTextPreferences
                    .appliedCharacterStyle =
                    destinationStyle;

                var changed =
                    para.changeText();

                if (changed && changed.length) {

                    characterStylesChanged +=
                        changed.length;

                    if (
                        newStyleName === "[None]"
                    ) {

                        changedToNone +=
                            changed.length;
                    }

                    addLog(
                        "Character style changed : " +
                        paraStyleName +
                        " | " +
                        oldStyleName +
                        " -> " +
                        newStyleName +
                        " | Count : " +
                        changed.length
                    );
                }

            }
            catch (e) {

                errors++;

                addLog(
                    "Find/change error : " +
                    paraStyleName +
                    " | " +
                    oldStyleName +
                    " -> " +
                    newStyleName +
                    " | Error : " +
                    e
                );

            }

            // ------------------------------------------------
            // Reset preferences immediately
            // ------------------------------------------------

            app.findTextPreferences =
                NothingEnum.nothing;

            app.changeTextPreferences =
                NothingEnum.nothing;
        }

    }
}

// =========================================================
// RESET FIND/CHANGE
// =========================================================

app.findTextPreferences =
    NothingEnum.nothing;

app.changeTextPreferences =
    NothingEnum.nothing;

// =========================================================
// IMPORTANT:
// DO NOT AUTOMATICALLY DELETE OVERSET TEXT
//
// The original script could delete real content from
// an overset story.
// =========================================================

var oversetStories = 0;

for (
    var os = 0;
    os < doc.stories.length;
    os++
) {

    try {

        if (doc.stories[os].overflows) {
            oversetStories++;
        }

    }
    catch (e) {}

}

// =========================================================
// FINISH LOG
// =========================================================

if (stopped) {

    addLog("");
    addLog("PROCESS STOPPED BY USER.");

}
else {

    addLog("");
    addLog("Completed successfully.");

}

addLog(
    "Paragraphs processed : " +
    paragraphCount
);

addLog(
    "All overrides cleared : " +
    overridesCleared
);

addLog(
    "Character styles changed : " +
    characterStylesChanged
);

addLog(
    "Changed to [None] : " +
    changedToNone
);

addLog(
    "Overset stories : " +
    oversetStories
);

addLog(
    "Missing character styles : " +
    missingStyles
);

addLog(
    "Errors : " +
    errors
);

flushLog();

// =========================================================
// CLOSE PROGRESS WINDOW
// =========================================================

progressWindow.close();

// =========================================================
// RESULT
// =========================================================

var result =
    (stopped
        ? "PROCESS STOPPED.\n\n"
        : "Completed successfully.\n\n") +

    "\n\nLog File:\n" +
    logFile.fsName;


})();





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



})();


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


})();

#target "InDesign"

(function () {

var inputPath =
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\FLOW\\Cleanup\\TEXT\\Cleanup.txt";

var inputFile = new File(inputPath);

if (!inputFile.exists) {
    alert("Input TXT not found:\n\n" + inputPath);
    return;
}

if (!inputFile.open("r")) {
    alert("Cannot open TXT file.");
    return;
}

var text = inputFile.read();
inputFile.close();

var lines = text.split(/\r\n|\r|\n/);

var total = 0;
var success = 0;
var failed = 0;

// ================================================
// RUN EXACTLY 3 VALID JSX / JSXBIN ENTRIES
// ================================================

for (var i = 0; i < lines.length; i++) {

    var filePath = lines[i];

    // Remove spaces
    filePath = filePath.replace(/^\s+|\s+$/g, "");

    // Remove surrounding quotes
    filePath = filePath.replace(/^["']|["']$/g, "");

    // Skip blank lines
    if (filePath == "") {
        continue;
    }

    var scriptFile = new File(filePath);

    // ============================================
    // FILE NOT FOUND
    // Does NOT count toward the 3 valid entries
    // ============================================

    if (!scriptFile.exists) {

        $.writeln(
            "FILE NOT FOUND: " +
            filePath
        );

        failed++;

        continue;
    }

    // ============================================
    // CHECK FILE TYPE
    // Only JSX / JSXBIN are valid
    // ============================================

    var isValidScript =
        /\.jsx$/i.test(scriptFile.name) ||
        /\.jsxbin$/i.test(scriptFile.name);

    if (!isValidScript) {

        $.writeln(
            "UNSUPPORTED FILE: " +
            scriptFile.name
        );

        failed++;

        continue;
    }

    // ============================================
    // VALID SCRIPT
    // This counts toward the 3-script limit
    // ============================================

    total++;

    $.writeln(
        "===================================="
    );

    $.writeln(
        "Running " + total + ": " +
        scriptFile.name
    );

    try {

        app.doScript(
            scriptFile,
            ScriptLanguage.JAVASCRIPT
        );

        success++;

        $.writeln(
            "FINISHED: " +
            scriptFile.name
        );

    }
    catch (e) {

        failed++;

        alert(
            "ERROR while running:\n\n" +
            scriptFile.name +
            "\n\nError:\n" +
            e.toString()
        );

        // Continue looking for the next valid script
    }

    // ============================================
    // STOP AFTER 3 VALID ENTRIES
    // ============================================

    if (total == 3) {
        break;
    }
}

// ================================================
// FINAL REPORT
// ================================================

alert(
    "SCRIPTS PROCESSED\n\n" +
    "Valid Scripts : " + total +
    "\nSuccess       : " + success +
    "\nFailed        : " + failed
);


})();

#target "InDesign"


// =========================================================
// CHECK DOCUMENT
// =========================================================

if (app.documents.length == 0) {
    exit();
}

var doc = app.activeDocument;


// =========================================================
// SETTINGS
// =========================================================

var styleMapRoot =
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP";

var thirteenDigitStyleName = "ISBN";


// =========================================================
// GET INDD FILE
// =========================================================

var inddFile = doc.fullName;

if (!inddFile.exists) {
    exit();
}

var inddFileName = inddFile.name;


// =========================================================
// FIND 13-DIGIT NUMBER FROM INDD NAME
// =========================================================

var isbnMatch =
    inddFileName.match(/[0-9]{13}/);

if (isbnMatch == null) {
    exit();
}

var isbnNumber = isbnMatch[0];


// =========================================================
// BUILD STYLEMAP FOLDER
// =========================================================

var isbnFolderPath =
    styleMapRoot + "\\" + isbnNumber;

var isbnFolder =
    new Folder(isbnFolderPath);

if (!isbnFolder.exists) {
    exit();
}


// =========================================================
// MASTER PAGE TXT
// =========================================================

var txtPath =
    isbnFolderPath + "\\master page.txt";

var txtFile =
    new File(txtPath);

if (!txtFile.exists) {
    exit();
}


// =========================================================
// READ TXT
// =========================================================

txtFile.encoding = "UTF-8";

if (!txtFile.open("r")) {
    exit();
}

var content =
    txtFile.read();

txtFile.close();

var lines =
    content.split(/\r?\n/);




// =========================================================
// COUNTERS
// =========================================================

var appliedCount = 0;
var deletedFrameCount = 0;
var linkedStoryCount = 0;
var alreadyCorrectCount = 0;
var ignoredSlugFrameCount = 0;
var pagesCheckedCount = 0;

var notFoundStyles = [];
var notFoundMasters = [];
var noLabelAFrames = [];
var conflictFrames = [];
var failedDeleteFrames = [];
var multiStylePages = [];
var finalIssues = [];
var finalCleanupCount = 0;
var finalRevertedCount = 0;
var finalOkCount = 0;
var targetCount = 0;

// Ask for confirmation (list of pages) before changing anything.
var confirmBeforeRun = true;


// =========================================================
// ISBN CHARACTER STYLE
// =========================================================

var thirteenDigitStyle =
    doc.characterStyles.itemByName(
        thirteenDigitStyleName
    );

var thirteenDigitStyleFound =
    thirteenDigitStyle.isValid;

var thirteenDigitCount = 0;


// =========================================================
// HELPER:
// CHECK WHETHER FRAME IS A SLUG FRAME
//
// InDesign does not provide a direct "isSlugFrame"
// property for TextFrame.
//
// A slug frame is outside the page area. Therefore,
// check the CENTER of the frame against the page bounds.
//
// Frames whose center is outside the page bounds are
// treated as slug frames and completely ignored.
//
// =========================================================

function isSlugFrame(frame) {

    try {

        if (
            frame == null ||
            !frame.isValid
        ) {
            return false;
        }


        var page =
            frame.parentPage;


        if (page == null) {
            return true;
        }


        var frameBounds =
            frame.geometricBounds;

        var pageBounds =
            page.bounds;


        var frameCenterY =
            (frameBounds[0] + frameBounds[2]) / 2;

        var frameCenterX =
            (frameBounds[1] + frameBounds[3]) / 2;


        var pageTop =
            pageBounds[0];

        var pageLeft =
            pageBounds[1];

        var pageBottom =
            pageBounds[2];

        var pageRight =
            pageBounds[3];


        if (
            frameCenterY < pageTop ||
            frameCenterY > pageBottom ||
            frameCenterX < pageLeft ||
            frameCenterX > pageRight
        ) {

            return true;
        }


        return false;

    }
    catch (e) {

        return false;
    }
}


// =========================================================
// HELPER:
// FIND MASTER TEXT FRAME WITH SCRIPT LABEL "A"
//
// Running head, slug and every other master frame are
// ignored. Only the frame labelled "A" is used.
// If the master has a left and a right page, the "A" frame
// on the same side as the document page is preferred.
// =========================================================

function findMasterFrameA(master, page) {

    var candidates = [];

    var masterFrames =
        master.textFrames;


    for (var mf = 0;
         mf < masterFrames.length;
         mf++) {

        try {

            var f =
                masterFrames[mf];

            var lbl =
                String(f.label).replace(
                    /^\s+|\s+$/g,
                    ""
                );

            if (
                lbl == "A" &&
                f.parentPage != null
            ) {
                candidates.push(f);
            }

        }
        catch (e) {
            // Ignore invalid master items.
        }
    }


    if (candidates.length == 0) {
        return null;
    }


    for (var c = 0;
         c < candidates.length;
         c++) {

        try {

            if (
                candidates[c].parentPage.side ==
                page.side
            ) {
                return candidates[c];
            }

        }
        catch (e2) {
            // Ignore.
        }
    }


    return candidates[0];
}


// =========================================================
// HELPER:
// FIND OVERRIDDEN COPY OF A MASTER FRAME ON A PAGE
// =========================================================

function findOverrideForMaster(page, masterFrame) {

    if (
        page == null ||
        !page.isValid ||
        masterFrame == null ||
        !masterFrame.isValid
    ) {
        return null;
    }


    var pageFrames =
        page.textFrames;


    for (var pf = 0;
         pf < pageFrames.length;
         pf++) {

        try {

            var candidate =
                pageFrames[pf];

            if (isSlugFrame(candidate)) {
                continue;
            }

            if (
                sameObject(
                    candidate.overriddenMasterPageItem,
                    masterFrame
                )
            ) {
                return candidate;
            }

        }
        catch (e) {
            // Ignore invalid page items.
        }
    }


    return null;
}


// =========================================================
// HELPER:
// SAFE GETTER FOR NEXT FRAME IN THREAD
// =========================================================

function getNextFrame(frame) {

    try {

        var n =
            frame.nextTextFrame;

        if (
            n != null &&
            n.isValid
        ) {
            return n;
        }

    }
    catch (e) {
        // No next frame.
    }

    return null;
}


// =========================================================
// HELPER:
// IS THIS FRAME FREE TO RECEIVE A STORY?
//
// The master "A" frame override must be empty and not
// threaded to anything.
// =========================================================

function isEmptyUnlinkedFrame(frame) {

    try {

        if (frame.contents != "") {
            return false;
        }

        if (frame.previousTextFrame != null) {
            return false;
        }

        if (getNextFrame(frame) != null) {
            return false;
        }

        return true;

    }
    catch (e) {
        return false;
    }
}


// =========================================================
// HELPER:
// DELETE A TEXT FRAME SAFELY
//
// Unlocks the frame (and its layer, temporarily) if needed,
// then removes it. Returns true when the frame is gone.
// =========================================================

function deleteFrameSafely(frame) {

    if (
        frame == null ||
        !frame.isValid
    ) {
        return true;
    }

    var layer = null;
    var layerWasLocked = false;

    try {

        layer = frame.itemLayer;

        if (layer != null && layer.locked) {
            layerWasLocked = true;
            layer.locked = false;
        }

        if (frame.locked) {
            frame.locked = false;
        }

        frame.remove();

    }
    catch (e) {

        $.writeln("Delete failed: " + e);
    }

    try {

        if (layerWasLocked && layer != null) {
            layer.locked = true;
        }

    }
    catch (e2) {
        // Ignore.
    }

    return !frame.isValid;
}


// =========================================================
// SMALL HELPERS
// =========================================================

function trimText(t) {

    return String(t).replace(/^\s+|\s+$/g, "");
}

function sameObject(a, b) {

    try {

        if (a == null || b == null) {
            return false;
        }

        return a.id == b.id;

    }
    catch (e) {
        return false;
    }
}

function idInList(list, id) {

    for (var i = 0; i < list.length; i++) {

        if (list[i] == id) {
            return true;
        }
    }

    return false;
}

function pushUnique(arr, value) {

    for (var u = 0; u < arr.length; u++) {

        if (arr[u] == value) {
            return;
        }
    }

    arr.push(value);
}


// =========================================================
// RESOLVE MASTER-PAGE AND PARAGRAPH-STYLE MAPPINGS
//
// MasterName|ParagraphStyleName
//
// Called again before every page (and every re-check of a
// page), so each page starts from the current document.
//
// Only pages that contain a paragraph with one of these
// styles are ever changed. Every other page is untouched.
// =========================================================

var mappings = [];

function buildMappings() {

    var result = [];

    for (var i = 0;
         i < lines.length;
         i++) {

        var line =
            lines[i];

        if (line.replace(/\s/g, "") == "") {
            continue;
        }

        var data =
            line.split("|");

        if (data.length < 2) {
            continue;
        }

        var masterName =
            trimText(data[0]);

        var paraStyleName =
            trimText(data[1]);

        var mappedMaster =
            doc.masterSpreads.itemByName(
                masterName
            );

        if (!mappedMaster.isValid) {

            pushUnique(notFoundMasters, masterName);

            continue;
        }

        var mappedStyle =
            doc.paragraphStyles.itemByName(
                paraStyleName
            );

        if (!mappedStyle.isValid) {

            pushUnique(notFoundStyles, paraStyleName);

            continue;
        }

        result.push({
            index: result.length,
            masterName: masterName,
            paraStyleName: paraStyleName,
            master: mappedMaster,
            paraStyle: mappedStyle
        });
    }

    return result;
}


// =========================================================
// HELPER:
// FIND ALL MAPPINGS WHOSE PARAGRAPH STYLE STARTS IN A FRAME
//
// A page can contain two or three mapped paragraph styles.
// All of them are returned (no duplicates), so processPage
// can choose ONE master for the whole page.
// =========================================================

function findMappingsInFrame(frame) {

    var found = [];
    var paras;
    var total;

    try {

        paras = frame.paragraphs;
        total = paras.length;

    }
    catch (e) {
        return found;
    }


    for (var k = 0; k < total; k++) {

        var para;
        var style;

        try {

            para = paras[k];
            style = para.appliedParagraphStyle;

        }
        catch (e1) {
            continue;
        }


        for (var m = 0; m < mappings.length; m++) {

            if (!sameObject(style, mappings[m].paraStyle)) {
                continue;
            }


            // The paragraph must START in this frame.

            try {

                var pf = para.parentTextFrames;

                if (
                    pf.length > 0 &&
                    !sameObject(pf[0], frame)
                ) {
                    break;
                }

            }
            catch (e2) {
                // Keep going.
            }


            var already = false;

            for (var x = 0; x < found.length; x++) {

                if (found[x].index == mappings[m].index) {
                    already = true;
                }
            }

            if (!already) {
                found.push(mappings[m]);
            }

            break; // first matching mapping (TXT order) wins
        }
    }

    return found;
}


// =========================================================
// PROCESS ONE PAGE
//
// 1. Collect every mapped paragraph style on the page.
// 2. A page can have only ONE master, so the mapping that
//    appears FIRST in master page.txt wins. The other
//    styles on the page never change the page again
//    (they are listed in the final report).
// 3. Apply that master, link the existing story to its
//    "A" frame and delete the old frame.
//
// Returns true  = the page was changed (re-check it)
//         false = nothing (more) to do
// =========================================================

function processPage(page, firstPass) {

    var frames;

    try {

        frames =
            page.textFrames.everyItem().getElements();

    }
    catch (e) {
        return false;
    }


    // -----------------------------------------------------
    // 1. Collect hits (frame + mapping) on this page.
    // -----------------------------------------------------

    var hits = [];

    for (var f = 0; f < frames.length; f++) {

        var fr = frames[f];

        try {

            if (fr == null || !fr.isValid) {
                continue;
            }

            var ms = findMappingsInFrame(fr);

            if (ms.length == 0) {
                continue;
            }

            if (isSlugFrame(fr)) {

                if (firstPass) {
                    ignoredSlugFrameCount++;
                }

                continue;
            }

            for (var q = 0; q < ms.length; q++) {
                hits.push({ frame: fr, mapping: ms[q] });
            }

        }
        catch (fe) {
            // Ignore this frame.
        }
    }

    if (hits.length == 0) {
        return false;
    }


    // -----------------------------------------------------
    // 2. Pick ONE winning mapping (lowest TXT line).
    // -----------------------------------------------------

    var winner = hits[0].mapping;

    for (var h = 1; h < hits.length; h++) {

        if (hits[h].mapping.index < winner.index) {
            winner = hits[h].mapping;
        }
    }

    if (firstPass) {

        for (var h2 = 0; h2 < hits.length; h2++) {

            if (hits[h2].mapping.index != winner.index) {

                pushUnique(
                    multiStylePages,
                    "Page " + page.name +
                    " | used " + winner.paraStyleName +
                    " -> " + winner.masterName +
                    " | also has " +
                    hits[h2].mapping.paraStyleName
                );
            }
        }
    }

    var winFrames = [];

    for (var h3 = 0; h3 < hits.length; h3++) {

        if (hits[h3].mapping.index == winner.index) {
            winFrames.push(hits[h3].frame);
        }
    }

    var master = winner.master;


    try {

        // -------------------------------------------------
        // Master text frame labelled "A" (checked BEFORE the
        // master is applied).
        // -------------------------------------------------

        var masterFrame =
            findMasterFrameA(master, page);

        if (
            masterFrame == null ||
            !masterFrame.isValid
        ) {

            if (firstPass) {

                pushUnique(
                    noLabelAFrames,
                    "Page " + page.name +
                    " | " + winner.masterName
                );
            }

            return false;
        }


        // -------------------------------------------------
        // Already the master "A" frame? Nothing to do.
        // -------------------------------------------------

        for (var w = 0; w < winFrames.length; w++) {

            var ov = null;

            try {
                ov = winFrames[w].overriddenMasterPageItem;
            }
            catch (oe) {
                ov = null;
            }

            if (sameObject(ov, masterFrame)) {

                if (firstPass) {
                    alreadyCorrectCount++;
                }

                return false;
            }
        }


        // -------------------------------------------------
        // Old frame = first frame holding the winning style.
        // -------------------------------------------------

        var oldFrame = winFrames[0];

        if (oldFrame == null || !oldFrame.isValid) {
            return false;
        }

        var oldStory = oldFrame.parentStory;

        if (oldStory == null || !oldStory.isValid) {
            return false;
        }


        // -------------------------------------------------
        // Apply the master only if necessary.
        // -------------------------------------------------

        var masterApplied = false;

        try {
            masterApplied =
                sameObject(page.appliedMaster, master);
        }
        catch (mc) {
            masterApplied = false;
        }

        if (!masterApplied) {

            page.appliedMaster = master;
            appliedCount++;
        }


        // -------------------------------------------------
        // Find / create the "A" frame on the page.
        // -------------------------------------------------

        var newFrame =
            findOverrideForMaster(page, masterFrame);

        if (newFrame == null || !newFrame.isValid) {

            try {
                newFrame = masterFrame.override(page);
            }
            catch (overrideError) {
                newFrame =
                    findOverrideForMaster(page, masterFrame);
            }
        }

        if (newFrame == null || !newFrame.isValid) {

            pushUnique(
                conflictFrames,
                "Page " + page.name +
                " | could not get master A frame"
            );

            return false;
        }

        if (isSlugFrame(newFrame)) {

            ignoredSlugFrameCount++;
            return false;
        }

        if (sameObject(newFrame, oldFrame)) {
            return false;
        }


        // -------------------------------------------------
        // Link the existing story to the master frame.
        // -------------------------------------------------

        var sameStory = false;

        try {
            sameStory =
                sameObject(newFrame.parentStory, oldStory);
        }
        catch (ss) {
            sameStory = false;
        }

        if (!sameStory) {

            if (!isEmptyUnlinkedFrame(newFrame)) {

                pushUnique(
                    conflictFrames,
                    "Page " + page.name +
                    " | master A frame already has text/link"
                );

                return false;
            }

            var oldNext = getNextFrame(oldFrame);

            try {

                oldFrame.nextTextFrame = newFrame;

                if (
                    oldNext != null &&
                    !sameObject(oldNext, newFrame)
                ) {
                    newFrame.nextTextFrame = oldNext;
                }

                linkedStoryCount++;

            }
            catch (linkError) {

                pushUnique(
                    conflictFrames,
                    "Page " + page.name +
                    " | could not link story"
                );

                return false;
            }
        }


        // -------------------------------------------------
        // Delete the old frame (only after link success).
        // -------------------------------------------------

        if (deleteFrameSafely(oldFrame)) {

            deletedFrameCount++;

        }
        else {

            pushUnique(
                failedDeleteFrames,
                "Page " + page.name
            );

            return false;
        }


        // -------------------------------------------------
        // Delete leftover old frames of the same story on
        // this page. Frames AFTER the new A frame in the
        // thread are real continuation frames: kept.
        // -------------------------------------------------

        try {

            var downstream = [];
            var dn = getNextFrame(newFrame);
            var guard = 0;

            while (dn != null && guard < 500) {

                downstream.push(dn.id);
                dn = getNextFrame(dn);
                guard++;
            }

            var storyFrames =
                newFrame.parentStory.textContainers;

            var leftovers = [];

            for (var sf = 0; sf < storyFrames.length; sf++) {

                var tf = storyFrames[sf];

                if (
                    sameObject(tf, newFrame) ||
                    !tf.isValid ||
                    tf.parentPage == null ||
                    tf.parentPage.id != page.id ||
                    isSlugFrame(tf) ||
                    idInList(downstream, tf.id)
                ) {
                    continue;
                }

                var tfOverride = null;

                try {
                    tfOverride = tf.overriddenMasterPageItem;
                }
                catch (tm) {
                    tfOverride = null;
                }

                if (tfOverride == null) {
                    leftovers.push(tf);
                }
            }

            for (var lf = 0; lf < leftovers.length; lf++) {

                if (deleteFrameSafely(leftovers[lf])) {
                    deletedFrameCount++;
                }
                else {
                    pushUnique(
                        failedDeleteFrames,
                        "Page " + page.name
                    );
                }
            }

        }
        catch (leftoverError) {
            // Ignore.
        }

        return true;

    }
    catch (pageError) {

        $.writeln(
            "Page " + page.name +
            " error: " + pageError
        );
    }

    return false;
}


// =========================================================
// HELPER:
// BEST (FIRST IN TXT) MAPPING FOUND ON A PAGE, OR null
// Read-only: nothing is changed.
// =========================================================

function scanPage(page) {

    var frames;

    try {
        frames = page.textFrames.everyItem().getElements();
    }
    catch (e) {
        return null;
    }

    var best = null;

    for (var f = 0; f < frames.length; f++) {

        try {

            var fr = frames[f];

            if (fr == null || !fr.isValid || isSlugFrame(fr)) {
                continue;
            }

            var ms = findMappingsInFrame(fr);

            for (var q = 0; q < ms.length; q++) {

                if (best == null || ms[q].index < best.index) {
                    best = ms[q];
                }
            }

        }
        catch (fe) {
            // Ignore this frame.
        }
    }

    return best;
}


function getDownstreamIds(frame) {

    var ids = [];

    try {

        var dn = getNextFrame(frame);
        var guard = 0;

        while (dn != null && guard < 500) {

            ids.push(dn.id);
            dn = getNextFrame(dn);
            guard++;
        }

    }
    catch (e) {
        // Ignore.
    }

    return ids;
}


// =========================================================
// STEP 1: SCAN (NOTHING IS CHANGED YET)
//
// Remember
//  - the master every page has now
//  - which pages contain a mapped paragraph style
//
// ONLY those pages are ever changed. The list is frozen
// here, so text that reflows later can never pull other
// pages into the run.
// =========================================================

mappings = buildMappings();

var snapshot = [];
var targets = [];

for (var sp = 0; sp < doc.pages.length; sp++) {

    try {

        var scanned = doc.pages[sp];

        var curMasterId = null;

        try {
            curMasterId = scanned.appliedMaster.id;
        }
        catch (nm) {
            curMasterId = null;
        }

        if (curMasterId === undefined) {
            curMasterId = null;
        }

        snapshot.push({
            pageId: scanned.id,
            pageName: scanned.name,
            masterId: curMasterId
        });

        var winMap = scanPage(scanned);

        if (winMap != null) {

            targets.push({
                pageId: scanned.id,
                pageName: scanned.name,
                mapping: winMap
            });
        }

    }
    catch (se) {
        // Ignore page.
    }
}

targetCount = targets.length;

if (targets.length == 0) {

    alert(
        "No page contains a paragraph style listed in " +
        "master page.txt.\r\rNothing was changed."
    );

    exit();
}

if (confirmBeforeRun) {

    var listText = "";

    for (var lt = 0; lt < targets.length && lt < 60; lt++) {

        listText +=
            "Page " + targets[lt].pageName +
            "  ->  " + targets[lt].mapping.masterName +
            "\r";
    }

    if (targets.length > 60) {
        listText += "... and " + (targets.length - 60) + " more\r";
    }

    if (!confirm(
        "These " + targets.length +
        " page(s) contain a mapped style and will be changed.\r" +
        "All other pages stay untouched.\r\r" +
        listText + "\rContinue?"
    )) {
        exit();
    }
}


// =========================================================
// STEP 2: PROCESS ONLY THE TARGET PAGES
// =========================================================

var redrawWas =
    app.scriptPreferences.enableRedraw;

app.scriptPreferences.enableRedraw = false;

try {

    for (var tp = 0; tp < targets.length; tp++) {

        var currentPage;

        try {

            currentPage =
                doc.pages.itemByID(targets[tp].pageId);

            if (!currentPage.isValid) {
                continue;
            }

        }
        catch (pe) {
            continue;
        }

        pagesCheckedCount++;

        var pass = 0;

        while (pass < 5) {

            var changed = false;

            try {

                mappings = buildMappings();

                changed =
                    processPage(currentPage, pass == 0);

            }
            catch (loopError) {

                $.writeln("Page loop error: " + loopError);
                changed = false;
            }

            if (!changed) {
                break;
            }

            pass++;
        }
    }


    // Recompose so the final check sees the real layout.

    for (var rs = 0; rs < doc.stories.length; rs++) {

        try {
            doc.stories[rs].recompose();
        }
        catch (rc) {
            // Not every story can recompose.
        }
    }

}
finally {

    app.scriptPreferences.enableRedraw = redrawWas;
}


// =========================================================
// STEP 3: FINAL CHECK
//
// Non-target pages:
//   - master must be exactly what it was before the run
//     (restored if it changed)
//   - reported if a mapped style now appears there
//     (text reflowed) - NOT changed
//
// Target pages:
//   - correct master applied
//   - exactly one master "A" frame, holding the story
//   - duplicate / leftover frames removed
//   - extra frames with a mapped style are reported
// =========================================================

function checkTargetPage(page, label) {

    var issuesBefore = finalIssues.length;

    var w = scanPage(page);

    if (w == null) {

        pushUnique(
            finalIssues,
            "Page " + label +
            " | mapped style no longer on this page (text moved)"
        );

        return;
    }

    if (!sameObject(page.appliedMaster, w.master)) {

        pushUnique(
            finalIssues,
            "Page " + label +
            " | wrong master, expected " + w.masterName
        );
    }

    var masterFrame = findMasterFrameA(w.master, page);

    if (masterFrame == null || !masterFrame.isValid) {

        pushUnique(
            finalIssues,
            "Page " + label +
            " | master " + w.masterName + " has no A frame"
        );

        return;
    }

    var aFrame = findOverrideForMaster(page, masterFrame);

    if (aFrame == null || !aFrame.isValid) {

        pushUnique(
            finalIssues,
            "Page " + label + " | no A frame on page"
        );

        return;
    }

    try {

        if (aFrame.contents == "" &&
            aFrame.previousTextFrame == null) {

            pushUnique(
                finalIssues,
                "Page " + label + " | A frame is empty"
            );
        }

    }
    catch (ce) {
        // Ignore.
    }

    var downstream = getDownstreamIds(aFrame);
    var aStory = null;

    try {
        aStory = aFrame.parentStory;
    }
    catch (se1) {
        aStory = null;
    }

    var frames = page.textFrames.everyItem().getElements();

    for (var i = 0; i < frames.length; i++) {

        var fr = frames[i];

        try {

            if (
                fr == null || !fr.isValid ||
                sameObject(fr, aFrame) ||
                isSlugFrame(fr) ||
                idInList(downstream, fr.id)
            ) {
                continue;
            }

            var ov = null;

            try {
                ov = fr.overriddenMasterPageItem;
            }
            catch (oe) {
                ov = null;
            }

            // Leftover frame of the same story (not a master item).
            if (
                ov == null &&
                aStory != null &&
                sameObject(fr.parentStory, aStory)
            ) {

                if (deleteFrameSafely(fr)) {
                    finalCleanupCount++;
                }
                else {
                    pushUnique(
                        finalIssues,
                        "Page " + label +
                        " | duplicate frame could not be deleted"
                    );
                }

                continue;
            }

            // Empty duplicate override of a master A frame.
            var ovLabel = "";

            try {
                ovLabel = trimText(ov.label);
            }
            catch (le) {
                ovLabel = "";
            }

            if (
                ov != null &&
                ovLabel == "A" &&
                isEmptyUnlinkedFrame(fr)
            ) {

                if (deleteFrameSafely(fr)) {
                    finalCleanupCount++;
                }

                continue;
            }

            // Another frame with a mapped style: report only.
            var extra = findMappingsInFrame(fr);

            if (extra.length > 0) {

                pushUnique(
                    finalIssues,
                    "Page " + label +
                    " | second frame with style " +
                    extra[0].paraStyleName +
                    " (different story, not deleted)"
                );
            }

        }
        catch (fe) {
            // Ignore this frame.
        }
    }

    if (finalIssues.length == issuesBefore) {
        finalOkCount++;
    }
}


try {

    mappings = buildMappings();

    var targetIds = [];

    for (var ti = 0; ti < targets.length; ti++) {
        targetIds.push(targets[ti].pageId);
    }

    for (var si = 0; si < snapshot.length; si++) {

        var snap = snapshot[si];
        var chkPage;

        try {

            chkPage = doc.pages.itemByID(snap.pageId);

            if (!chkPage.isValid) {
                continue;
            }

        }
        catch (ce2) {
            continue;
        }

        if (idInList(targetIds, snap.pageId)) {

            checkTargetPage(chkPage, snap.pageName);
            continue;
        }


        // ---- page that was NOT supposed to change ----

        var nowMasterId = null;

        try {
            nowMasterId = chkPage.appliedMaster.id;
        }
        catch (nm2) {
            nowMasterId = null;
        }

        if (nowMasterId === undefined) {
            nowMasterId = null;
        }

        if (nowMasterId != snap.masterId) {

            try {

                if (snap.masterId == null) {
                    chkPage.appliedMaster = NothingEnum.nothing;
                }
                else {
                    chkPage.appliedMaster =
                        doc.masterSpreads.itemByID(snap.masterId);
                }

                finalRevertedCount++;

            }
            catch (re) {

                pushUnique(
                    finalIssues,
                    "Page " + snap.pageName +
                    " | master changed and could not be restored"
                );
            }
        }

        var moved = scanPage(chkPage);

        if (moved != null) {

            pushUnique(
                finalIssues,
                "Page " + snap.pageName +
                " | style " + moved.paraStyleName +
                " now appears here after reflow (page NOT changed)"
            );
        }
    }

}
catch (finalError) {

    pushUnique(
        finalIssues,
        "Final check error: " + finalError
    );
}


// =========================================================
// 13-DIGIT ISBN PROCESSING
//
// Only existing 13-digit text is styled.
// No text is added.
// =========================================================

if (thirteenDigitStyleFound) {

    try {

        app.findGrepPreferences =
            NothingEnum.nothing;

        app.changeGrepPreferences =
            NothingEnum.nothing;


        app.findGrepPreferences.findWhat =
            "(?<!\\d)\\d{13}(?!\\d)";


        for (var s = 0;
             s < doc.stories.length;
             s++) {

            var story =
                doc.stories[s];


            try {

                var foundNumbers =
                    story.findGrep();


                for (var n = 0;
                     n < foundNumbers.length;
                     n++) {

                    try {

                        // -------------------------------------------------
                        // Only change style if needed.
                        // -------------------------------------------------

                        if (
                            foundNumbers[n]
                            .appliedCharacterStyle !=
                            thirteenDigitStyle
                        ) {

                            foundNumbers[n]
                                .appliedCharacterStyle =
                                thirteenDigitStyle;

                            thirteenDigitCount++;
                        }

                    }
                    catch (isbnStyleError) {

                        $.writeln(
                            "ISBN style error: " +
                            isbnStyleError
                        );
                    }
                }

            }
            catch (storyGrepError) {

                $.writeln(
                    "ISBN processing error: " +
                    storyGrepError
                );
            }
        }

    }
    catch (grepError) {

        $.writeln(
            "GREP setup error: " +
            grepError
        );
    }


    // =====================================================
    // CLEAR GREP
    // =====================================================

    app.findGrepPreferences =
        NothingEnum.nothing;

    app.changeGrepPreferences =
        NothingEnum.nothing;
}


// =========================================================
// RESULT
// =========================================================

var message =
    "Completed.\r\r" +

    "INDD:\r" +
    inddFileName +

    "\r\rISBN:\r" +
    isbnNumber +

    "\r\rTXT:\r" +
    txtPath +

    "\r\rStories linked to master A frame: " +
    linkedStoryCount +

    "\rOld frames deleted: " +
    deletedFrameCount +

    "\rAlready correct / unchanged: " +
    alreadyCorrectCount +

    "\rMaster pages newly applied: " +
    appliedCount +

    "\rSlug frames ignored: " +
    ignoredSlugFrameCount +

    "\r13-digit numbers newly styled: " +
    thirteenDigitCount;


if (!thirteenDigitStyleFound) {

    message +=
        "\r\rISBN character style not found: " +
        thirteenDigitStyleName;
}

if (notFoundMasters.length > 0) {

    message +=
        "\r\rMaster Pages not found:\r" +
        notFoundMasters.join("\r");
}

if (notFoundStyles.length > 0) {

    message +=
        "\r\rParagraph Styles not found:\r" +
        notFoundStyles.join("\r");
}

if (noLabelAFrames.length > 0) {

    message +=
        "\r\rNo master text frame with script label A:\r" +
        noLabelAFrames.join("\r");
}

if (conflictFrames.length > 0) {

    message +=
        "\r\rNot changed (master A frame not empty):\r" +
        conflictFrames.join("\r");
}


if (multiStylePages.length > 0) {

    message +=
        "\r\rPages with 2+ mapped styles (first line in TXT used):\r" +
        multiStylePages.join("\r");
}

if (failedDeleteFrames.length > 0) {

    message +=
        "\r\rOld frame could not be deleted:\r" +
        failedDeleteFrames.join("\r");
}


message +=
    "\r\r--- FINAL CHECK ---" +
    "\rPages changed (had a mapped style): " + targetCount +
    "\rPages verified OK: " + finalOkCount +
    "\rDuplicate frames removed in final check: " + finalCleanupCount +
    "\rOther pages restored to original master: " + finalRevertedCount;

if (finalIssues.length > 0) {

    message +=
        "\r\rPlease check these pages:\r" +
        finalIssues.join("\r");
}
else {

    message += "\r\rNo problems found.";
}

(function () {

// ============================================================
// SETTINGS
// ============================================================

var TOLERANCE = 0.01;
var MAX_ITERATIONS = 100;

// ============================================================
// DOCUMENT / SELECTION
// ============================================================

if (app.documents.length === 0) {
    alert("No InDesign document is open.");
    return;
}

if (
    app.selection.length !== 1 ||
    !(app.selection[0] instanceof TextFrame)
) {
    alert("Select ONE text frame.");
    return;
}

var doc = app.activeDocument;
var selectedFrame = app.selection[0];
var story = selectedFrame.parentStory;

// ============================================================
// GET INDESIGN FILE NAME / 13-DIGIT ISBN
// ============================================================

var indesignFileName = doc.name;

var isbnMatch =
    indesignFileName.match(/\d{13}/);

if (!isbnMatch) {

    alert(
        "13-digit number not found in InDesign file name.\n\n" +
        "File:\n" +
        indesignFileName +
        "\n\nScript stopped."
    );

    return;
}

var isbn13 =
    isbnMatch[0];


// ============================================================
// STYLEMAP ROOT
// ============================================================

var styleMapRoot = new Folder(
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
);

if (!styleMapRoot.exists) {

    alert(
        "STYLEMAP folder not found:\n\n" +
        styleMapRoot.fsName +
        "\n\nScript stopped."
    );

    return;
}


// ============================================================
// ISBN FOLDER
// ============================================================

var isbnFolder = new Folder(
    styleMapRoot.fsName +
    "/" +
    isbn13
);

if (!isbnFolder.exists) {

    alert(
        "Matching STYLEMAP folder not found.\n\n" +
        "13-digit number:\n" +
        isbn13 +
        "\n\nExpected folder:\n" +
        isbnFolder.fsName +
        "\n\nScript stopped."
    );

    return;
}


// ============================================================
// BASELINE RULE FILE
// ============================================================

var inputFile = new File(
    isbnFolder.fsName +
    "/Base_aline.txt"
);

if (!inputFile.exists) {

    alert(
        "Base_aline.txt not found.\n\n" +
        "13-digit number:\n" +
        isbn13 +
        "\n\nExpected file:\n" +
        inputFile.fsName +
        "\n\nScript stopped."
    );

    return;
}
// ============================================================
// READ TXT FILE
// ============================================================

var fileContents = "";

try {

    inputFile.encoding = "UTF-8";

    if (!inputFile.open("r")) {
        alert("Could not open the TXT file.");
        return;
    }

    fileContents = inputFile.read();
    inputFile.close();

} catch (e) {

    try {
        inputFile.close();
    } catch (ignore) {}

    alert(
        "Could not read the TXT file.\n\n" +
        e
    );

    return;
}

fileContents = fileContents.replace(/^\uFEFF/, "");

// ============================================================
// CONVERT VALUE TO POINTS
// ============================================================

function convertToPoints(value) {

    value = String(value)
        .replace(/^\s+|\s+$/g, "")
        .toLowerCase();

    if (
        value === "" ||
        value === "none"
    ) {
        return null;
    }

    if (
        value === "nolimit" ||
        value === "no limit" ||
        value === "unlimited"
    ) {
        return Number.POSITIVE_INFINITY;
    }

    if (/^-?[0-9.]+\s*pt$/.test(value)) {
        return parseFloat(
            value.replace(/pt/g, "")
        );
    }

    if (/^-?[0-9.]+\s*mm$/.test(value)) {
        return parseFloat(
            value.replace(/mm/g, "")
        ) * 2.834645669;
    }

    if (/^-?[0-9.]+\s*in$/.test(value)) {
        return parseFloat(
            value.replace(/in/g, "")
        ) * 72;
    }

    if (/^-?[0-9.]+\s*p$/.test(value)) {
        return parseFloat(
            value.replace(/p/g, "")
        ) * 12;
    }

    var numberValue = parseFloat(value);

    if (!isNaN(numberValue)) {
        return numberValue;
    }

    return undefined;
}

// ============================================================
// PARSE TXT FILE
// ============================================================

var lines =
    fileContents.split(/\r\n|\r|\n/);

var styleSettings = [];
var i;

for (i = 0; i < lines.length; i++) {

    var line =
        lines[i].replace(
            /^\s+|\s+$/g,
            ""
        );

    if (line === "") {
        continue;
    }

    if (
        line.indexOf("#") === 0 ||
        line.indexOf("//") === 0
    ) {
        continue;
    }

    var parts =
        line.split("|");

    if (parts.length !== 3) {

        alert(
            "Invalid TXT line:\n\n" +
            line +
            "\n\nRequired format:\n" +
            "STYLE|ABOVE|BELOW"
        );

        return;
    }

    var styleName =
        parts[0].replace(
            /^\s+|\s+$/g,
            ""
        );

    var above =
        convertToPoints(parts[1]);

    var below =
        convertToPoints(parts[2]);

    if (styleName === "") {

        alert(
            "Empty paragraph style name:\n\n" +
            line
        );

        return;
    }

    if (above === undefined) {

        alert(
            "Invalid Above value:\n\n" +
            parts[1] +
            "\n\nLine:\n" +
            line
        );

        return;
    }

    if (below === undefined) {

        alert(
            "Invalid Below value:\n\n" +
            parts[2] +
            "\n\nLine:\n" +
            line
        );

        return;
    }

    styleSettings.push({
        name: styleName,
        above: above,
        below: below
    });
}

if (styleSettings.length === 0) {

    alert(
        "No valid paragraph settings found."
    );

    return;
}

// ============================================================
// FIND STYLE SETTING
// ============================================================

function getStyleSetting(styleName) {

    var j;

    for (
        j = 0;
        j < styleSettings.length;
        j++
    ) {

        if (
            styleSettings[j].name ===
            styleName
        ) {

            return styleSettings[j];
        }
    }

    return null;
}

// ============================================================
// FOOTNOTE DETECTION
//
// IMPORTANT:
//
// We check the ACTUAL TEXT RANGE belonging to this frame.
//
// We do NOT use story.paragraphs to decide whether the
// current frame has a footnote.
//
// ============================================================

function frameContainsFootnote(frame) {

    var frameStart;
    var frameEnd;
    var frameText;
    var chars;
    var j;

    try {

        /*
         * Get the first and last insertion points/characters
         * physically associated with this frame.
         */

        if (
            frame.characters.length === 0
        ) {
            return false;
        }

        chars =
            frame.characters;

        for (
            j = 0;
            j < chars.length;
            j++
        ) {

            var ch =
                chars[j];

            // ------------------------------------------------
            // FOOTNOTE SYMBOL
            // ------------------------------------------------

            try {

                if (
                    SpecialCharacters &&
                    ch.contents ===
                    SpecialCharacters.FOOTNOTE_SYMBOL
                ) {

                    return true;
                }

            } catch (e1) {}

            // ------------------------------------------------
            // INTERNAL FOOTNOTE CHARACTER
            // ------------------------------------------------

            try {

                if (
                    String(ch.contents) ===
                    "\u0016"
                ) {

                    return true;
                }

            } catch (e2) {}

            // ------------------------------------------------
            // FOOTNOTE OBJECT CHECK
            // ------------------------------------------------

            try {

                if (
                    ch.footnotes &&
                    ch.footnotes.length > 0
                ) {

                    return true;
                }

            } catch (e3) {}
        }

    } catch (e) {

        /*
         * Do NOT treat an error as a footnote.
         *
         * This is important because an inaccessible character
         * must not cause the next frame to be skipped.
         */

        return false;
    }

    return false;
}

// ============================================================
// GET STORY TEXT FRAMES
// ============================================================

function getStoryFrames() {

    var result = [];
    var containers;
    var j;

    try {

        containers =
            story.textContainers;

        for (
            j = 0;
            j < containers.length;
            j++
        ) {

            try {

                if (
                    containers[j] instanceof TextFrame
                ) {

                    result.push(
                        containers[j]
                    );
                }

            } catch (ignoreFrame) {}
        }

    } catch (e) {

        result.push(selectedFrame);
    }

    return result;
}

// ============================================================
// FIND SELECTED FRAME
// ============================================================

function findSelectedFrameIndex(frames) {

    var j;

    for (
        j = 0;
        j < frames.length;
        j++
    ) {

        try {

            if (
                frames[j].id ===
                selectedFrame.id
            ) {

                return j;
            }

        } catch (e) {}
    }

    return 0;
}

// ============================================================
// FRAME BOTTOM
// ============================================================

function getFrameBottom(frame) {

    try {

        var bounds =
            frame.geometricBounds;

        return Number(bounds[2]);

    } catch (e) {

        return null;
    }
}

// ============================================================
// LAST LINE IN CURRENT FRAME
// ============================================================

function getLastLineInFrame(frame) {

    try {

        var frameLines =
            frame.lines;

        if (
            frameLines === null ||
            frameLines.length === 0
        ) {

            return null;
        }

        return frameLines[
            frameLines.length - 1
        ];

    } catch (e) {

        return null;
    }
}

// ============================================================
// LAST BASELINE IN CURRENT FRAME
// ============================================================

function getLastBaselineInFrame(frame) {

    try {

        doc.recompose();

        var lastLine =
            getLastLineInFrame(frame);

        if (lastLine === null) {
            return null;
        }

        return Number(
            lastLine.baseline
        );

    } catch (e) {

        return null;
    }
}

// ============================================================
// PROCESS ONE NORMAL FRAME
// ============================================================

function processNormalFrame(frame) {

    var result = {
        matching: 0,
        initialDifference: 0,
        totalAdded: 0,
        finalDifference: 0,
        completed: false
    };

    // ========================================================
    // GET PARAGRAPHS IN THIS FRAME
    // ========================================================

    var frameParagraphs;

    try {

        frameParagraphs =
            frame.paragraphs;

    } catch (e) {

        return result;
    }

    var matches = [];
    var p;

    for (
        p = 0;
        p < frameParagraphs.length;
        p++
    ) {

        try {

            var paragraph =
                frameParagraphs[p];

            if (
                paragraph.characters.length === 0
            ) {
                continue;
            }

            var styleName =
                paragraph.appliedParagraphStyle.name;

            var setting =
                getStyleSetting(styleName);

            if (
                setting !== null
            ) {

                matches.push({
                    paragraph: paragraph,
                    setting: setting
                });
            }

        } catch (e2) {}
    }

    result.matching =
        matches.length;

    // ========================================================
    // NOTHING TO PROCESS
    // ========================================================

    if (
        matches.length === 0
    ) {

        result.completed = true;

        return result;
    }

    // ========================================================
    // APPLY BELOW
    // ========================================================

    var m;

    for (
        m = 0;
        m < matches.length;
        m++
    ) {

        var item =
            matches[m];

        if (
            item.setting.below !== null
        ) {

            if (
                item.setting.below ===
                Number.POSITIVE_INFINITY
            ) {

                alert(
                    "Invalid Below value 'nolimit' for style:\n\n" +
                    item.setting.name
                );

                return result;
            }

            item.paragraph.spaceAfter =
                item.setting.below;
        }
    }

    doc.recompose();

    // ========================================================
    // FRAME BOTTOM
    // ========================================================

    var frameBottom =
        getFrameBottom(frame);

    if (
        frameBottom === null
    ) {

        return result;
    }

    // ========================================================
    // INITIAL BASELINE
    // ========================================================

    var initialBaseline =
        getLastBaselineInFrame(frame);

    if (
        initialBaseline === null
    ) {

        return result;
    }

    var initialDifference =
        frameBottom -
        initialBaseline;

    result.initialDifference =
        initialDifference;

    // ========================================================
    // ALREADY ALIGNED
    // ========================================================

    if (
        Math.abs(initialDifference) <=
        TOLERANCE
    ) {

        result.finalDifference = 0;
        result.completed = true;

        return result;
    }

    // ========================================================
    // STORE ORIGINAL ABOVE
    // ========================================================

    var originalAbove = [];

    for (
        m = 0;
        m < matches.length;
        m++
    ) {

        var original =
            Number(
                matches[m]
                    .paragraph
                    .spaceBefore
            );

        if (
            isNaN(original)
        ) {

            original = 0;
        }

        originalAbove.push(
            original
        );
    }

    // ========================================================
    // CORRECTION LOOP
    // ========================================================

    var totalAdded = 0;
    var iteration;

    for (
        iteration = 0;
        iteration < MAX_ITERATIONS;
        iteration++
    ) {

        var currentBaseline =
            getLastBaselineInFrame(frame);

        if (
            currentBaseline === null
        ) {

            break;
        }

        var difference =
            frameBottom -
            currentBaseline;

        // Already aligned

        if (
            Math.abs(difference) <=
            TOLERANCE
        ) {

            break;
        }

        // Only move downward

        if (
            difference <= 0
        ) {

            break;
        }

        // ----------------------------------------------------
        // FIND AVAILABLE ABOVE SPACE
        // ----------------------------------------------------

        var available = [];

        for (
            m = 0;
            m < matches.length;
            m++
        ) {

            var match =
                matches[m];

            if (
                match.setting.above ===
                null
            ) {

                continue;
            }

            var currentValue =
                Number(
                    match.paragraph.spaceBefore
                );

            if (
                isNaN(currentValue)
            ) {

                currentValue = 0;
            }

            var alreadyAdded =
                currentValue -
                originalAbove[m];

            var remaining;

            if (
                match.setting.above ===
                Number.POSITIVE_INFINITY
            ) {

                remaining =
                    Number.POSITIVE_INFINITY;

            } else {

                remaining =
                    match.setting.above -
                    alreadyAdded;
            }

            if (
                remaining >
                TOLERANCE
            ) {

                available.push({
                    index: m,
                    remaining: remaining
                });
            }
        }

        if (
            available.length === 0
        ) {

            break;
        }

        // ----------------------------------------------------
        // DISTRIBUTE DIFFERENCE
        // ----------------------------------------------------

        var remainingDifference =
            difference;

        var active =
            available.slice(0);

        var safety = 0;

        while (
            remainingDifference >
            TOLERANCE &&
            active.length > 0 &&
            safety < 100
        ) {

            safety++;

            var share =
                remainingDifference /
                active.length;

            var nextActive = [];

            var a;

            for (
                a = 0;
                a < active.length;
                a++
            ) {

                var entry =
                    active[a];

                var entryItem =
                    matches[
                        entry.index
                    ];

                var paragraph =
                    entryItem.paragraph;

                var currentSpace =
                    Number(
                        paragraph.spaceBefore
                    );

                if (
                    isNaN(currentSpace)
                ) {

                    currentSpace = 0;
                }

                var amount =
                    share;

                if (
                    amount >
                    entry.remaining
                ) {

                    amount =
                        entry.remaining;
                }

                if (
                    amount <=
                    TOLERANCE
                ) {

                    continue;
                }

                paragraph.spaceBefore =
                    currentSpace +
                    amount;

                totalAdded +=
                    amount;

                remainingDifference -=
                    amount;

                if (
                    entry.remaining !==
                    Number.POSITIVE_INFINITY
                ) {

                    entry.remaining -=
                        amount;

                    if (
                        entry.remaining >
                        TOLERANCE
                    ) {

                        nextActive.push(
                            entry
                        );
                    }

                } else {

                    nextActive.push(
                        entry
                    );
                }
            }

            active =
                nextActive;

            doc.recompose();

            var actualBaseline =
                getLastBaselineInFrame(frame);

            if (
                actualBaseline === null
            ) {

                break;
            }

            var actualDifference =
                frameBottom -
                actualBaseline;

            if (
                Math.abs(actualDifference) <=
                TOLERANCE
            ) {

                remainingDifference = 0;
                break;
            }

            if (
                actualDifference <=
                TOLERANCE
            ) {

                remainingDifference = 0;
                break;
            }

            remainingDifference =
                actualDifference;
        }

        // ----------------------------------------------------
        // CHECK WHETHER FRAME MOVED
        // ----------------------------------------------------

        doc.recompose();

        var afterBaseline =
            getLastBaselineInFrame(frame);

        if (
            afterBaseline === null
        ) {

            break;
        }

        var afterDifference =
            frameBottom -
            afterBaseline;

        if (
            Math.abs(afterDifference) <=
            TOLERANCE
        ) {

            break;
        }

        if (
            Math.abs(
                afterBaseline -
                currentBaseline
            ) <=
            TOLERANCE
        ) {

            break;
        }
    }

    // ========================================================
    // FINAL RESULT
    // ========================================================

    doc.recompose();

    var finalBaseline =
        getLastBaselineInFrame(frame);

    if (
        finalBaseline === null
    ) {

        return result;
    }

    var finalDifference =
        frameBottom -
        finalBaseline;

    result.totalAdded =
        totalAdded;

    result.finalDifference =
        finalDifference;

    result.completed =
        true;

    return result;
}

// ============================================================
// GET ALL STORY FRAMES
// ============================================================

var storyFrames =
    getStoryFrames();

if (
    storyFrames.length === 0
) {

    alert(
        "No text frames found in the story."
    );

    return;
}

// ============================================================
// FIND START FRAME
// ============================================================

var startIndex =
    findSelectedFrameIndex(
        storyFrames
    );

// ============================================================
// PROCESS EVERY FRAME
// ============================================================

var report =
    "FRAME-BY-FRAME PROCESS\n\n";

var processed =
    0;

var skipped =
    0;

var completed =
    0;

var frameIndex;

for (
    frameIndex = startIndex;
    frameIndex < storyFrames.length;
    frameIndex++
) {

    var currentFrame =
        storyFrames[frameIndex];

    var number =
        frameIndex + 1;

    processed++;

    // ========================================================
    // CHECK FOOTNOTE FIRST
    // ========================================================

    var hasFootnote =
        frameContainsFootnote(
            currentFrame
        );

    // ========================================================
    // FOOTNOTE = SKIP ONLY THIS FRAME
    // ========================================================

    if (
        hasFootnote
    ) {

        skipped++;

        report +=
            "Frame " +
            number +
            " [ID " +
            currentFrame.id +
            "]\n" +

            "FOOTNOTE: YES\n" +

            "ACTION: SKIPPED\n\n";

        /*
         * VERY IMPORTANT:
         *
         * continue means:
         *
         * current frame is finished
         * next frame will be processed.
         */

        continue;
    }

    // ========================================================
    // NO FOOTNOTE = RUN FORMAT
    // ========================================================

    var result =
        processNormalFrame(
            currentFrame
        );

    if (
        result.completed
    ) {

        completed++;
    }

    report +=
        "Frame " +
        number +
        " [ID " +
        currentFrame.id +
        "]\n" +

        "FOOTNOTE: NO\n" +

        "MATCHING PARAGRAPHS: " +
        result.matching +
        "\n" +

        "INITIAL DIFFERENCE: " +
        result.initialDifference.toFixed(3) +
        " pt\n" +

        "ADDED ABOVE: " +
        result.totalAdded.toFixed(3) +
        " pt\n" +

        "FINAL DIFFERENCE: " +
        result.finalDifference.toFixed(3) +
        " pt\n" +

        "ACTION: COMPLETED\n\n";
}

// ============================================================
// FINAL REPORT
// ============================================================

report =
    "Completed";

// ============================================================
// SHOW REPORT
// ============================================================


})();
