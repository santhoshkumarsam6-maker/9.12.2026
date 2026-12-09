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
            "Style processing completed.\r\r";


        message +=
            "Log file : ";


        if (reportCreated)
        {
            message +=
                "Created\r";
        }
        else
        {
            message +=
                "Not created - document must be saved\r";
        }


        message +=
            "Paragraph styles applied : " +
            paragraphProcessedCount +
            "\r";


        message +=
            "Character styles applied : " +
            characterProcessedCount +
            "\r";


        message +=
            "Footnotes found : " +
            footnoteCount +
            "\r";


        message +=
            "Failed applications : " +
            failedApplications.length;


        alert(
            message
        );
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
