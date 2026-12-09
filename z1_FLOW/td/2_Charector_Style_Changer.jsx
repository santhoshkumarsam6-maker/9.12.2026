#target "InDesign"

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
            "Character Style Mapping completed.\r\r";


        message +=
            "Document : " +
            documentName +
            "\r";


        message +=
            "Application Number : " +
            applicationNumber +
            "\r\r";


        message +=
            "C_ Mappings Read : " +
            mappings.length +
            "\r";


        message +=
            "C_ Tag Pairs Found : " +
            pairs.length +
            "\r";


        message +=
            "Character Styles Applied : " +
            appliedCount +
            "\r";


        message +=
            "C_ Tags Deleted : " +
            deletedCount +
            "\r";


        message +=
            "Skipped C_ Tags : " +
            skippedCount +
            "\r";


        message +=
            "Missing Mappings : " +
            missingMappingCount +
            "\r";


        message +=
            "Missing Character Styles : " +
            missingStyleCount +
            "\r";


        message +=
            "Empty C_ Content : " +
            emptyContentCount +
            "\r";


        message +=
            "Failed Applications : " +
            failedApplications.length +
            "\r\r";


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


        alert(message);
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