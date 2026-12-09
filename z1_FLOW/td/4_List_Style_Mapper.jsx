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

    alert(

        "Paragraph style conversion completed." +

        "\n\nInDesign File:\n" +
        indesignFileName +

        "\n\n13-Digit Number:\n" +
        isbn13 +

        "\n\nRule File:\n" +
        file.fsName +

        "\n\nChanged:" +

        "\nSingle: " +
        singleCount +

        "\nFirst: " +
        firstCount +

        "\nMiddle: " +
        middleCount +

        "\nLast: " +
        lastCount +

        "\n\nTotal Changed: " +
        changedCount +

        "\n\nAlready Correct: " +
        alreadyCorrectCount +

        missingText +

        "\n\nLog File:\n" +
        logFile.fsName

    );

})();
