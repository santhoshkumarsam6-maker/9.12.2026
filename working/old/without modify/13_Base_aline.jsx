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

alert(report);

})();
