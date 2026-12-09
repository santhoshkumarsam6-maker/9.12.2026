#target "InDesign"

(function () {

// =========================================================
// FIGURE IMAGE PLACEMENT
//
// Configuration file: ONE section only, e.g.
//
//   [Caption Text]
//   Name=Number Only
//   ParaStyle1=FIG
//   ParaStyle2=FIG Source
//   ParaStyle3=None
//   ObjectStyle=XEP_NumCaption
//   FramePlacement=Bottom
//   ImageAlignment=Centre
//   TextFramePosition=Bottom
//   ImageWidthMode=Margin Width
//   FixedWidthMM=100
//   TextWidthMode=Frame Width
//   FixedWidth=100 pt
//   TextWrapMode=Wrap Around Bounding Box
//   TextWrapOffset=15
//   ImageCaptionGapMM=0
//
// The section header is just a title. The caption label
// (Figure, Table, Box ...) is typed in the dialog.
// Type "Number Only" for captions / image names that are
// only a number (1.2, 3 ...).
// =========================================================

var DEFAULT_FIXED_WIDTH_MM = 100;
var DEFAULT_TEXT_WRAP_OFFSET = 6;
var DEFAULT_IMAGE_CAPTION_GAP_MM = 5;

var STYLEMAP_ROOT =
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP";

var CONFIG_FILE_NAME = "image placement.txt";

// =========================================================
// DOCUMENT CHECK
// =========================================================

if (app.documents.length === 0) {
    alert("Please open an InDesign document.");
    return;
}

var doc = app.activeDocument;

if (!doc.saved) {
    alert("Please save the InDesign document before running the script.");
    return;
}

// =========================================================
// SIMPLE LOG
// =========================================================

var logLines = [];

function pad2(value) {
    return value < 10 ? "0" + value : String(value);
}

function getDateTimeString() {
    var d = new Date();
    return (
        pad2(d.getDate()) + "-" +
        pad2(d.getMonth() + 1) + "-" +
        d.getFullYear() + " " +
        pad2(d.getHours()) + ":" +
        pad2(d.getMinutes())
    );
}

// The log only lists problems: caption mismatches and missing figures.
function logIssue(text) {
    logLines.push(String(text));
}

function getParagraphPageName(paragraph) {
    try {
        var frames = paragraph.parentTextFrames;
        if (frames && frames.length > 0) {
            return frames[0].parentPage.name;
        }
    } catch (e) {}
    return "-";
}

function writeSimpleLog() {
    try {
        var logFile = new File(doc.filePath.fsName + "/Figure_Image_Placement_Log.txt");

        // No issues: remove an old log so it is not mistaken for this run.
        if (logLines.length === 0) {
            if (logFile.exists) { logFile.remove(); }
            return null;
        }

        logFile.encoding = "UTF-8";
        if (logFile.open("w")) {
            logFile.write(logLines.join("\r\n"));
            logFile.close();
            return logFile;
        }
    } catch (e) {
        $.writeln("LOG FILE ERROR: " + e.message);
    }
    return null;
}

function failAndExit(title, message) {
    var logFile = writeSimpleLog();
    alert(
        title + ":\n\n" + message +
        (logFile ? "\n\nLog file:\n" + logFile.fsName : "")
    );
}


// =========================================================
// STRING HELPERS
// =========================================================

function trimString(value) {
    return String(value).replace(/^\s+|\s+$/g, "");
}

function decodeFileName(name) {
    if (!name) {
        return "";
    }
    var result = String(name);
    for (var i = 0; i < 3; i++) {
        try {
            var decoded = decodeURIComponent(result);
            if (decoded === result) {
                break;
            }
            result = decoded;
        } catch (e) {
            break;
        }
    }
    return result.replace(/\u00A0/g, " ");
}

function normalizeNumber(value) {
    if (!value) {
        return null;
    }
    return String(value).replace(/\u00A0/g, " ").replace(/\s+/g, "");
}

function escapeRegExp(s) {
    return String(s).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

// =========================================================
// EXTRACT ISBN FROM INDD FILE NAME
// =========================================================

function extractISBNFromDocumentName(fileName) {
    if (!fileName) {
        return null;
    }
    var matches = decodeFileName(fileName).match(/\d{13}/g);
    if (!matches || matches.length === 0) {
        return null;
    }
    return matches[0];
}

// =========================================================
// FIND CONFIGURATION FILE AUTOMATICALLY
// =========================================================

function findConfigurationFile() {

    var isbn = extractISBNFromDocumentName(doc.name);

    if (!isbn) {
        throw new Error(
            "Could not find a 13-digit ISBN in the InDesign file name.\n\n" +
            "Expected example:\n" +
            "Abbey_9781350606234_FLOW.indd"
        );
    }

    var isbnFolder = new Folder(STYLEMAP_ROOT + "\\" + isbn);

    if (!isbnFolder.exists) {
        throw new Error(
            "STYLEMAP folder not found.\n\n" +
            "ISBN: " + isbn + "\n\n" +
            isbnFolder.fsName
        );
    }

    var configFile = null;
    var files = isbnFolder.getFiles();

    for (var i = 0; i < files.length; i++) {
        if (
            files[i] instanceof File &&
            files[i].name.toLowerCase() === CONFIG_FILE_NAME.toLowerCase()
        ) {
            configFile = files[i];
            break;
        }
    }

    if (!configFile) {
        configFile = new File(isbnFolder.fsName + "\\" + CONFIG_FILE_NAME);
    }

    return { isbn: isbn, folder: isbnFolder, file: configFile };
}

// =========================================================
// READ CONFIGURATION FILE (first section only)
// =========================================================

function readConfigFile(file) {

    if (!file || !file.exists) {
        throw new Error("Configuration text file does not exist.");
    }

    file.encoding = "UTF-8";

    if (!file.open("r")) {
        throw new Error("Could not open configuration file:\n" + file.fsName);
    }

    var content = file.read();
    file.close();

    content = content.replace(/\r\n/g, "\n").replace(/\r/g, "\n");

    var lines = content.split("\n");
    var sections = [];
    var current = null;

    for (var i = 0; i < lines.length; i++) {

        var line = trimString(lines[i]);

        if (!line) { continue; }
        if (line.charAt(0) === "#") { continue; }
        if (line.indexOf("//") === 0) { continue; }

        if (line.charAt(0) === "[" && line.charAt(line.length - 1) === "]") {
            current = { section: trimString(line.substring(1, line.length - 1)) };
            sections.push(current);
            continue;
        }

        if (!current) { continue; }

        var equalsIndex = line.indexOf("=");

        if (equalsIndex < 0) { continue; }

        var key = trimString(line.substring(0, equalsIndex));
        var value = trimString(line.substring(equalsIndex + 1));

        if (key) {
            current[key] = value;
        }
    }

    if (sections.length === 0) {
        throw new Error("No configuration section found.");
    }

    return sections[0];
}

function getConfig(config, key, required) {

    if (
        config &&
        config.hasOwnProperty(key) &&
        trimString(config[key]) !== ""
    ) {
        return trimString(config[key]);
    }

    if (required) {
        throw new Error("Missing required setting:\n" + key);
    }

    return "";
}

// =========================================================
// CONFIGURATION VALIDATION
// =========================================================

function buildConfiguration(raw) {

    var c = {};

    c.section = trimString(raw.section);
    c.name = getConfig(raw, "Name", true);
    c.paraStyle1 = getConfig(raw, "ParaStyle1", true);
    c.paraStyle2 = getConfig(raw, "ParaStyle2", false);
    c.paraStyle3 = getConfig(raw, "ParaStyle3", false);
    c.objectStyle = getConfig(raw, "ObjectStyle", true);
    c.framePlacement = getConfig(raw, "FramePlacement", true);
    c.imageAlignment = getConfig(raw, "ImageAlignment", true);
    c.imageWidthMode = getConfig(raw, "ImageWidthMode", true);
    c.fixedWidthMM = getConfig(raw, "FixedWidthMM", false);
    c.textWrapMode = getConfig(raw, "TextWrapMode", true);
    c.textWrapOffset = getConfig(raw, "TextWrapOffset", false);
    c.imageCaptionGapMM = getConfig(raw, "ImageCaptionGapMM", false);
    c.textFramePosition = getConfig(raw, "TextFramePosition", false);

    if (!c.textFramePosition) {
        c.textFramePosition = "Bottom";
    }

    if (c.textFramePosition !== "Top" && c.textFramePosition !== "Bottom") {
        throw new Error(
            "Invalid TextFramePosition: " + c.textFramePosition +
            "\n\nAllowed values:\nTop\nBottom"
        );
    }

    // Defaults
    if (!c.fixedWidthMM) { c.fixedWidthMM = DEFAULT_FIXED_WIDTH_MM; }
    if (!c.textWrapOffset) { c.textWrapOffset = DEFAULT_TEXT_WRAP_OFFSET; }
    if (!c.imageCaptionGapMM) { c.imageCaptionGapMM = DEFAULT_IMAGE_CAPTION_GAP_MM; }

    // Numeric settings
    c.fixedWidthMM = parseFloat(c.fixedWidthMM);
    c.textWrapOffset = parseFloat(c.textWrapOffset);
    c.imageCaptionGapMM = parseFloat(c.imageCaptionGapMM);

    if (isNaN(c.fixedWidthMM) || c.fixedWidthMM <= 0) {
        throw new Error("Invalid FixedWidthMM.");
    }

    if (isNaN(c.textWrapOffset) || c.textWrapOffset < 0) {
        throw new Error("Invalid TextWrapOffset.");
    }

    if (isNaN(c.imageCaptionGapMM) || c.imageCaptionGapMM < 0) {
        throw new Error("Invalid ImageCaptionGapMM.");
    }

    // Frame placement
    if (
        c.framePlacement !== "Top" &&
        c.framePlacement !== "Bottom" &&
        c.framePlacement !== "Inline"
    ) {
        throw new Error("Invalid FramePlacement: " + c.framePlacement);
    }

    // Image alignment
    if (
        c.imageAlignment !== "Left" &&
        c.imageAlignment !== "Centre" &&
        c.imageAlignment !== "Right"
    ) {
        throw new Error("Invalid ImageAlignment: " + c.imageAlignment);
    }

    // Image width mode
    if (
        c.imageWidthMode !== "Fixed Width" &&
        c.imageWidthMode !== "Margin Width" &&
        c.imageWidthMode !== "Original Size"
    ) {
        throw new Error(
            "Invalid ImageWidthMode: " + c.imageWidthMode +
            "\n\nAllowed values:\nFixed Width\nMargin Width\nOriginal Size"
        );
    }

    // Text width mode
    c.textWidthMode = getConfig(raw, "TextWidthMode", true);
    c.fixedWidth = getConfig(raw, "FixedWidth", false);

    if (
        c.textWidthMode !== "Fixed Width" &&
        c.textWidthMode !== "Margin Width" &&
        c.textWidthMode !== "Frame Width"
    ) {
        throw new Error(
            "Invalid TextWidthMode: " + c.textWidthMode +
            "\n\nAllowed values:\nFixed Width\nMargin Width\nFrame Width"
        );
    }

    if (c.textWidthMode === "Fixed Width") {

        if (!c.fixedWidth) {
            throw new Error(
                "FixedWidth is required when TextWidthMode = Fixed Width.\n\n" +
                "Example:\nFixedWidth = 288 pt"
            );
        }

        var fixedWidthText = String(c.fixedWidth).replace(/\s+/g, "").toLowerCase();

        if (!/pt$/.test(fixedWidthText)) {
            throw new Error(
                "FixedWidth must be specified in pt.\n\nExample:\nFixedWidth = 288 pt"
            );
        }

        var fixedWidthValue = parseFloat(fixedWidthText.replace(/pt$/, ""));

        if (isNaN(fixedWidthValue) || fixedWidthValue <= 0) {
            throw new Error("Invalid FixedWidth: " + c.fixedWidth);
        }

        c.fixedWidthPt = fixedWidthValue;
    }

    // Text wrap mode
    if (
        c.textWrapMode !== "None" &&
        c.textWrapMode !== "Wrap Around Bounding Box" &&
        c.textWrapMode !== "Wrap Around Object Shape" &&
        c.textWrapMode !== "Jump Object" &&
        c.textWrapMode !== "Jump to Next Column"
    ) {
        throw new Error("Invalid TextWrapMode: " + c.textWrapMode);
    }

    return c;
}

// =========================================================
// LOAD CONFIGURATION
// =========================================================

var configurationInfo;
var configFile;
var configuration;

try {
    configurationInfo = findConfigurationFile();
    configFile = configurationInfo.file;
    configuration = buildConfiguration(readConfigFile(configFile));
} catch (configError) {
    failAndExit("CONFIGURATION ERROR", configError.message);
    return;
}

// Object style must exist in the document
try {
    if (!doc.objectStyles.itemByName(configuration.objectStyle).isValid) {
        throw new Error("Object Style not found: " + configuration.objectStyle);
    }
} catch (styleError) {
    failAndExit("CONFIGURATION VALIDATION FAILED", styleError.message);
    return;
}

// =========================================================
// USER INTERFACE
// =========================================================

var dlg = new Window("dialog", "Figure Image Placement");

dlg.orientation = "column";
dlg.alignChildren = "fill";
dlg.spacing = 10;
dlg.margins = 15;

var isbnText = dlg.add("statictext", undefined, "Selected ISBN: " + configurationInfo.isbn);
isbnText.alignment = "Center";

// Image handling mode
var imageHandlingPanel = dlg.add("panel", undefined, "Select Image Handling");
imageHandlingPanel.orientation = "column";
imageHandlingPanel.alignChildren = "left";
imageHandlingPanel.margins = 10;

var missingImageRadio = imageHandlingPanel.add("radiobutton", undefined, "Image Missing");
var fullImageRadio = imageHandlingPanel.add("radiobutton", undefined, "ALL Image");
missingImageRadio.value = true;

// Image folder
dlg.add("statictext", undefined, "Image Folder:");

var imageFolderGroup = dlg.add("group");
imageFolderGroup.orientation = "row";

var imageFolderInput = imageFolderGroup.add("edittext", undefined, "");
imageFolderInput.characters = 42;

var imageFolderBrowse = imageFolderGroup.add("button", undefined, "Browse");

imageFolderBrowse.onClick = function () {
    var folder = Folder.selectDialog("Select the folder containing the images");
    if (folder) {
        imageFolderInput.text = folder.fsName;
    }
};

// Caption text (typed manually)
dlg.add("statictext", undefined, "Caption Text (e.g. Figure, Table, Box):");

var captionTextInput = dlg.add("edittext", undefined, "");
captionTextInput.characters = 42;

// Unnumbered figures
var unnumberedCheckbox = dlg.add("checkbox", undefined, "Also place unnumbered figures (image file name found in caption)");
unnumberedCheckbox.value = false;

// Buttons
var buttons = dlg.add("group");
buttons.alignment = "right";
buttons.add("button", undefined, "OK", { name: "ok" });
buttons.add("button", undefined, "Cancel", { name: "cancel" });

if (dlg.show() !== 1) {
    return;
}

// =========================================================
// READ DIALOG VALUES
// =========================================================

var imageHandlingMode = fullImageRadio.value ? "Full Image" : "Missing Image";

var captionText = trimString(captionTextInput.text);

if (!captionText) {
    failAndExit("CAPTION TEXT ERROR", "Please type the Caption Text (for example: Figure).");
    return;
}

var isNumberOnly = (captionText.toLowerCase() === "number only");

var includeUnnumbered = unnumberedCheckbox.value;

var imageFolderPath = trimString(imageFolderInput.text);

if (!imageFolderPath) {
    failAndExit("IMAGE FOLDER ERROR", "Please select an Image Folder.");
    return;
}

var imageFolder = new Folder(imageFolderPath);

if (!imageFolder.exists) {
    failAndExit("IMAGE FOLDER ERROR", "Selected Image Folder does not exist:\n\n" + imageFolderPath);
    return;
}


// =========================================================
// CAPTION DETECTION (single Caption Text)
// =========================================================

// Accepts 4.2 and also "4. 2" (spaces around the dot); spaces are removed afterwards.
var NUMBER_PATTERN = "(\\d+(?:\\s*\\.\\s*\\d+)*)";

var labelRegex = null;

if (!isNumberOnly) {
    labelRegex = escapeRegExp(captionText).replace(/\s+/g, "\\s+");
}

function detectImageNumber(filename) {

    var base = trimString(decodeFileName(filename).replace(/\.[^.]+$/, ""));
    var m;

    if (isNumberOnly) {
        m = base.match(new RegExp("^" + NUMBER_PATTERN + "$"));
    } else {
        m = base.match(new RegExp("^" + labelRegex + "\\s*\\.?\\s*" + NUMBER_PATTERN + "$", "i"));
    }

    return m ? normalizeNumber(m[1]) : null;
}

function detectParagraphNumber(text) {

    if (!text) {
        return null;
    }

    var value = trimString(
        String(text).replace(/\u00A0/g, " ").replace(/\s+/g, " ")
    );

    var m;

    if (isNumberOnly) {
        m = value.match(new RegExp("^" + NUMBER_PATTERN));
        return m ? normalizeNumber(m[1]) : null;
    }

    m = value.match(new RegExp("^" + labelRegex + "\\s*\\.?\\s*" + NUMBER_PATTERN, "i"));

    if (!m) {
        m = value.match(new RegExp("\\b" + labelRegex + "\\s*\\.?\\s*" + NUMBER_PATTERN + "\\b", "i"));
    }

    return m ? normalizeNumber(m[1]) : null;
}

// =========================================================
// IMAGE FOLDER SCAN
// =========================================================

var imageFiles = imageFolder.getFiles(function (file) {

    if (!(file instanceof File)) {
        return false;
    }

    return /\.(jpg|jpeg|png|tif|tiff|psd|eps|ai|pdf)$/i.test(file.name);
});

if (imageFiles.length === 0) {
    failAndExit("IMAGE FOLDER ERROR", "No supported image files found.");
    return;
}

// =========================================================
// BUILD IMAGE MAP
// =========================================================

var imageMap = {};
var duplicateImages = [];
var imageNameList = [];

for (var f = 0; f < imageFiles.length; f++) {

    var imageFile = imageFiles[f];

    imageNameList.push({
        name: trimString(decodeFileName(imageFile.name).replace(/\.[^.]+$/, "")).toLowerCase(),
        file: imageFile
    });

    var imageNumber = detectImageNumber(imageFile.name);

    if (!imageNumber) { continue; }

    if (imageMap[imageNumber]) {
        duplicateImages.push({
            number: imageNumber,
            existing: imageMap[imageNumber].name,
            duplicate: imageFile.name
        });
    } else {
        imageMap[imageNumber] = imageFile;
    }
}

// =========================================================
// UNNUMBERED FIGURES
//
// The caption text must contain the image file name
// (without extension), e.g. caption "... C004f002" and
// image "C004f002.jpg". The longest matching name wins.
// =========================================================

function findImageInText(text) {

    var haystack = String(text).replace(/\u00A0/g, " ").toLowerCase();
    var best = null;

    for (var i = 0; i < imageNameList.length; i++) {

        var name = imageNameList[i].name;

        if (name.length < 3) { continue; }

        var start = haystack.indexOf(name);

        while (start >= 0) {

            var before = start > 0 ? haystack.charAt(start - 1) : " ";
            var after = start + name.length < haystack.length
                ? haystack.charAt(start + name.length)
                : " ";

            if (!/[a-z0-9]/.test(before) && !/[a-z0-9]/.test(after)) {

                if (!best || name.length > best.name.length) {
                    best = imageNameList[i];
                }
                break;
            }

            start = haystack.indexOf(name, start + 1);
        }
    }

    return best ? best.file : null;
}

// =========================================================
// COLLECT OPTIONAL PARAGRAPHS
// =========================================================

function collectOptionalParagraphs(figurePara) {

    var optionalParagraphs = [];

    if (!figurePara || !figurePara.isValid) {
        return optionalParagraphs;
    }

    var sourceStory = figurePara.parentStory;

    if (!sourceStory || !sourceStory.isValid) {
        return optionalParagraphs;
    }

    var figureIndex = -1;

    try {

        var storyParas = sourceStory.paragraphs;

        for (var i = 0; i < storyParas.length; i++) {
            if (storyParas[i] === figurePara) {
                figureIndex = i;
                break;
            }
        }

    } catch (e) {
        return optionalParagraphs;
    }

    if (figureIndex < 0) {
        return optionalParagraphs;
    }

    for (var p = figureIndex + 1; p < sourceStory.paragraphs.length; p++) {

        var nextPara;

        try {
            nextPara = sourceStory.paragraphs[p];
        } catch (e2) {
            break;
        }

        if (!nextPara || !nextPara.isValid) {
            break;
        }

        var nextStyle = "";

        try {
            nextStyle = nextPara.appliedParagraphStyle.name;
        } catch (styleError) {
            break;
        }

        if (
            configuration.paraStyle2 &&
            configuration.paraStyle2 !== "None" &&
            nextStyle === configuration.paraStyle2
        ) {
            optionalParagraphs.push(nextPara);
            continue;
        }

        if (
            configuration.paraStyle3 &&
            configuration.paraStyle3 !== "None" &&
            nextStyle === configuration.paraStyle3
        ) {
            optionalParagraphs.push(nextPara);
            continue;
        }

        break;
    }

    return optionalParagraphs;
}

// =========================================================
// BUILD FIGURE UNITS
// =========================================================

var allParas = doc.stories.everyItem().paragraphs.everyItem().getElements();

var figureUnits = [];

for (var p = 0; p < allParas.length; p++) {

    var paragraph = allParas[p];
    var paragraphStyle;

    try {
        paragraphStyle = paragraph.appliedParagraphStyle.name;
    } catch (e) {
        continue;
    }

    if (paragraphStyle !== configuration.paraStyle1) { continue; }

    var paragraphText = "";

    try {
        paragraphText = paragraph.contents;
    } catch (e2) {
        paragraphText = "";
    }

    var figureNumber = detectParagraphNumber(paragraphText);
    var unitImageFile = null;
    var unitLabel;

    if (figureNumber) {

        unitImageFile = imageMap[figureNumber] || null;
        unitLabel = captionText + " " + figureNumber;

    } else if (includeUnnumbered) {

        var plainText = trimString(String(paragraphText).replace(/\s+/g, " "));

        if (!plainText) { continue; }

        unitImageFile = findImageInText(plainText);
        unitLabel = "Unnumbered: " + plainText.substring(0, 40);

    } else {

        var mismatchText = trimString(String(paragraphText).replace(/\s+/g, " "));

        if (mismatchText) {
            logIssue(
                "CAPTION MISMATCH | page " + getParagraphPageName(paragraph) +
                " | " + mismatchText.substring(0, 60)
            );
        }

        continue;
    }

    var sortPage = 0;
    var sortY = 0;
    var sortX = 0;

    try {
        sortPage = paragraph.parentTextFrames[0].parentPage.documentOffset;
        sortY = paragraph.insertionPoints[0].baseline;
        sortX = paragraph.insertionPoints[0].horizontalOffset;
    } catch (sortError) {}

    figureUnits.push({
        order: figureUnits.length,
        sortPage: sortPage,
        sortY: sortY,
        sortX: sortX,
        figureParagraph: paragraph,
        figureNumber: figureNumber,
        label: unitLabel,
        image: unitImageFile,
        optionalParagraphs: collectOptionalParagraphs(paragraph)
    });
}

// Reading order: page, then top to bottom, then left to right
figureUnits.sort(function (a, b) {
    if (a.sortPage !== b.sortPage) { return a.sortPage - b.sortPage; }
    if (Math.abs(a.sortY - b.sortY) > 0.5) { return a.sortY - b.sortY; }
    if (Math.abs(a.sortX - b.sortX) > 0.5) { return a.sortX - b.sortX; }
    return a.order - b.order;
});

// =========================================================
// VALIDATE FIGURE / IMAGE MATCHES
// =========================================================

var validationErrors = [];
var missingImages = [];

if (figureUnits.length === 0) {
    validationErrors.push(
        "No paragraphs in style [" + configuration.paraStyle1 +
        "] matched Caption Text \"" + captionText + "\"."
    );
}

for (var v = 0; v < figureUnits.length; v++) {

    var validationUnit = figureUnits[v];

    if (!validationUnit.image || !validationUnit.image.exists) {

        missingImages.push(validationUnit);

        var missCaption = "";

        try {
            missCaption = trimString(
                String(validationUnit.figureParagraph.contents).replace(/\s+/g, " ")
            ).substring(0, 50);
        } catch (missTextError) {}

        var missDetail;

        if (validationUnit.figureNumber) {
            missDetail =
                validationUnit.label + " | file: " +
                (isNumberOnly ? "" : captionText + " ") + validationUnit.figureNumber + ".*";
        } else {
            missDetail = "Unnumbered | file name not found in caption";
        }

        logIssue(
            "FIGURE MISSING | page " + getParagraphPageName(validationUnit.figureParagraph) +
            " | " + missDetail + " | " + missCaption
        );

        if (imageHandlingMode === "Full Image") {
            validationErrors.push(
                "Missing image match:\n" + validationUnit.label
            );
        }
    }
}

for (var d = 0; d < duplicateImages.length; d++) {

    var duplicate = duplicateImages[d];

    validationErrors.push(
        "Duplicate image match:\n" +
        "Number: " + duplicate.number + "\n" +
        "Existing: " + duplicate.existing + "\n" +
        "Duplicate: " + duplicate.duplicate
    );

}

if (validationErrors.length > 0) {

    var validationLog = writeSimpleLog();

    alert(
        "VALIDATION FAILED.\n\n" +
        "The InDesign document was NOT modified.\n\n" +
        validationErrors.join("\n\n") +
        (validationLog ? "\n\nLog file:\n" + validationLog.fsName : "")
    );
    return;
}

// Missing Image mode: skip units without an image
if (imageHandlingMode === "Missing Image") {

    var validFigureUnits = [];

    for (var mi = 0; mi < figureUnits.length; mi++) {

        if (figureUnits[mi].image && figureUnits[mi].image.exists) {
            validFigureUnits.push(figureUnits[mi]);
        } else {
        }
    }

    figureUnits = validFigureUnits;
}

if (figureUnits.length === 0) {
    failAndExit("NOTHING TO PLACE", "No valid figure/image units are available for placement.");
    return;
}

// =========================================================
// CONFIRMATION
// =========================================================

var confirmation =
    "CONFIGURATION AND IMAGE MATCHING COMPLETE\n\n" +
    "ISBN: " + configurationInfo.isbn + "\n" +
    "Configuration: " + configFile.name + "\n" +
    "Image Handling: " + imageHandlingMode + "\n" +
    "Caption Text: " + captionText + "\n" +
    "Figure Units to Place: " + figureUnits.length + "\n" +
    "Missing Images: " + missingImages.length + "\n\n" +
    (missingImages.length > 0 ? "Missing images will be skipped.\n\n" : "") +
    "Continue with placement?";

if (!confirm(confirmation)) {
    return;
}

// =========================================================
// UNIT CONVERSION
// =========================================================

function mmToPoints(mm) {
    return UnitValue(mm, "mm").as("pt");
}

// =========================================================
// MARGIN AREA
// =========================================================

function getMarginArea(page) {

    var bounds = page.bounds;
    var margins = page.marginPreferences;
    var isLeftPage = (page.side === PageSideOptions.LEFT_HAND);

    var top = bounds[0] + margins.top;
    var bottom = bounds[2] - margins.bottom;
    var left;
    var right;

    if (isLeftPage) {
        left = bounds[1] + margins.right;
        right = bounds[3] - margins.left;
    } else {
        left = bounds[1] + margins.left;
        right = bounds[3] - margins.right;
    }

    return { top: top, left: left, bottom: bottom, right: right };
}

// =========================================================
// NEXT PAGE
// =========================================================

function getNextPage(page) {

    var index = page.documentOffset;

    if (index + 1 < doc.pages.length) {
        return doc.pages[index + 1];
    }

    return doc.pages.add(LocationOptions.AFTER, page);
}

// =========================================================
// MOVE GROUP TO PAGE
// =========================================================

function moveGroupToPage(group, targetPage) {

    try {

        group.move(LocationOptions.AT_END, targetPage);

    } catch (e) {

        var oldPage = group.parentPage;

        if (oldPage && oldPage.isValid) {

            var oldBounds = oldPage.bounds;
            var newBounds = targetPage.bounds;

            group.move(
                undefined,
                [
                    newBounds[1] - oldBounds[1],
                    newBounds[0] - oldBounds[0]
                ]
            );
        }
    }
}

// =========================================================
// FIND IMAGE FRAME
// =========================================================

function getImageFrameFromGroup(group) {

    if (!group || !group.isValid) {
        return null;
    }

    try {

        for (var i = 0; i < group.pageItems.length; i++) {

            var item = group.pageItems[i];

            if (item && item.isValid && item.constructor.name === "Rectangle") {
                return item;
            }
        }

    } catch (e) {}

    return null;
}

// =========================================================
// ALIGN IMAGE FRAME
// =========================================================

// Aligns any item (image frame or whole group) to the page margins.
function alignToMargin(item, page) {

    var area = getMarginArea(page);
    var bounds = item.geometricBounds;
    var width = bounds[3] - bounds[1];
    var available = area.right - area.left;
    var left;

    if (width >= available) {
        left = area.left;
    } else if (configuration.imageAlignment === "Centre") {
        left = area.left + (available - width) / 2;
    } else if (configuration.imageAlignment === "Left") {
        left = area.left;
    } else {
        left = area.right - width;
    }

    var dx = left - bounds[1];

    if (Math.abs(dx) > 0.001) {
        item.move(undefined, [dx, 0]);
    }
}

// =========================================================
// APPLY / VERIFY TEXT WRAP
// =========================================================

function getWrapMode() {

    var mode = configuration.textWrapMode;

    if (mode === "None") { return TextWrapModes.NONE; }
    if (mode === "Wrap Around Bounding Box") { return TextWrapModes.BOUNDING_BOX_TEXT_WRAP; }
    if (mode === "Wrap Around Object Shape") { return TextWrapModes.CONTOUR; }
    if (mode === "Jump Object") { return TextWrapModes.JUMP_OBJECT; }
    if (mode === "Jump to Next Column") { return TextWrapModes.JUMP_TO_NEXT_COLUMN; }

    throw new Error("Unsupported TextWrapMode: " + mode);
}

function applyGroupTextWrap(group) {

    var prefs = group.textWrapPreferences;

    prefs.textWrapMode = getWrapMode();

    if (configuration.textWrapMode === "None") {
        return;
    }

    var offset = configuration.textWrapOffset;

    prefs.textWrapOffset = [offset, offset, offset, offset];
}

function verifyGroupTextWrap(group) {

    try {

        var prefs = group.textWrapPreferences;

        if (prefs.textWrapMode !== getWrapMode()) {
            return false;
        }

        if (configuration.textWrapMode === "None") {
            return true;
        }

        var offsets = prefs.textWrapOffset;
        var wanted = configuration.textWrapOffset;

        if (!offsets || offsets.length < 4) {
            return false;
        }

        return (
            Math.abs(offsets[0] - wanted) < 0.01 &&
            Math.abs(offsets[1] - wanted) < 0.01 &&
            Math.abs(offsets[2] - wanted) < 0.01 &&
            Math.abs(offsets[3] - wanted) < 0.01
        );

    } catch (e) {
        return false;
    }
}

// =========================================================
// CUT FIGURE UNIT TEXT
// =========================================================

function cutFigureUnitText(figurePara, optionalParas, newFrame) {

    if (!figurePara || !figurePara.isValid) {
        throw new Error("Figure paragraph is invalid.");
    }

    if (!newFrame || !newFrame.isValid) {
        throw new Error("Destination text frame is invalid.");
    }

    var sourceStory = figurePara.parentStory;

    if (!sourceStory || !sourceStory.isValid) {
        throw new Error("Source story is invalid.");
    }

    var endPara = figurePara;

    if (optionalParas && optionalParas.length > 0) {
        endPara = optionalParas[optionalParas.length - 1];
    }

    if (!endPara || !endPara.isValid) {
        throw new Error("Final figure paragraph is invalid.");
    }

    var startCharacter;

    try {
        startCharacter = figurePara.characters[0];
    } catch (e) {
        throw new Error("Could not find first character of figure paragraph.");
    }

    if (!startCharacter || !startCharacter.isValid) {
        throw new Error("First character of figure paragraph is invalid.");
    }

    var endCharacter;

    try {
        endCharacter = endPara.characters[endPara.characters.length - 1];
    } catch (e2) {
        throw new Error("Could not find final character of figure paragraph.");
    }

    if (!endCharacter || !endCharacter.isValid) {
        throw new Error("Final paragraph character is invalid.");
    }

    var startIndex = startCharacter.index;
    var endIndex = endCharacter.index;

    if (endIndex < startIndex) {
        throw new Error("Invalid figure text range.");
    }

    var textRange;

    try {
        textRange = sourceStory.characters.itemByRange(startIndex, endIndex);
    } catch (rangeError) {
        throw new Error("Could not create character range: " + rangeError.message);
    }

    if (!textRange || !textRange.isValid) {
        throw new Error("Figure character range is invalid.");
    }

    app.select(textRange);
    app.cut();

    newFrame.insertionPoints[0].select();
    app.paste();
}

// =========================================================
// LAYOUT
//
// Groups are first created in reverse order (so cutting text
// does not shift paragraph positions). They are then laid out
// in DOCUMENT ORDER, page by page:
//   - never two groups on top of each other
//   - a group that does not fit moves to the next page
//   - Bottom: stacked up from the bottom margin
//   - Top: stacked down from the top margin
// =========================================================

var placedGroups = [];

function placeGroupAt(group, page, top) {

    var parent = group.parentPage;

    if (!parent || !parent.isValid || parent.documentOffset !== page.documentOffset) {
        moveGroupToPage(group, page);
    }

    var bounds = group.geometricBounds;

    group.move(undefined, [0, top - bounds[0]]);

    // Align the whole group (image + caption) to the margin
    alignToMargin(group, page);
}

function layoutGroups(items) {

    var pageUse = {};
    var pageIndexes = [];
    var lastIndex = 0;
    var i;
    var rec;

    // Assign every group to a page, in document order
    for (i = 0; i < items.length; i++) {

        var b = items[i].group.geometricBounds;
        var height = b[2] - b[0];
        var idx = Math.max(items[i].pageIndex, lastIndex);

        while (true) {

            while (idx >= doc.pages.length) {
                doc.pages.add(LocationOptions.AFTER, doc.pages[doc.pages.length - 1]);
            }

            var area = getMarginArea(doc.pages[idx]);

            rec = pageUse[idx];

            if (!rec) {
                rec = { items: [], used: 0 };
                pageUse[idx] = rec;
                pageIndexes.push(idx);
            }

            // An empty page always accepts the group (even if taller than the page)
            if (rec.items.length === 0 || rec.used + height <= (area.bottom - area.top) + 0.01) {
                break;
            }

            idx++;
        }

        rec.items.push({ group: items[i].group, height: height });
        rec.used += height;
        lastIndex = idx;
    }

    pageIndexes.sort(function (a, b) { return a - b; });

    // Position the groups on each page
    for (var pi = 0; pi < pageIndexes.length; pi++) {

        var page = doc.pages[pageIndexes[pi]];
        var pageArea = getMarginArea(page);
        var list = pageUse[pageIndexes[pi]].items;
        var cursor;
        var k;

        if (configuration.framePlacement === "Bottom") {

            cursor = pageArea.bottom;

            for (k = list.length - 1; k >= 0; k--) {
                placeGroupAt(list[k].group, page, cursor - list[k].height);
                cursor -= list[k].height;
            }

        } else {

            cursor = pageArea.top;

            for (k = 0; k < list.length; k++) {
                placeGroupAt(list[k].group, page, cursor);
                cursor += list[k].height;
            }
        }
    }
}

// =========================================================
// PROCESS FIGURES
// =========================================================

var moved = 0;
var failed = 0;

var objectStyle = doc.objectStyles.itemByName(configuration.objectStyle);

for (var j = figureUnits.length - 1; j >= 0; j--) {

    var unit = figureUnits[j];
    var figureLogNumber = unit.label;
    var imageLogName = unit.image ? unit.image.name : "-";
    var logPage = "-";

    var newFrame = null;
    var imageFrame = null;
    var group = null;

    try {

        var para = unit.figureParagraph;
        var unitImage = unit.image;

        if (!para || !para.isValid) {
            throw new Error("Figure paragraph is invalid.");
        }

        if (!unitImage || !unitImage.exists) {
            throw new Error("Image could not be placed.");
        }

        // Source text frame
        var sourceFrame = null;

        if (para.parentTextFrames && para.parentTextFrames.length > 0) {
            sourceFrame = para.parentTextFrames[0];
        }

        if (!sourceFrame || !sourceFrame.isValid) {
            throw new Error("Source text frame not found.");
        }

        var page = sourceFrame.parentPage;

        if (!page || !page.isValid) {
            throw new Error("Source page not found.");
        }

        var sourceBounds = sourceFrame.geometricBounds.slice(0);
        var area = getMarginArea(page);

        // Caption/text frame
        newFrame = page.textFrames.add();

        newFrame.geometricBounds = [
            sourceBounds[0],
            sourceBounds[1],
            sourceBounds[0] + 100,
            sourceBounds[1] + 100
        ];

        newFrame.appliedObjectStyle = objectStyle;

        cutFigureUnitText(para, unit.optionalParagraphs, newFrame);

        newFrame.appliedObjectStyle = objectStyle;

        // Remove trailing paragraph returns (they leave an empty line in the frame)
        try {

            var story = newFrame.parentStory;

            while (story.characters.length > 0) {

                var lastChar = story.characters.lastItem();
                var lastCode = lastChar.contents;

                if (lastCode === "\r" || lastCode === "\n" || lastCode === "\u2029") {
                    lastChar.remove();
                } else {
                    break;
                }
            }

        } catch (cleanupError) {}

        // Image frame
        imageFrame = page.rectangles.add();

        imageFrame.geometricBounds = [
            sourceBounds[0],
            area.left,
            sourceBounds[0] + 100,
            area.left + 100
        ];

        var placed = imageFrame.place(unitImage);

        if (!placed || placed.length === 0) {
            try { imageFrame.remove(); } catch (removeError) {}
            throw new Error("Image could not be placed.");
        }

        var graphic = imageFrame.allGraphics[0];

        if (!graphic || !graphic.isValid) {
            try { imageFrame.remove(); } catch (removeGraphicError) {}
            throw new Error("Placed graphic is invalid.");
        }

        // Original image dimensions
        var graphicBounds = graphic.geometricBounds;
        var graphicWidth = graphicBounds[3] - graphicBounds[1];
        var graphicHeight = graphicBounds[2] - graphicBounds[0];

        if (graphicWidth <= 0 || graphicHeight <= 0) {
            throw new Error("Invalid image dimensions.");
        }

        // Image size
        var imageWidth;
        var imageHeight;

        if (configuration.imageWidthMode === "Margin Width") {

            imageWidth = area.right - area.left;
            imageHeight = imageWidth * (graphicHeight / graphicWidth);

        } else if (configuration.imageWidthMode === "Original Size") {

            imageWidth = graphicWidth;
            imageHeight = graphicHeight;

        } else {

            imageWidth = mmToPoints(configuration.fixedWidthMM);
            imageHeight = imageWidth * (graphicHeight / graphicWidth);
        }

        imageFrame.geometricBounds = [
            sourceBounds[0],
            area.left,
            sourceBounds[0] + imageHeight,
            area.left + imageWidth
        ];

        try {
            imageFrame.fit(FitOptions.FILL_PROPORTIONALLY);
        } catch (fitImageError) {}

        var actualImageBounds = imageFrame.geometricBounds;
        var actualImageWidth = actualImageBounds[3] - actualImageBounds[1];

        // Text frame width
        var textFrameWidth;

        if (configuration.textWidthMode === "Fixed Width") {
            textFrameWidth = configuration.fixedWidthPt;
        } else if (configuration.textWidthMode === "Margin Width") {
            textFrameWidth = area.right - area.left;
        } else {
            textFrameWidth = actualImageWidth;
        }

        if (textFrameWidth <= 0) {
            throw new Error("Invalid calculated text frame width.");
        }

        var initialTextBounds = newFrame.geometricBounds;

        newFrame.geometricBounds = [
            initialTextBounds[0],
            initialTextBounds[1],
            initialTextBounds[2],
            initialTextBounds[1] + textFrameWidth
        ];

        // Fit text frame height to its content (no extra space)
        try { newFrame.parentStory.recompose(); } catch (recomposeError) {}

        try {
            newFrame.textFramePreferences.autoSizingReferencePoint = AutoSizingReferenceEnum.TOP_LEFT_POINT;
            newFrame.textFramePreferences.autoSizingType = AutoSizingTypeEnum.HEIGHT_ONLY;
        } catch (autoSizeError) {}

        try { newFrame.fit(FitOptions.FRAME_TO_CONTENT); } catch (fitTextError) {}

        // Verify / restore text frame width
        var finalTextBounds = newFrame.geometricBounds;
        var finalTextWidth = finalTextBounds[3] - finalTextBounds[1];

        if (Math.abs(finalTextWidth - textFrameWidth) > 0.01) {

            newFrame.geometricBounds = [
                finalTextBounds[0],
                finalTextBounds[1],
                finalTextBounds[2],
                finalTextBounds[1] + textFrameWidth
            ];
        }

        // Image alignment
        alignToMargin(imageFrame, page);

        // Caption frame uses the same alignment as the image
        var imgBounds = imageFrame.geometricBounds;
        var txtBounds = newFrame.geometricBounds;
        var txtDx;

        if (configuration.imageAlignment === "Centre") {
            txtDx = ((imgBounds[1] + imgBounds[3]) / 2) - ((txtBounds[1] + txtBounds[3]) / 2);
        } else if (configuration.imageAlignment === "Left") {
            txtDx = imgBounds[1] - txtBounds[1];
        } else {
            txtDx = imgBounds[3] - txtBounds[3];
        }

        if (Math.abs(txtDx) > 0.001) {
            newFrame.move(undefined, [txtDx, 0]);
        }

        // Caption gap + text position
        var captionGap = mmToPoints(configuration.imageCaptionGapMM);

        actualImageBounds = imageFrame.geometricBounds;

        var textBounds = newFrame.geometricBounds;

        if (configuration.textFramePosition === "Top") {

            newFrame.move(undefined, [0, (actualImageBounds[0] - captionGap) - textBounds[2]]);

        } else {

            newFrame.move(undefined, [0, (actualImageBounds[2] + captionGap) - textBounds[0]]);
        }

        // Group image + caption
        group = page.groups.add([imageFrame, newFrame]);

        try {
            group.appliedObjectStyle = objectStyle;
        } catch (groupStyleError) {}

        // Text wrap
        applyGroupTextWrap(group);

        if (!verifyGroupTextWrap(group)) {
            throw new Error("Text wrap verification failed.");
        }

        // Layout happens after all groups are created
        placedGroups.unshift({ group: group, pageIndex: page.documentOffset });

        moved++;

    } catch (figureError) {

        failed++;


        // Cleanup partially created objects
        try {
            if (group && group.isValid) {
                group.remove();
            } else if (newFrame && newFrame.isValid) {
                newFrame.remove();
            }
        } catch (cleanupFrameError) {}

        try {
            if (imageFrame && imageFrame.isValid) {
                imageFrame.remove();
            }
        } catch (cleanupImageError) {}
    }
}

// =========================================================
// WRITE LOG + FINAL MESSAGE
// =========================================================


try {
    layoutGroups(placedGroups);
} catch (layoutError) {
    alert("LAYOUT ERROR:\n\n" + layoutError.message);
}

var finalLogFile = writeSimpleLog();

var finalMessage =
    "FIGURE IMAGE PLACEMENT COMPLETE\n\n" +
    "Image Handling: " + imageHandlingMode + "\n" +
    "Caption Text: " + captionText + "\n" +
    "Successfully placed: " + moved + "\n" +
    "Failed: " + failed + "\n" +
    "Missing Images: " + missingImages.length;

if (finalLogFile) {
    finalMessage += "\n\nLog file:\n" + finalLogFile.fsName;
}

alert(finalMessage);

})();
