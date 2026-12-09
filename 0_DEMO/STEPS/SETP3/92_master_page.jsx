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

alert(message);

// =========================================================
// FINAL FUNCTION:
// SELECT THE FRAME WITH SCRIPT LABEL "A" ON THE FIRST PAGE
// =========================================================

function selectFirstPageFrameA() {

    try {

        if (doc.pages.length == 0) {
            return false;
        }

        var firstPage = doc.pages[0];
        var frames = firstPage.textFrames.everyItem().getElements();
        var target = null;

        for (var i = 0; i < frames.length; i++) {

            var fr = frames[i];

            try {

                if (fr == null || !fr.isValid || isSlugFrame(fr)) {
                    continue;
                }

                // Label on the page frame itself
                var lbl = trimText(fr.label);

                // If not set, check the master item it overrides
                if (lbl != "A") {

                    try {
                        var ov = fr.overriddenMasterPageItem;
                        if (ov != null && ov.isValid) {
                            lbl = trimText(ov.label);
                        }
                    }
                    catch (oe) {
                        // Not a master override.
                    }
                }

                if (lbl == "A") {
                    target = fr;
                    break;
                }

            }
            catch (fe) {
                // Ignore this frame.
            }
        }

        if (target == null) {
            return false;
        }

        // Unlock the layer if needed so the frame can be selected
        try {
            if (target.itemLayer.locked) {
                target.itemLayer.locked = false;
            }
        }
        catch (le) {
            // Ignore.
        }

        // Go to the first page
        try {
            if (app.windows.length > 0) {
                app.activeWindow.activePage = firstPage;
            }
        }
        catch (we) {
            // Ignore.
        }

        // Select the frame
        app.select(target, SelectionOptions.REPLACE_WITH);

        return true;

    }
    catch (e) {

        $.writeln("Select first page A frame error: " + e);
        return false;
    }
}

selectFirstPageFrameA();
