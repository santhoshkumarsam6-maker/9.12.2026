// ============================================================
// InDesign 3-Page Template Cleaner
// ============================================================
// 1. Select INDD
// 2. Open it
// 3. Keep one page and delete all other pages
// 4. Select Master for Page 1 using popup
// 5. Select Master for Pages 2 and 3 using popup
// 6. Create exactly 3 pages
// 7. Apply masters
// 8. Unlock (override) master text frames with script label "A"
//    on pages 1-3 and link (thread) them 1 -> 2 -> 3
// 9. Remove most custom swatches
// 10. Save as INDT in same folder
// 11. Close document
// ============================================================


// ------------------------------------------------------------
// HELPERS
// ------------------------------------------------------------

// Override (unlock) every master text frame labeled "A"
// onto the given document page. Returns the overridden frames.
function overrideLabelA(page) {

    var found = [];
    var master = page.appliedMaster;

    if (master === null || !master.isValid) return found;

    var items = master.pageItems.everyItem().getElements();

    for (var i = 0; i < items.length; i++) {

        var it = items[i];

        if (it.label !== "A") continue;
        if (it.constructor.name !== "TextFrame") continue;

        // On facing-page masters, only use the item on the same
        // side (left/right) as this page
        try {
            if (it.parentPage !== null &&
                it.parentPage.side !== page.side) continue;
        } catch (sideError) {}

        try {
            var overridden = it.override(page);
            overridden.locked = false;
            found.push(overridden);
        } catch (overrideError) {
            // Could not override this item; skip it
        }
    }

    return found;
}


// Link (thread) text frames in the order given
function linkFrames(frames) {

    for (var i = 0; i < frames.length - 1; i++) {

        try {
            frames[i].nextTextFrame = frames[i + 1];
        } catch (linkError) {
            // Frame may already be linked or invalid
        }
    }
}


// ------------------------------------------------------------
// SELECT INDD FILE
// ------------------------------------------------------------

var file = File.openDialog(
    "Select an InDesign file",
    "*.indd"
);

if (file === null) {
    alert("No file selected.");
    exit();
}


// ------------------------------------------------------------
// OPEN DOCUMENT
// ------------------------------------------------------------

var doc = null;

try {

    doc = app.open(file);


    // --------------------------------------------------------
    // CHECK MASTER PAGES
    // --------------------------------------------------------

    if (doc.masterSpreads.length < 2) {

        alert(
            "The document must contain at least TWO master spreads.\n\n" +
            "Found: " + doc.masterSpreads.length
        );

        doc.close(SaveOptions.NO);
        exit();
    }


    // --------------------------------------------------------
    // GET MASTER NAMES
    // --------------------------------------------------------

    var masterNames = [];

    for (var m = 0; m < doc.masterSpreads.length; m++) {
        masterNames.push(doc.masterSpreads[m].name);
    }


    // ========================================================
    // POPUP 1 - MASTER FOR PAGE 1
    // ========================================================

    var dialog1 = new Window("dialog", "Select Master for Page 1");

    dialog1.orientation = "column";
    dialog1.alignChildren = "fill";

    dialog1.add("statictext", undefined, "Select the master for Page 1:");

    var master1Dropdown = dialog1.add("dropdownlist", undefined, masterNames);
    master1Dropdown.selection = 0;

    var group1 = dialog1.add("group");
    group1.alignment = "right";
    group1.add("button", undefined, "OK", { name: "ok" });
    group1.add("button", undefined, "Cancel", { name: "cancel" });

    if (dialog1.show() !== 1) {
        doc.close(SaveOptions.NO);
        exit();
    }

    var master1Name = master1Dropdown.selection.text;


    // ========================================================
    // POPUP 2 - MASTER FOR PAGES 2 AND 3
    // ========================================================

    var dialog2 = new Window("dialog", "Select Master for Pages 2 and 3");

    dialog2.orientation = "column";
    dialog2.alignChildren = "fill";

    dialog2.add("statictext", undefined, "Select the master for Pages 2 and 3:");

    var master2Dropdown = dialog2.add("dropdownlist", undefined, masterNames);
    master2Dropdown.selection = masterNames.length > 1 ? 1 : 0;

    var group2 = dialog2.add("group");
    group2.alignment = "right";
    group2.add("button", undefined, "OK", { name: "ok" });
    group2.add("button", undefined, "Cancel", { name: "cancel" });

    if (dialog2.show() !== 1) {
        doc.close(SaveOptions.NO);
        exit();
    }

    var master2Name = master2Dropdown.selection.text;


    // ========================================================
    // DELETE ALL PAGES EXCEPT THE FIRST
    // ========================================================

    while (doc.pages.length > 1) {
        doc.pages[doc.pages.length - 1].remove();
    }


    // ========================================================
    // CLEAR EXISTING CONTENT FROM PAGE 1
    // ========================================================

    var page1 = doc.pages[0];

    // Unlock everything first so locked items can be removed
    var existing = page1.pageItems.everyItem().getElements();

    for (var p = existing.length - 1; p >= 0; p--) {
        try {
            existing[p].locked = false;
            existing[p].remove();
        } catch (removeError) {}
    }


    // ========================================================
    // GET SELECTED MASTER SPREADS
    // ========================================================

    var master1 = doc.masterSpreads.itemByName(master1Name);
    var master2 = doc.masterSpreads.itemByName(master2Name);


    // ========================================================
    // APPLY MASTERS AND CREATE PAGES 2 AND 3
    // ========================================================

    page1.appliedMaster = master1;

    var page2 = doc.pages.add();
    page2.appliedMaster = master2;

    var page3 = doc.pages.add();
    page3.appliedMaster = master2;


    // ========================================================
    // UNLOCK "A" TEXT FRAMES AND LINK THEM ACROSS PAGES
    // ========================================================

    var framesA = [];

    framesA = framesA.concat(overrideLabelA(page1));
    framesA = framesA.concat(overrideLabelA(page2));
    framesA = framesA.concat(overrideLabelA(page3));

    linkFrames(framesA);


    // ========================================================
    // REMOVE MOST CUSTOM SWATCHES
    // ========================================================

    var swatches = doc.swatches;

    for (var s = swatches.length - 1; s >= 0; s--) {

        var sw = swatches[s];

        // Keep standard InDesign swatches
        if (
            sw.name === "[None]" ||
            sw.name === "[Paper]" ||
            sw.name === "[Black]" ||
            sw.name === "[Registration]"
        ) {
            continue;
        }

        try {
            sw.remove();
        } catch (swatchError) {
            // Swatch still in use; leave it alone
        }
    }


    // ========================================================
    // CREATE TEMPLATE FILE NAME
    // ========================================================

    var originalName = file.name.replace(/\.indd$/i, "");

    var templateFile = new File(
        file.parent.fsName + "/" + originalName + "_Template.indt"
    );


    // ========================================================
    // SAVE AS TEMPLATE
    // ========================================================

    doc.save(templateFile);


    // ========================================================
    // CLOSE DOCUMENT
    // ========================================================

    doc.close(SaveOptions.NO);


    // ========================================================
    // SUCCESS
    // ========================================================

    alert(
        "Template created successfully!\n\n" +
        "Total Pages: 3\n\n" +
        "Page 1 Master:\n" + master1Name + "\n\n" +
        "Pages 2 & 3 Master:\n" + master2Name + "\n\n" +
        "Linked 'A' text frames: " + framesA.length + "\n\n" +
        "Saved to:\n" + templateFile.fsName
    );

}
catch (e) {

    if (doc !== null) {
        try {
            doc.close(SaveOptions.NO);
        } catch (closeError) {}
    }

    alert("An error occurred:\n\n" + e.message);
}
