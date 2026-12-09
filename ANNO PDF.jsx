#target "InDesign"

(function () {

function trim(s) { return s.replace(/^\s+|\s+$/g, ""); }

// ---------- PRESETS ----------
var presets = app.pdfExportPresets.everyItem().getElements();
if (presets.length === 0) {
    alert("No PDF export presets found!");
    return;
}
var presetNames = [];
for (var i = 0; i < presets.length; i++) presetNames.push(presets[i].name);

// ---------- UI ----------
var win = new Window("dialog", "Batch PDF Export (ANS / WITHOUT_ANS)");
win.orientation = "column";
win.alignChildren = "fill";
win.spacing = 10;
win.margins = 16;

// 1. Source folder
var pSrc = win.add("panel", undefined, "1. Source folder (InDesign files)");
pSrc.orientation = "row";
pSrc.margins = [12, 16, 12, 12];
var srcText = pSrc.add("edittext", undefined, "");
srcText.preferredSize.width = 400;
var srcBtn = pSrc.add("button", undefined, "Browse...");

// 2. File list
var pFiles = win.add("panel", undefined, "2. Files to export");
pFiles.alignChildren = "fill";
pFiles.margins = [12, 16, 12, 12];
var fileList = pFiles.add("listbox", undefined, [], { multiselect: true });
fileList.preferredSize = [490, 180];
var fileBtns = pFiles.add("group");
fileBtns.alignment = "left";
var selAllBtn = fileBtns.add("button", undefined, "Select All");
var selNoneBtn = fileBtns.add("button", undefined, "Select None");
var countText = fileBtns.add("statictext", undefined, "0 files selected");
countText.preferredSize.width = 150;

// 3. Preset + layer name
var pOpt = win.add("panel", undefined, "3. Export settings");
pOpt.alignChildren = "left";
pOpt.margins = [12, 16, 12, 12];

var g1 = pOpt.add("group");
var l1 = g1.add("statictext", undefined, "PDF preset:");
l1.preferredSize.width = 80;
var presetDropdown = g1.add("dropdownlist", undefined, presetNames);
presetDropdown.preferredSize.width = 300;
presetDropdown.selection = 0;

var g2 = pOpt.add("group");
var l2 = g2.add("statictext", undefined, "Layer name:");
l2.preferredSize.width = 80;
var layerText = g2.add("edittext", undefined, "answer");
layerText.preferredSize.width = 300;

// 4. Output folder
var pOut = win.add("panel", undefined, "4. Output folder (ANS and WITHOUT_ANS subfolders are created here)");
pOut.orientation = "row";
pOut.margins = [12, 16, 12, 12];
var outText = pOut.add("edittext", undefined, "");
outText.preferredSize.width = 400;
var outBtn = pOut.add("button", undefined, "Browse...");

// Buttons
var btnGroup = win.add("group");
btnGroup.alignment = "right";
var okBtn = btnGroup.add("button", undefined, "Export");
var cancelBtn = btnGroup.add("button", undefined, "Cancel", { name: "cancel" });

// ---------- UI LOGIC ----------
var allFiles = [];

function updateCount() {
    var n = fileList.selection ? fileList.selection.length : 0;
    countText.text = n + " of " + allFiles.length + " files selected";
}

function selectAllFiles() {
    var idx = [];
    for (var i = 0; i < fileList.items.length; i++) idx.push(i);
    fileList.selection = idx.length ? idx : null;
    updateCount();
}

function loadFiles(folder) {
    allFiles = folder.getFiles(function (file) {
        return file instanceof File && /\.indd$/i.test(file.name);
    });
    allFiles.sort(function (a, b) {
        return a.name.toLowerCase() < b.name.toLowerCase() ? -1 : 1;
    });
    fileList.removeAll();
    for (var i = 0; i < allFiles.length; i++) fileList.add("item", allFiles[i].name);
    selectAllFiles();
}

srcBtn.onClick = function () {
    var f = Folder.selectDialog("Select folder containing InDesign files");
    if (f) {
        srcText.text = f.fsName;
        loadFiles(f);
        if (trim(outText.text) === "") outText.text = f.fsName;
    }
};

srcText.onChange = function () {
    var f = Folder(trim(srcText.text));
    if (f.exists) loadFiles(f);
};

outBtn.onClick = function () {
    var f = Folder.selectDialog("Select PDF output folder");
    if (f) outText.text = f.fsName;
};

selAllBtn.onClick = selectAllFiles;
selNoneBtn.onClick = function () { fileList.selection = null; updateCount(); };
fileList.onChange = updateCount;

okBtn.onClick = function () {
    if (allFiles.length === 0) { alert("No InDesign files found in the source folder."); return; }
    if (!fileList.selection || fileList.selection.length === 0) { alert("Select at least one file."); return; }
    if (trim(layerText.text) === "") { alert("Enter the layer name."); return; }
    if (trim(outText.text) === "") { alert("Select an output folder."); return; }
    win.close(1);
};

if (win.show() !== 1) return;

// ---------- READ UI VALUES ----------
var selectedPreset = presets[presetDropdown.selection.index];
var layerName = trim(layerText.text).toLowerCase();

var filesToProcess = [];
for (var s = 0; s < fileList.selection.length; s++) {
    filesToProcess.push(allFiles[fileList.selection[s].index]);
}

var outputFolder = Folder(trim(outText.text));
if (!outputFolder.exists) outputFolder.create();

var ansFolder = Folder(outputFolder.fsName + "/ANS");
var withoutAnsFolder = Folder(outputFolder.fsName + "/WITHOUT_ANS");
if (!ansFolder.exists) ansFolder.create();
if (!withoutAnsFolder.exists) withoutAnsFolder.create();

// ---------- PROCESS FILES ----------
var successCount = 0;
var failedCount = 0;
var errorList = [];

var oldInteraction = app.scriptPreferences.userInteractionLevel;
app.scriptPreferences.userInteractionLevel = UserInteractionLevels.NEVER_INTERACT;

for (var f = 0; f < filesToProcess.length; f++) {

    var doc = null;
    var answerLayer = null;
    var originalVisibility = null;

    try {

        doc = app.open(filesToProcess[f]);

        for (var l = 0; l < doc.layers.length; l++) {
            if (trim(doc.layers[l].name).toLowerCase() === layerName) {
                answerLayer = doc.layers[l];
                break;
            }
        }

        if (answerLayer === null) {
            throw new Error('Layer "' + trim(layerText.text) + '" not found.');
        }

        originalVisibility = answerLayer.visible;

        var fileName = filesToProcess[f].name.replace(/\.indd$/i, "");
        var ansPDF = File(ansFolder.fsName + "/" + fileName + ".pdf");
        var withoutAnsPDF = File(withoutAnsFolder.fsName + "/" + fileName + ".pdf");

        // ANS PDF - document as it is
        doc.exportFile(ExportFormat.PDF_TYPE, ansPDF, false, selectedPreset);

        // WITHOUT_ANS PDF - layer off
        answerLayer.visible = false;
        doc.exportFile(ExportFormat.PDF_TYPE, withoutAnsPDF, false, selectedPreset);

        answerLayer.visible = originalVisibility;

        successCount++;

    } catch (e) {

        failedCount++;
        errorList.push(filesToProcess[f].name + "\nError: " + e.message);

    } finally {

        if (doc !== null && answerLayer !== null && originalVisibility !== null) {
            try { answerLayer.visible = originalVisibility; } catch (restoreError) {}
        }

        if (doc !== null) {
            try { doc.close(SaveOptions.NO); } catch (closeError) {}
        }
    }
}

app.scriptPreferences.userInteractionLevel = oldInteraction;

// ---------- FINAL REPORT ----------
var report = "PDF EXPORT COMPLETED!\n\n";
report += "Total Files: " + filesToProcess.length + "\n";
report += "Successfully Exported: " + successCount + "\n";
report += "Failed Files: " + failedCount + "\n\n";
report += "ANS Folder:\n" + ansFolder.fsName + "\n\n";
report += "WITHOUT_ANS Folder:\n" + withoutAnsFolder.fsName;

if (errorList.length > 0) {
    report += "\n\nFAILED FILES:\n\n" + errorList.join("\n\n");
}

alert(report);

})();