if (app.documents.length > 0) {
    // Nothing required
}

// STEP 1: Select folder containing INDD files
var selectedFolder = Folder.selectDialog(
    "Select folder containing InDesign files"
);

if (selectedFolder == null) {
    alert("No folder selected.");
    exit();
}

// STEP 2: Get available PDF presets
var presets = app.pdfExportPresets.everyItem().name;

// STEP 3: Ask user to select PDF preset
var presetDialog = new Window("dialog", "Select PDF Preset");

presetDialog.orientation = "column";
presetDialog.alignChildren = "fill";

presetDialog.add("statictext", undefined, "Select PDF Export Preset:");

var presetList = presetDialog.add("dropdownlist", undefined, presets);
presetList.selection = 0;

var buttonGroup = presetDialog.add("group");
buttonGroup.alignment = "right";

buttonGroup.add("button", undefined, "Cancel");
buttonGroup.add("button", undefined, "OK");

if (presetDialog.show() != 1) {
    exit();
}

var selectedPresetName = presetList.selection.text;
var selectedPreset = app.pdfExportPresets.itemByName(selectedPresetName);

// STEP 4: Find all INDD files
var inddFiles = selectedFolder.getFiles(function(file) {
    return file instanceof File && /\.indd$/i.test(file.name);
});

if (inddFiles.length === 0) {
    alert("No INDD files found in the selected folder.");
    exit();
}

// STEP 5: Export all INDD files
var successCount = 0;
var failedFiles = [];

for (var i = 0; i < inddFiles.length; i++) {

    var doc = null;

    try {

        // Open INDD
        doc = app.open(inddFiles[i]);

        // PDF filename
        var pdfName = inddFiles[i].name.replace(/\.indd$/i, "") + ".pdf";
        var pdfFile = File(selectedFolder.fsName + "/" + pdfName);

        // Export using selected preset
        doc.exportFile(
            ExportFormat.PDF_TYPE,
            pdfFile,
            false,
            selectedPreset
        );

        // Close without saving
        doc.close(SaveOptions.NO);

        successCount++;

    } catch (e) {

        failedFiles.push(inddFiles[i].name);

        try {
            if (doc && doc.isValid) {
                doc.close(SaveOptions.NO);
            }
        } catch (closeError) {}
    }
}

// STEP 6: Result
var message = 
    "PDF export completed.\n\n" +
    "Preset: " + selectedPresetName + "\n" +
    "Successful: " + successCount + "\n" +
    "Total INDD files: " + inddFiles.length;

if (failedFiles.length > 0) {
    message += "\n\nFailed files:\n" + failedFiles.join("\n");
}

alert(message);