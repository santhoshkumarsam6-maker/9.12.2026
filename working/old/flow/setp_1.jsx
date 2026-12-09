
#target "InDesign"

(function () {

    // Select InDesign template
    var templateFile = File.openDialog(
        "Select InDesign Template",
        "*.indt"
    );

    if (!templateFile) return;

    // Select MS Word file
    var msFile = File.openDialog(
        "Select MS Word File",
        "*.doc;*.docx"
    );

    if (!msFile) return;

    // Get file name without extension
    var fileName = msFile.name.replace(/\.[^\.]+$/, "");

    // Open template
    var doc = app.open(templateFile);

    // Get first page
    var firstPage = doc.pages[0];

    // Find text frame with Script Label A
    var targetFrame = null;

    for (var i = 0; i < firstPage.textFrames.length; i++) {

        if (firstPage.textFrames[i].label == "A") {
            targetFrame = firstPage.textFrames[i];
            break;
        }
    }

    if (!targetFrame) {
        alert("Text frame with Script Label A not found on first page.");
        doc.close(SaveOptions.NO);
        return;
    }

    // Select first-page text frame
    app.select(targetFrame);

    // Import Word file into selected text frame
    targetFrame.place(msFile);

    // Select the same text frame again
    app.select(targetFrame);

    // Save folder (same folder as Word file)
    var saveFolder = msFile.parent;

    // Output INDD file
    var outputFile = File(
        saveFolder.fsName + "/" + fileName + ".indd"
    );

    // Save as INDD
    doc.save(outputFile);

    alert(
        "Completed!\n" +
        "Word content imported into text frame A.\n" +
        "Text frame A selected again.\n\n" +
        "Saved:\n" + outputFile.fsName
    );

})();
