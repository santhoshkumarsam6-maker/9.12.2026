#target "InDesign"

(function () {

    // Select folder
    var inputFolder = Folder.selectDialog("Select folder containing MathType equations");

    if (!inputFolder) {
        alert("No folder selected. Script cancelled.");
        return;
    }

    // Get equation files (adjust extensions if needed)
    var files = inputFolder.getFiles(function(file) {
        return file instanceof File && 
               (file.name.match(/\.wmf$/i) || 
                file.name.match(/\.eps$/i) ||
                file.name.match(/\.eqn$/i));
    });

    if (files.length === 0) {
        alert("No equation files found.");
        return;
    }

    // Path to MathType EXE (adjust if needed)
    var mathTypePath = "C:\\Program Files (x86)\\MathType\\MathType.exe";

    for (var i = 0; i < files.length; i++) {

        var eqFile = files[i];
        var epsFile = new File(eqFile.path + "/" + eqFile.name.replace(/\.[^\.]+$/, ".eps"));

        // Command line for MathType
        var cmd = '"' + mathTypePath + '" "' + eqFile.fsName + '"';

        try {
            app.doScript('var shell = new ActiveXObject("WScript.Shell"); shell.Run("' + cmd + '", 1, true);',
                ScriptLanguage.JAVASCRIPT);

            // Wait time for user template to apply (adjust if needed)
            $.sleep(2000);

            // Save EPS command (if MathType supports automation)
            var saveCmd = '"' + mathTypePath + '" /saveas "' + epsFile.fsName + '"';

            app.doScript('var shell = new ActiveXObject("WScript.Shell"); shell.Run("' + saveCmd + '", 1, true);',
                ScriptLanguage.JAVASCRIPT);

        } catch (e) {
            alert("Error processing: " + eqFile.name);
        }
    }

    alert("Batch process completed!");

})();