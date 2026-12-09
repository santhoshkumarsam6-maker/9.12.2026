
(function () {

    var script1 = File(
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Composing_Tools\\JS\\QC_Tool_for_1stpass.jsx"
    );

    var script2 = File(
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Composing_Tools\\JS\\QC_Tool_for_other.jsx"
    );

    // Book QC Tool - Update path if required
    var script3 = File(
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\Composing_Tools\\JS\\QC_Tool_for_book.jsx"
    );

    // Main Dialog
    var dlg = new Window("dialog", "QUALITY CONTROL TOOLS");
    dlg.orientation = "column";
    dlg.alignChildren = ["fill", "top"];
    dlg.spacing = 12;
    dlg.margins = 25;

    // Header
    var header = dlg.add("panel");
    header.orientation = "column";
    header.alignChildren = ["center", "center"];
    header.margins = 15;

    var title = header.add(
        "statictext",
        undefined,
        "QUALITY CONTROL TOOLS"
    );

    title.graphics.font = ScriptUI.newFont(
        "Arial", "BOLD", 16
    );

    header.add(
        "statictext",
        undefined,
        "Select the QC operation you want to perform"
    );

    // Document Information
    var docPanel = dlg.add("panel", undefined, "Active Document");
    docPanel.orientation = "column";
    docPanel.alignChildren = ["left", "center"];
    docPanel.margins = 12;

    var docName = "No document open";

    if (app.documents.length > 0) {
        docName = app.activeDocument.name;
    }

    docPanel.add(
        "statictext",
        undefined,
        docName
    );

    // QC Selection
    var qcPanel = dlg.add("panel", undefined, "Choose QC Tool");
    qcPanel.orientation = "column";
    qcPanel.alignChildren = ["fill", "center"];
    qcPanel.spacing = 12;
    qcPanel.margins = 15;

    // First Pass QC
    var btn1 = qcPanel.add(
        "button",
        undefined,
        "FIRST PASS QC TOOL"
    );
    btn1.preferredSize = [280, 42];

    // Other QC
    var btn2 = qcPanel.add(
        "button",
        undefined,
        "OTHER QC TOOL"
    );
    btn2.preferredSize = [280, 42];

    // Book QC
    var btn3 = qcPanel.add(
        "button",
        undefined,
        "BOOK QC TOOL"
    );
    btn3.preferredSize = [280, 42];

    // Footer
    var footer = dlg.add("group");
    footer.alignment = "right";
    footer.spacing = 10;

    var btnCancel = footer.add(
        "button",
        undefined,
        "Cancel",
        { name: "cancel" }
    );

    btnCancel.preferredSize = [100, 30];

    var selectedScript = null;

    // First Pass QC
    btn1.onClick = function () {

        if (app.documents.length === 0) {
            alert("Please open an InDesign document first.");
            return;
        }

        var currentName = app.activeDocument.name;

        if (currentName.indexOf("1stPass") === -1) {
            alert(
                "Invalid InDesign file name.\n\n" +
                "The document name must contain '1stPass'.\n\n" +
                "Current file: " + currentName
            );
            return;
        }

        selectedScript = script1;
        dlg.close(1);
    };

    // Other QC
    btn2.onClick = function () {
        selectedScript = script2;
        dlg.close(1);
    };

    // Book QC
    btn3.onClick = function () {
        selectedScript = script3;
        dlg.close(1);
    };

    // Cancel
    btnCancel.onClick = function () {
        dlg.close(0);
    };

    // Display Dialog
    if (dlg.show() !== 1 || selectedScript === null) {
        return;
    }

    // Check Script Availability
    if (!selectedScript.exists) {
        alert(
            "Selected JSX file was not found:\n" +
            selectedScript.fsName
        );
        return;
    }

    // Execute Selected QC Tool
    try {

        $.evalFile(selectedScript);

        alert("QC Tool execution completed successfully.");

    } catch (e) {

        alert(
            "Script Error:\n\n" +
            e.message +
            (e.line ? "\nLine: " + e.line : "")
        );

    }

})();
