if (app.documents.length === 0) {
    alert("No document open.");
    exit();
}

var doc = app.activeDocument;

// Dialog
var dlg = new Window("dialog", "Cleanup Options");
dlg.orientation = "column";
dlg.alignChildren = "left";

var cbDoubleReturn = dlg.add("checkbox", undefined, "Remove double paragraph returns");
cbDoubleReturn.value = true;

var cbDoubleSpace = dlg.add("checkbox", undefined, "Remove multiple spaces (ALL types)");
cbDoubleSpace.value = true;

var cbFirstSpace = dlg.add("checkbox", undefined, "Remove space at beginning of paragraph");
cbFirstSpace.value = true;

var cbRemoveTabs = dlg.add("checkbox", undefined, "Remove ALL tabs");
cbRemoveTabs.value = true;

var btnGroup = dlg.add("group");
btnGroup.add("button", undefined, "OK");
btnGroup.add("button", undefined, "Cancel");

if (dlg.show() != 1) exit();

function resetGrep() {
    app.findGrepPreferences = NothingEnum.nothing;
    app.changeGrepPreferences = NothingEnum.nothing;
}

// 1️⃣ Remove Double Paragraph Returns
if (cbDoubleReturn.value) {
    resetGrep();
    app.findGrepPreferences.findWhat = "\\r{2,}";
    app.changeGrepPreferences.changeTo = "\\r";
    doc.changeGrep();
}

// 2️⃣ Remove Multiple Spaces
if (cbDoubleSpace.value) {
    resetGrep();
    app.findGrepPreferences.findWhat = "[ \\t~S~m~>~f]{2,}";
    app.changeGrepPreferences.changeTo = " ";
    doc.changeGrep();
}

// 3️⃣ Remove Space at Beginning of Paragraph
if (cbFirstSpace.value) {
    resetGrep();
    app.findGrepPreferences.findWhat = "^[ \\t~S~m~>~f]+";
    app.changeGrepPreferences.changeTo = "";
    doc.changeGrep();
}

// 4️⃣ Remove Tabs
if (cbRemoveTabs.value) {
    resetGrep();
    app.findGrepPreferences.findWhat = "~t";
    app.changeGrepPreferences.changeTo = "";
    doc.changeGrep();
}

resetGrep();

alert("Cleanup completed successfully!");