
#target indesign

if (app.documents.length == 0) {
    alert("Open an InDesign document first.");
    exit();
}

var doc = app.activeDocument;
var fonts = {};
var count = 0;

for (var i = 0; i < doc.stories.length; i++) {

    try {
        var ranges = doc.stories[i].textStyleRanges;

        for (var j = 0; j < ranges.length; j++) {

            try {
                var f = ranges[j].appliedFont;

                if (f != null) {
                    var fontName = f.name;
                    var style = ranges[j].fontStyle;

                    var key = fontName + " - " + style;

                    if (!fonts[key]) {
                        fonts[key] = true;
                        count++;
                    }
                }

            } catch (e) {}
        }

    } catch (e) {}
}

var output = "INDESIGN USED FONT LIST\r\n";
output += "=======================\r\n\r\n";

for (var f in fonts) {
    output += f + "\r\n";
}

var file = File.saveDialog("Save Font List", "*.txt");

if (file) {
    file.encoding = "UTF-8";

    if (file.open("w")) {
        file.write(output);
        file.close();

        alert("Completed!\r\nTotal font styles: " + count);
    } else {
        alert("Cannot create TXT file.");
    }
}
