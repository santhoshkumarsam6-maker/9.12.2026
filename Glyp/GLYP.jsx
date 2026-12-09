
var doc = app.activeDocument;

var inputFile = File.openDialog("Select input TXT file");

if (inputFile != null) {

    inputFile.encoding = "UTF-8";
    inputFile.open("r");

    var content = inputFile.read();
    inputFile.close();

    var lines = content.split(/\r\n|\r|\n/);

    var logFile = File.saveDialog("Save Change Log", "*.txt");

    if (logFile != null) {

        logFile.encoding = "UTF-8";
        logFile.open("w");

        var totalChanged = 0;
        var totalRules = 0;

        logFile.writeln("INDESIGN FIND AND CHANGE LOG");
        logFile.writeln("Date: " + new Date());
        logFile.writeln("----------------------------------------");

        for (var i = 0; i < lines.length; i++) {

            if (lines[i] == "") continue;

            var data = lines[i].split("|");

            if (data.length < 3) {
                logFile.writeln("Line " + (i + 1) + ": INVALID FORMAT");
                continue;
            }

            var findWhat = data[0];
            var findFormat = data[1];
            var changeFormat = data[2];

            totalRules++;

            logFile.writeln("\nRule: " + totalRules);
            logFile.writeln("Find What: " + findWhat);
            logFile.writeln("Find Format: " + findFormat);
            logFile.writeln("Change Format: " + changeFormat);

            try {

                var charStyle =
                    doc.characterStyles.itemByName(changeFormat);

                if (!charStyle.isValid) {
                    logFile.writeln("Status: FAILED - Character Style not found");
                    continue;
                }

                app.findTextPreferences = NothingEnum.nothing;
                app.changeTextPreferences = NothingEnum.nothing;

                app.findTextPreferences.findWhat = findWhat;
                app.findTextPreferences.fontStyle = findFormat;

                app.changeTextPreferences.appliedCharacterStyle = charStyle;

                var result = doc.changeText();

                var count = result.length;

                totalChanged += count;

                logFile.writeln("Changed Count: " + count);
                logFile.writeln("Status: SUCCESS");

            } catch (e) {

                logFile.writeln("Status: ERROR");
                logFile.writeln("Error: " + e.message);
            }
        }

        app.findTextPreferences = NothingEnum.nothing;
        app.changeTextPreferences = NothingEnum.nothing;

        logFile.writeln("\n----------------------------------------");
        logFile.writeln("TOTAL RULES: " + totalRules);
        logFile.writeln("TOTAL CHANGED: " + totalChanged);
        logFile.writeln("PROCESS COMPLETED");

        logFile.close();

        alert("Find and Change Completed!\nTotal Changed: " + totalChanged +
              "\nLog saved:\n" + logFile.fsName);
    }
}
