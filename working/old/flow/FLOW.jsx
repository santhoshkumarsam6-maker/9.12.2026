
#target "InDesign"

(function () {

    var inputPath =
        "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\FLOW\\UI\\TEXT.txt";

    var inputFile = new File(inputPath);

    if (!inputFile.exists) {
        alert("Input TXT not found:\n\n" + inputPath);
        return;
    }

    if (!inputFile.open("r")) {
        alert("Cannot open TXT file.");
        return;
    }

    var text = inputFile.read();
    inputFile.close();

    var lines = text.split(/\r\n|\r|\n/);

    var scripts = [];

    var total = 0;
    var success = 0;
    var failed = 0;

    var log = [];

    // ============================================
    // COLLECT FIRST 4 VALID SCRIPTS
    // ============================================

    for (var i = 0; i < lines.length; i++) {

        var filePath = lines[i];

        filePath = filePath.replace(/^\s+|\s+$/g, "");
        filePath = filePath.replace(/^["']|["']$/g, "");

        if (filePath == "") continue;

        var scriptFile = new File(filePath);

        if (!scriptFile.exists) {
            failed++;
            log.push("FILE NOT FOUND: " + filePath);
            continue;
        }

        if (!(/\.(jsx|jsxbin)$/i).test(scriptFile.name)) {
            failed++;
            log.push("UNSUPPORTED FILE: " + scriptFile.name);
            continue;
        }

        scripts.push(scriptFile);

        if (scripts.length == 4) break;
    }

    // ============================================
    // EXECUTION ORDER
    // 1 -> 2 -> FORCE 3 -> 4
    // ============================================

    for (var j = 0; j < scripts.length; j++) {

        var currentScript = scripts[j];

        total++;

        $.writeln(
            "RUNNING SCRIPT " + (j + 1) +
            ": " + currentScript.name
        );

        try {

            app.doScript(
                currentScript,
                ScriptLanguage.JAVASCRIPT
            );

            success++;

            log.push(
                "SUCCESS: " + currentScript.name
            );

        }
        catch (e) {

            failed++;

            log.push(
                "FAILED: " + currentScript.name +
                "\nERROR: " + e.toString()
            );

            $.writeln(
                "ERROR: " + e.toString()
            );
        }

        // ========================================
        // FORCE SCRIPT 3 AFTER SCRIPT 1 AND 2
        // ========================================

        if (j == 1 && scripts.length >= 3) {

            $.writeln(
                "FORCING SCRIPT 3: " +
                scripts[2].name
            );
        }
    }

    // ============================================
    // FINAL REPORT
    // ============================================

    alert(
        "SCRIPTS PROCESSED\n\n" +
        "Valid Scripts : " + total +
        "\nSuccess       : " + success +
        "\nFailed        : " + failed +
        "\n\n" + log.join("\n\n")
    );

})();
