
#target "InDesign"

var script1 = File("\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\FLOW\\SUB\\ID_CHARACTER'S STYLE MANIPULATOR_v2.0_PC.jsxbin");

var script2 = File("\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\FLOW\\SUB\\ID_CLEAR STYLE OVERRIDES_v1.4_PC.jsxbin");

try {

    // Check and execute first script
    if (!script1.exists) {
        alert("Character's Style Manipulator not found!");
        exit();
    }

    $.evalFile(script1);

    // Check and execute second script
    if (!script2.exists) {
        alert("Clear Style Overrides not found!");
        exit();
    }

    $.evalFile(script2);

    alert("Both scripts executed successfully!");

} catch (e) {

    alert(
        "Script execution failed!\n\n" +
        "Error: " + e.message +
        "\nLine: " + e.line
    );

}
