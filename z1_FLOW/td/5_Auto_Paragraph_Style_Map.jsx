#target "InDesign"

if (app.documents.length == 0) {
    alert("Please open an InDesign document.");
    exit();
}

var doc = app.activeDocument;


//--------------------------------------------------
// Get InDesign File Name
//--------------------------------------------------

var indesignFileName = doc.name;


//--------------------------------------------------
// Find 13-Digit Number Anywhere in File Name
//
// Example:
// text_9798216378143_anytext.indd
//
// Result:
// 9798216378143
//--------------------------------------------------

var isbnMatch = indesignFileName.match(/\d{13}/);

if (!isbnMatch) {

    alert(
        "13-digit number not found in InDesign file name.\n\n" +
        "File:\n" +
        indesignFileName +
        "\n\n" +
        "Script stopped."
    );

    exit();
}

var isbn13 = isbnMatch[0];


//--------------------------------------------------
// STYLEMAP Root Folder
//--------------------------------------------------

var styleMapRoot = new Folder(
    "\\\\pdynxfs\\Pdytypesetting_Others\\Bloomsbury\\Tools\\Academic_Tools\\STYLEMAP"
);


//--------------------------------------------------
// Check STYLEMAP Root Folder
//--------------------------------------------------

if (!styleMapRoot.exists) {

    alert(
        "STYLEMAP folder not found:\n\n" +
        styleMapRoot.fsName +
        "\n\n" +
        "Script stopped."
    );

    exit();
}


//--------------------------------------------------
// Find Matching 13-Digit Folder
//
// Example:
//
// STYLEMAP
//    |
//    +-- 9798216378143
//           |
//           +-- staghead.txt
//--------------------------------------------------

var isbnFolder = new Folder(
    styleMapRoot.fsName + "/" + isbn13
);

if (!isbnFolder.exists) {

    alert(
        "Matching STYLEMAP folder not found.\n\n" +
        "13-digit number:\n" +
        isbn13 +
        "\n\n" +
        "Expected folder:\n" +
        isbnFolder.fsName +
        "\n\n" +
        "Script stopped."
    );

    exit();
}


//--------------------------------------------------
// Find staghead.txt Automatically
//--------------------------------------------------

var mapFile = new File(
    isbnFolder.fsName + "/staghead.txt"
);

if (!mapFile.exists) {

    alert(
        "Style Mapping File not found.\n\n" +
        "13-digit number:\n" +
        isbn13 +
        "\n\n" +
        "Expected file:\n" +
        mapFile.fsName +
        "\n\n" +
        "Script stopped."
    );

    exit();
}


//--------------------------------------------------
// Log File in Same Folder as INDD
//--------------------------------------------------

var logFile = new File(
    doc.filePath + "/StyleErrorLog.txt"
);


function writeLog(message) {

    if (logFile.open("a")) {
        logFile.writeln(message);
        logFile.close();
    }

}


//--------------------------------------------------
// Clear Old Log
//--------------------------------------------------

if (logFile.open("w")) {

    logFile.writeln("Style Change Log");
    logFile.writeln("----------------");
    logFile.writeln(
        "InDesign File : " + indesignFileName
    );
    logFile.writeln(
        "13-Digit Number : " + isbn13
    );
    logFile.writeln(
        "Mapping Folder : " + isbnFolder.fsName
    );
    logFile.writeln(
        "Mapping File : " + mapFile.fsName
    );
    logFile.writeln("");

    logFile.close();
}


//--------------------------------------------------
// Read Mapping File
//--------------------------------------------------

mapFile.encoding = "UTF-8";

if (!mapFile.open("r")) {

    alert(
        "Unable to open Style Mapping File:\n\n" +
        mapFile.fsName +
        "\n\n" +
        "Script stopped."
    );

    writeLog(
        "Unable to open mapping file : " +
        mapFile.fsName
    );

    exit();
}

var data = mapFile.read();

mapFile.close();


//--------------------------------------------------
// Parse Mapping File
//
// Expected:
//
// ParentStyle|CurrentStyle|ChangeStyle
//--------------------------------------------------

var lines = data.split(/\r?\n/);

var rules = [];

for (var i = 0; i < lines.length; i++) {

    var line = lines[i].replace(
        /^\s+|\s+$/g,
        ""
    );


    // Ignore blank lines
    if (line == "")
        continue;


    // Ignore comments
    if (line.charAt(0) == "#")
        continue;


    var parts = line.split("|");


    if (parts.length == 3) {

        var parentStyle =
            parts[0].replace(
                /^\s+|\s+$/g,
                ""
            );

        var currentStyle =
            parts[1].replace(
                /^\s+|\s+$/g,
                ""
            );

        var changeStyle =
            parts[2].replace(
                /^\s+|\s+$/g,
                ""
            );


        rules.push({
            parentStyle: parentStyle,
            currentStyle: currentStyle,
            changeStyle: changeStyle
        });

    }
    else {

        writeLog(
            "Invalid mapping line : " +
            line
        );

    }
}


//--------------------------------------------------
// Get All Paragraphs
//--------------------------------------------------

var paragraphs = doc.stories.everyItem()
    .paragraphs
    .everyItem()
    .getElements();


//--------------------------------------------------
// Apply Styles
//--------------------------------------------------

var changedCount = 0;

var missingStyleCount = 0;


for (var p = 1; p < paragraphs.length; p++) {

    var previousStyle =
        paragraphs[p - 1]
            .appliedParagraphStyle.name;

    var currentStyle =
        paragraphs[p]
            .appliedParagraphStyle.name;


    //--------------------------------------------------
    // Check Mapping Rules
    //--------------------------------------------------

    for (var r = 0; r < rules.length; r++) {

        if (
            previousStyle ==
                rules[r].parentStyle &&
            currentStyle ==
                rules[r].currentStyle
        ) {

            var targetStyle =
                doc.paragraphStyles.itemByName(
                    rules[r].changeStyle
                );


            //--------------------------------------------------
            // Target Style Exists
            //--------------------------------------------------

            if (targetStyle.isValid) {

                paragraphs[p]
                    .appliedParagraphStyle =
                    targetStyle;

                changedCount++;


                writeLog(
                    "Applied : " +
                    previousStyle +
                    " + " +
                    currentStyle +
                    " -> " +
                    rules[r].changeStyle
                );

            }


            //--------------------------------------------------
            // Target Style Missing
            //--------------------------------------------------

            else {

                missingStyleCount++;


                writeLog(
                    "Missing Style : " +
                    rules[r].changeStyle +
                    " | Previous : " +
                    previousStyle +
                    " | Current : " +
                    currentStyle
                );

            }


            // Stop after first matching rule
            break;
        }
    }
}


//--------------------------------------------------
// Completion Log
//--------------------------------------------------

writeLog("");

writeLog(
    "Completed. Paragraphs checked : " +
    paragraphs.length +
    " | Styles changed : " +
    changedCount +
    " | Missing styles : " +
    missingStyleCount
);


//--------------------------------------------------
// Completion Message
//--------------------------------------------------

alert(
    "Completed\n\n" +

    "InDesign File:\n" +
    indesignFileName +

    "\n\n13-Digit Number:\n" +
    isbn13 +

    "\n\nMapping File:\n" +
    mapFile.fsName +

    "\n\nStyles Changed: " +
    changedCount +

    "\nMissing Styles: " +
    missingStyleCount +

    "\n\nLog File:\n" +
    logFile.fsName
);