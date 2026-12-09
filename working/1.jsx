#target "InDesign"

if (app.documents.length == 0) {
    alert("Open an InDesign document first.");
    exit();
}

var doc = app.activeDocument;


// =====================================================
// SETTINGS
// =====================================================

var LINE_WEIGHT = 0.5;
var LABEL = "AUTO_TEXT_TRIM_DIM";


// =====================================================
// MEASUREMENT SETTINGS
// =====================================================

var VERTICAL_LINE_OFFSET = 100;
var VERTICAL_TEXT_GAP = 6;
var HORIZONTAL_TEXT_GAP = 6;
var INSIDE_HEIGHT_VALUE_UP = 100;
var ARROW_HEAD_SCALE = 100;
var MIN_FRAME_GAP = 0.01;


// =====================================================
// UI SELECTIONS
// =====================================================

var selectedParagraphStyle = null;
var selectedMeasurementFormat = "pt";
var selectedValueAccuracy = "normal";


// =====================================================
// SAVE UNIT
// =====================================================

var oldUnit =
    app.scriptPreferences.measurementUnit;

app.scriptPreferences.measurementUnit =
    MeasurementUnits.POINTS;


// =====================================================
// ACTIVE PAGE / SPREAD
// =====================================================

var activePage = null;

try {
    activePage = app.activeWindow.activePage;
} catch (e) {}

if (!activePage) {

    app.scriptPreferences.measurementUnit =
        oldUnit;

    alert("Cannot find active page.");
    exit();
}

var activeSpread =
    activePage.parent;


// =====================================================
// NORMAL NUMBER
//
// Maximum 2 decimal places.
// Trailing zeros removed.
//
// 20.5642 -> 20.56
// 20.5600 -> 20.56
// 20.00   -> 20
// =====================================================

function normalNumber(value) {

    var s =
        Number(value).toFixed(2);

    s =
        s.replace(
            /(\.\d*?)0+$/,
            "$1"
        );

    s =
        s.replace(
            /\.$/,
            ""
        );

    return s;
}


// =====================================================
// ACCURATE NUMBER
//
// Keeps useful measurement precision.
// Floating-point noise is limited to 10 decimals.
// Trailing zeros removed.
//
// 20.5642 -> 20.5642
// 20.5600 -> 20.56
// 20.00   -> 20
// =====================================================

function accurateNumber(value) {

    var s =
        Number(value).toFixed(10);

    s =
        s.replace(
            /(\.\d*?)0+$/,
            "$1"
        );

    s =
        s.replace(
            /\.$/,
            ""
        );

    return s;
}


// =====================================================
// FORMAT PICA VALUE
//
// InDesign pica notation:
//
// 12 pt  = 1p
// 13 pt  = 1p1
// 18 pt  = 1p6
// 24 pt  = 2p
// 30 pt  = 2p6
//
// Accurate mode keeps fractional points if required.
// Normal mode rounds remaining points to 2 decimals.
// =====================================================

function formatPicaValue(value) {

    var totalPoints =
        Math.abs(value);


    var wholePicas =
        Math.floor(
            totalPoints / 12
        );


    var remainingPoints =
        totalPoints -
        (
            wholePicas *
            12
        );


    // Remove floating-point noise.
    remainingPoints =
        Math.round(
            remainingPoints *
            1000000000
        ) / 1000000000;


    // =================================================
    // NORMAL
    // =================================================

    if (
        selectedValueAccuracy ==
        "normal"
    ) {

        remainingPoints =
            Math.round(
                remainingPoints *
                100
            ) / 100;

    }


    // =================================================
    // ACCURATE
    // =================================================

    else {

        remainingPoints =
            Math.round(
                remainingPoints *
                1000000000
            ) / 1000000000;
    }


    // =================================================
    // HANDLE ROUNDING TO 12 POINTS
    // =================================================

    if (
        remainingPoints >= 12
    ) {

        wholePicas += 1;

        remainingPoints =
            0;
    }


    // =================================================
    // WHOLE PICA
    // =================================================

    if (
        remainingPoints <= 0
    ) {

        return (
            wholePicas +
            "p"
        );
    }


    // =================================================
    // PICA + POINTS
    // =================================================

    var pointString;


    if (
        selectedValueAccuracy ==
        "accurate"
    ) {

        pointString =
            accurateNumber(
                remainingPoints
            );

    } else {

        pointString =
            normalNumber(
                remainingPoints
            );
    }


    return (
        wholePicas +
        "p" +
        pointString
    );
}


// =====================================================
// FORMAT VALUE
// =====================================================

function formatValue(value) {

    var v =
        Math.abs(value);


    // =================================================
    // POINTS
    // =================================================

    if (
        selectedMeasurementFormat ==
        "pt"
    ) {

        if (
            selectedValueAccuracy ==
            "accurate"
        ) {

            return (
                accurateNumber(v) +
                " pt"
            );

        } else {

            return (
                normalNumber(v) +
                " pt"
            );
        }
    }


    // =================================================
    // MILLIMETERS
    // =================================================

    if (
        selectedMeasurementFormat ==
        "mm"
    ) {

        var mm =
            v *
            0.3527777778;


        if (
            selectedValueAccuracy ==
            "accurate"
        ) {

            return (
                accurateNumber(mm) +
                " mm"
            );

        } else {

            return (
                normalNumber(mm) +
                " mm"
            );
        }
    }


    // =================================================
    // INCHES
    // =================================================

    if (
        selectedMeasurementFormat ==
        "in"
    ) {

        var inches =
            v /
            72;


        if (
            selectedValueAccuracy ==
            "accurate"
        ) {

            return (
                accurateNumber(inches) +
                " in"
            );

        } else {

            return (
                normalNumber(inches) +
                " in"
            );
        }
    }


    // =================================================
    // PICAS
    //
    // FIXED:
    // Uses InDesign notation:
    //
    // 18 pt -> 1p6
    // 30 pt -> 2p6
    // 42 pt -> 3p6
    // =================================================

    if (
        selectedMeasurementFormat ==
        "pica"
    ) {

        return formatPicaValue(v);
    }


    // =================================================
    // CENTIMETERS
    // =================================================

    if (
        selectedMeasurementFormat ==
        "cm"
    ) {

        var cm =
            v *
            0.0352777778;


        if (
            selectedValueAccuracy ==
            "accurate"
        ) {

            return (
                accurateNumber(cm) +
                " cm"
            );

        } else {

            return (
                normalNumber(cm) +
                " cm"
            );
        }
    }


    return (
        normalNumber(v) +
        " pt"
    );
}


// =====================================================
// GET PARAGRAPH STYLES
// =====================================================

function getParagraphStyles() {

    var styles = [];

    try {

        var pstyles =
            doc.allParagraphStyles;

        for (
            var i = 0;
            i < pstyles.length;
            i++
        ) {

            try {

                styles.push(
                    pstyles[i]
                );

            } catch (e) {}
        }

    } catch (e) {}

    return styles;
}


// =====================================================
// OPTIONS DIALOG
// =====================================================

function showOptionsDialog() {

    var dlg =
        new Window(
            "dialog",
            "Auto Text Trim Dimension"
        );

    dlg.orientation =
        "column";

    dlg.alignChildren =
        "left";

    dlg.spacing =
        10;

    dlg.margins =
        18;


    // =================================================
    // TEXT STYLE
    // =================================================

    var stylePanel =
        dlg.add(
            "panel",
            undefined,
            "Text Style"
        );

    stylePanel.orientation =
        "row";

    stylePanel.alignChildren =
        "center";

    stylePanel.margins =
        12;


    stylePanel.add(
        "statictext",
        undefined,
        "Paragraph Style:"
    );


    var styleDropdown =
        stylePanel.add(
            "dropdownlist"
        );

    styleDropdown.preferredSize.width =
        250;


    var styles =
        getParagraphStyles();


    var defaultStyleIndex =
        0;


    for (
        var i = 0;
        i < styles.length;
        i++
    ) {

        styleDropdown.add(
            "item",
            styles[i].name
        );


        if (
            selectedParagraphStyle &&
            styles[i].name ==
            selectedParagraphStyle.name
        ) {

            defaultStyleIndex =
                i;
        }
    }


    if (
        styleDropdown.items.length >
        0
    ) {

        styleDropdown.selection =
            defaultStyleIndex;
    }


    // =================================================
    // MEASUREMENT FORMAT
    // =================================================

    var formatPanel =
        dlg.add(
            "panel",
            undefined,
            "Measurement Format"
        );

    formatPanel.orientation =
        "row";

    formatPanel.alignChildren =
        "center";

    formatPanel.margins =
        12;


    formatPanel.add(
        "statictext",
        undefined,
        "Format:"
    );


    var formatDropdown =
        formatPanel.add(
            "dropdownlist"
        );

    formatDropdown.preferredSize.width =
        250;


    var formats = [

        ["Points (pt)", "pt"],

        ["Millimeters (mm)", "mm"],

        ["Inches (in)", "in"],

        ["Picas (p)", "pica"],

        ["Centimeters (cm)", "cm"]

    ];


    var formatIndex =
        0;


    for (
        var j = 0;
        j < formats.length;
        j++
    ) {

        formatDropdown.add(
            "item",
            formats[j][0]
        );


        if (
            formats[j][1] ==
            selectedMeasurementFormat
        ) {

            formatIndex =
                j;
        }
    }


    formatDropdown.selection =
        formatIndex;


    // =================================================
    // VALUE ACCURACY
    // =================================================

    var accuracyPanel =
        dlg.add(
            "panel",
            undefined,
            "Value Accuracy"
        );

    accuracyPanel.orientation =
        "row";

    accuracyPanel.alignChildren =
        "center";

    accuracyPanel.margins =
        12;


    accuracyPanel.add(
        "statictext",
        undefined,
        "Accuracy:"
    );


    var accuracyDropdown =
        accuracyPanel.add(
            "dropdownlist"
        );

    accuracyDropdown.preferredSize.width =
        250;


    var accuracyOptions = [

        ["Normal", "normal"],

        ["Accurate", "accurate"]

    ];


    var accuracyIndex =
        0;


    for (
        var k = 0;
        k < accuracyOptions.length;
        k++
    ) {

        accuracyDropdown.add(
            "item",
            accuracyOptions[k][0]
        );


        if (
            accuracyOptions[k][1] ==
            selectedValueAccuracy
        ) {

            accuracyIndex =
                k;
        }
    }


    accuracyDropdown.selection =
        accuracyIndex;


    // =================================================
    // BUTTONS
    // =================================================

    var buttonGroup =
        dlg.add(
            "group"
        );

    buttonGroup.orientation =
        "row";

    buttonGroup.alignment =
        "right";


    var okButton =
        buttonGroup.add(
            "button",
            undefined,
            "OK",
            {
                name: "ok"
            }
        );


    var cancelButton =
        buttonGroup.add(
            "button",
            undefined,
            "Cancel",
            {
                name: "cancel"
            }
        );


    // =================================================
    // OK
    // =================================================

    okButton.onClick =
        function () {

            if (
                styleDropdown.selection
            ) {

                selectedParagraphStyle =
                    styles[
                        styleDropdown
                            .selection
                            .index
                    ];
            }


            if (
                formatDropdown.selection
            ) {

                selectedMeasurementFormat =
                    formats[
                        formatDropdown
                            .selection
                            .index
                    ][1];
            }


            if (
                accuracyDropdown.selection
            ) {

                selectedValueAccuracy =
                    accuracyOptions[
                        accuracyDropdown
                            .selection
                            .index
                    ][1];
            }


            dlg.close(1);
        };


    // =================================================
    // CANCEL
    // =================================================

    cancelButton.onClick =
        function () {

            dlg.close(0);
        };


    return dlg.show() == 1;
}


// =====================================================
// REMOVE OLD ITEMS
// =====================================================

function removeOldItems() {

    var items =
        doc.allPageItems;

    var removed =
        0;


    for (
        var i = items.length - 1;
        i >= 0;
        i--
    ) {

        try {

            if (
                items[i].label ==
                LABEL
            ) {

                items[i].remove();

                removed++;
            }

        } catch (e) {}
    }


    return removed;
}


// =====================================================
// STYLE MEASUREMENT LINE
// =====================================================

function styleMeasurementLine(line) {

    line.strokeWeight =
        LINE_WEIGHT;

    line.strokeColor =
        "Black";


    try {

        line.leftLineEnd =
            ArrowHead.TRIANGLE_ARROW_HEAD;

    } catch (e) {}


    try {

        line.rightLineEnd =
            ArrowHead.TRIANGLE_ARROW_HEAD;

    } catch (e) {}


    try {

        line.leftArrowHeadScale =
            ARROW_HEAD_SCALE;

        line.rightArrowHeadScale =
            ARROW_HEAD_SCALE;

    } catch (e) {}


    line.label =
        LABEL;

    return line;
}


// =====================================================
// DRAW RECTANGLE
// =====================================================

function drawRectangle(
    page,
    top,
    left,
    bottom,
    right
) {

    var rect =
        page.rectangles.add();


    rect.geometricBounds = [
        top,
        left,
        bottom,
        right
    ];


    rect.strokeWeight =
        LINE_WEIGHT;

    rect.strokeColor =
        "Black";

    rect.fillColor =
        "None";

    rect.label =
        LABEL;


    return rect;
}


// =====================================================
// TRIM RECTANGLE
// =====================================================

function drawTrimRectangle(page) {

    var b =
        page.bounds;


    var rect =
        drawRectangle(
            page,
            b[0],
            b[1],
            b[2],
            b[3]
        );


    try {
        rect.locked = true;
    } catch (e) {}


    return rect;
}


// =====================================================
// MARGIN RECTANGLE
// =====================================================

function drawMarginRectangle(page) {

    var b =
        page.bounds;

    var mp =
        page.marginPreferences;


    var top =
        b[0] +
        mp.top;


    var bottom =
        b[2] -
        mp.bottom;


    var left;
    var right;


    if (
        page.side ==
        PageSideOptions.LEFT_HAND
    ) {

        left =
            b[1] +
            mp.right;

        right =
            b[3] -
            mp.left;

    } else {

        left =
            b[1] +
            mp.left;

        right =
            b[3] -
            mp.right;
    }


    return drawRectangle(
        page,
        top,
        left,
        bottom,
        right
    );
}


// =====================================================
// CREATE LABEL
// =====================================================

function createLabel(
    page,
    value
) {

    var tf =
        page.textFrames.add();


    // Safe initial frame
    tf.geometricBounds = [
        0,
        0,
        100,
        200
    ];


    tf.contents =
        formatValue(value);


    // =================================================
    // APPLY SELECTED PARAGRAPH STYLE
    // =================================================

    try {

        if (
            selectedParagraphStyle
        ) {

            tf.parentStory
                .paragraphs[0]
                .appliedParagraphStyle =
                selectedParagraphStyle;
        }

    } catch (e) {}


    // =================================================
    // FIT TO CONTENT
    // =================================================

    try {

        tf.fit(
            FitOptions.FRAME_TO_CONTENT
        );

    } catch (e) {}


    // =================================================
    // OVERSIZE SAFETY
    // =================================================

    try {

        if (
            tf.overflows
        ) {

            var gb =
                tf.geometricBounds;


            tf.geometricBounds = [
                gb[0],
                gb[1],
                gb[2] + 12,
                gb[3]
            ];
        }

    } catch (e) {}


    // =================================================
    // NO FRAME APPEARANCE
    // =================================================

    try {

        tf.strokeWeight =
            0;

        tf.strokeColor =
            "None";

        tf.fillColor =
            "None";

    } catch (e) {}


    tf.label =
        LABEL;


    return tf;
}


// =====================================================
// POSITION VERTICAL VALUE
// =====================================================

function positionVerticalValue(
    tf,
    lineX,
    centerY
) {

    var gb =
        tf.geometricBounds;


    var w =
        gb[3] -
        gb[1];


    var h =
        gb[2] -
        gb[0];


    var left =
        lineX +
        VERTICAL_TEXT_GAP;


    var right =
        left +
        w;


    var top =
        centerY -
        h / 2;


    var bottom =
        centerY +
        h / 2;


    tf.geometricBounds = [
        top,
        left,
        bottom,
        right
    ];
}


// =====================================================
// POSITION HORIZONTAL VALUE
// =====================================================

function positionHorizontalValue(
    tf,
    centerX,
    lineY
) {

    var gb =
        tf.geometricBounds;


    var w =
        gb[3] -
        gb[1];


    var h =
        gb[2] -
        gb[0];


    var top =
        lineY +
        HORIZONTAL_TEXT_GAP;


    var bottom =
        top +
        h;


    var left =
        centerX -
        w / 2;


    var right =
        centerX +
        w / 2;


    tf.geometricBounds = [
        top,
        left,
        bottom,
        right
    ];
}


// =====================================================
// TOP MEASUREMENT
// =====================================================

function drawTopMeasurement(page) {

    var b =
        page.bounds;


    var trimTop =
        b[0];


    var marginTop =
        b[0] +
        page.marginPreferences.top;


    var value =
        marginTop -
        trimTop;


    if (
        value <=
        0.01
    ) {
        return;
    }


    var fixedCenterX =
        (
            b[1] +
            b[3]
        ) / 2;


    var lineX =
        fixedCenterX +
        VERTICAL_LINE_OFFSET;


    var line =
        page.graphicLines.add();


    line.geometricBounds = [
        trimTop,
        lineX,
        marginTop,
        lineX
    ];


    styleMeasurementLine(line);


    var tf =
        createLabel(
            page,
            value
        );


    positionVerticalValue(
        tf,
        lineX,
        (
            trimTop +
            marginTop
        ) / 2
    );
}


// =====================================================
// BOTTOM MEASUREMENT
// =====================================================

function drawBottomMeasurement(page) {

    var b =
        page.bounds;


    var trimBottom =
        b[2];


    var marginBottom =
        b[2] -
        page.marginPreferences.bottom;


    var value =
        trimBottom -
        marginBottom;


    if (
        value <=
        0.01
    ) {
        return;
    }


    var fixedCenterX =
        (
            b[1] +
            b[3]
        ) / 2;


    var lineX =
        fixedCenterX +
        VERTICAL_LINE_OFFSET;


    var line =
        page.graphicLines.add();


    line.geometricBounds = [
        marginBottom,
        lineX,
        trimBottom,
        lineX
    ];


    styleMeasurementLine(line);


    var tf =
        createLabel(
            page,
            value
        );


    positionVerticalValue(
        tf,
        lineX,
        (
            marginBottom +
            trimBottom
        ) / 2
    );
}


// =====================================================
// LEFT MEASUREMENT
// =====================================================

function drawLeftMeasurement(page) {

    var b =
        page.bounds;

    var mp =
        page.marginPreferences;


    var trimLeft =
        b[1];


    var marginLeft;


    if (
        page.side ==
        PageSideOptions.LEFT_HAND
    ) {

        marginLeft =
            b[1] +
            mp.right;

    } else {

        marginLeft =
            b[1] +
            mp.left;
    }


    var value =
        marginLeft -
        trimLeft;


    if (
        value <=
        0.01
    ) {
        return;
    }


    var centerY =
        (
            b[0] +
            b[2]
        ) / 2;


    var line =
        page.graphicLines.add();


    line.geometricBounds = [
        centerY,
        trimLeft,
        centerY,
        marginLeft
    ];


    styleMeasurementLine(line);


    var tf =
        createLabel(
            page,
            value
        );


    positionHorizontalValue(
        tf,
        (
            trimLeft +
            marginLeft
        ) / 2,
        centerY
    );
}


// =====================================================
// RIGHT MEASUREMENT
// =====================================================

function drawRightMeasurement(page) {

    var b =
        page.bounds;

    var mp =
        page.marginPreferences;


    var trimRight =
        b[3];


    var marginRight;


    if (
        page.side ==
        PageSideOptions.LEFT_HAND
    ) {

        marginRight =
            b[3] -
            mp.left;

    } else {

        marginRight =
            b[3] -
            mp.right;
    }


    var value =
        trimRight -
        marginRight;


    if (
        value <=
        0.01
    ) {
        return;
    }


    var centerY =
        (
            b[0] +
            b[2]
        ) / 2;


    var line =
        page.graphicLines.add();


    line.geometricBounds = [
        centerY,
        marginRight,
        centerY,
        trimRight
    ];


    styleMeasurementLine(line);


    var tf =
        createLabel(
            page,
            value
        );


    positionHorizontalValue(
        tf,
        (
            marginRight +
            trimRight
        ) / 2,
        centerY
    );
}


// =====================================================
// INSIDE MARGIN MEASUREMENTS
// =====================================================

function drawMarginMeasurements(page) {

    var b =
        page.bounds;

    var mp =
        page.marginPreferences;


    var marginTop =
        b[0] +
        mp.top;


    var marginBottom =
        b[2] -
        mp.bottom;


    var marginLeft;
    var marginRight;


    if (
        page.side ==
        PageSideOptions.LEFT_HAND
    ) {

        marginLeft =
            b[1] +
            mp.right;

        marginRight =
            b[3] -
            mp.left;

    } else {

        marginLeft =
            b[1] +
            mp.left;

        marginRight =
            b[3] -
            mp.right;
    }


    var fixedCenterX =
        (
            b[1] +
            b[3]
        ) / 2;


    var fixedCenterY =
        (
            b[0] +
            b[2]
        ) / 2;


    // =================================================
    // INSIDE MARGIN WIDTH
    // =================================================

    var marginWidth =
        marginRight -
        marginLeft;


    if (
        marginWidth >
        0.01
    ) {

        var horizontalLine =
            page.graphicLines.add();


        horizontalLine.geometricBounds = [
            fixedCenterY,
            marginLeft,
            fixedCenterY,
            marginRight
        ];


        styleMeasurementLine(
            horizontalLine
        );


        var widthTF =
            createLabel(
                page,
                marginWidth
            );


        positionHorizontalValue(
            widthTF,
            fixedCenterX,
            fixedCenterY
        );
    }


    // =================================================
    // INSIDE MARGIN HEIGHT
    // =================================================

    var marginHeight =
        marginBottom -
        marginTop;


    if (
        marginHeight >
        0.01
    ) {

        var verticalLineX =
            fixedCenterX +
            VERTICAL_LINE_OFFSET;


        var verticalLine =
            page.graphicLines.add();


        verticalLine.geometricBounds = [
            marginTop,
            verticalLineX,
            marginBottom,
            verticalLineX
        ];


        styleMeasurementLine(
            verticalLine
        );


        var heightTF =
            createLabel(
                page,
                marginHeight
            );


        positionVerticalValue(
            heightTF,
            verticalLineX,
            fixedCenterY -
            INSIDE_HEIGHT_VALUE_UP
        );
    }
}


// =====================================================
// CHECK GENERATED ITEM
// =====================================================

function isGeneratedItem(item) {

    try {

        return (
            item.label ==
            LABEL
        );

    } catch (e) {

        return false;
    }
}


// =====================================================
// VERTICAL FRAME GAP
// =====================================================

function createVerticalGapMeasurement(
    page,
    x,
    y1,
    y2
) {

    var gap =
        Math.abs(
            y2 -
            y1
        );


    if (
        gap <=
        MIN_FRAME_GAP
    ) {
        return;
    }


    var line =
        page.graphicLines.add();


    line.geometricBounds = [
        y1,
        x,
        y2,
        x
    ];


    styleMeasurementLine(line);


    var tf =
        createLabel(
            page,
            gap
        );


    positionVerticalValue(
        tf,
        x,
        (
            y1 +
            y2
        ) / 2
    );
}


// =====================================================
// HORIZONTAL FRAME GAP
// =====================================================

function createHorizontalGapMeasurement(
    page,
    y,
    x1,
    x2
) {

    var gap =
        Math.abs(
            x2 -
            x1
        );


    if (
        gap <=
        MIN_FRAME_GAP
    ) {
        return;
    }


    var line =
        page.graphicLines.add();


    line.geometricBounds = [
        y,
        x1,
        y,
        x2
    ];


    styleMeasurementLine(line);


    var tf =
        createLabel(
            page,
            gap
        );


    positionHorizontalValue(
        tf,
        (
            x1 +
            x2
        ) / 2,
        y
    );
}


// =====================================================
// FRAME GAP MEASUREMENTS
// =====================================================

function drawFrameGapMeasurements(page) {

    var b =
        page.bounds;


    var mp =
        page.marginPreferences;


    var marginTop =
        b[0] +
        mp.top;


    var marginBottom =
        b[2] -
        mp.bottom;


    var marginLeft;
    var marginRight;


    if (
        page.side ==
        PageSideOptions.LEFT_HAND
    ) {

        marginLeft =
            b[1] +
            mp.right;

        marginRight =
            b[3] -
            mp.left;

    } else {

        marginLeft =
            b[1] +
            mp.left;

        marginRight =
            b[3] -
            mp.right;
    }


    var items =
        page.allPageItems;


    for (
        var i = 0;
        i < items.length;
        i++
    ) {

        var item =
            items[i];


        if (
            isGeneratedItem(item)
        ) {
            continue;
        }


        var gb;


        try {

            gb =
                item.geometricBounds;

        } catch (e) {

            continue;
        }


        if (
            !gb ||
            gb.length != 4
        ) {
            continue;
        }


        var top =
            gb[0];

        var left =
            gb[1];

        var bottom =
            gb[2];

        var right =
            gb[3];


        if (
            bottom <= top ||
            right <= left
        ) {
            continue;
        }


        // =================================================
        // TOP GUTTER
        // =================================================

        if (
            top >= b[0] &&
            bottom <= marginTop
        ) {

            var topX =
                (
                    left +
                    right
                ) / 2;


            createVerticalGapMeasurement(
                page,
                topX,
                b[0],
                top
            );


            createVerticalGapMeasurement(
                page,
                topX,
                bottom,
                marginTop
            );
        }


        // =================================================
        // BOTTOM GUTTER
        // =================================================

        if (
            top >= marginBottom &&
            bottom <= b[2]
        ) {

            var bottomX =
                (
                    left +
                    right
                ) / 2;


            createVerticalGapMeasurement(
                page,
                bottomX,
                marginBottom,
                top
            );


            createVerticalGapMeasurement(
                page,
                bottomX,
                bottom,
                b[2]
            );
        }


        // =================================================
        // LEFT GUTTER
        // =================================================

        if (
            left >= b[1] &&
            right <= marginLeft
        ) {

            var leftY =
                (
                    top +
                    bottom
                ) / 2;


            createHorizontalGapMeasurement(
                page,
                leftY,
                b[1],
                left
            );


            createHorizontalGapMeasurement(
                page,
                leftY,
                right,
                marginLeft
            );
        }


        // =================================================
        // RIGHT GUTTER
        // =================================================

        if (
            left >= marginRight &&
            right <= b[3]
        ) {

            var rightY =
                (
                    top +
                    bottom
                ) / 2;


            createHorizontalGapMeasurement(
                page,
                rightY,
                marginRight,
                left
            );


            createHorizontalGapMeasurement(
                page,
                rightY,
                right,
                b[3]
            );
        }
    }
}


// =====================================================
// PROCESS PAGE
// =====================================================

function processPage(page) {

    drawTrimRectangle(page);

    drawMarginRectangle(page);

    drawTopMeasurement(page);

    drawBottomMeasurement(page);

    drawLeftMeasurement(page);

    drawRightMeasurement(page);

    drawMarginMeasurements(page);

    drawFrameGapMeasurements(page);
}


// =====================================================
// MAIN
// =====================================================

try {

    // =================================================
    // SHOW UI
    // =================================================

    if (
        !showOptionsDialog()
    ) {

        app.scriptPreferences.measurementUnit =
            oldUnit;

        exit();
    }


    // =================================================
    // REMOVE OLD GENERATED ITEMS
    // =================================================

    var removed =
        removeOldItems();


    // =================================================
    // PROCESS ACTIVE SPREAD
    // =================================================

    var pages =
        activeSpread.pages;


    var processedPages =
        0;


    for (
        var i = 0;
        i < pages.length;
        i++
    ) {

        processPage(
            pages[i]
        );

        processedPages++;
    }


    // =================================================
    // RESTORE UNIT
    // =================================================

    app.scriptPreferences.measurementUnit =
        oldUnit;


    // =================================================
    // COMPLETE
    // =================================================

    alert(

        "Completed.\r\r" +

        "Text Style: " +

        (
            selectedParagraphStyle
                ? selectedParagraphStyle.name
                : "None"
        ) +

        "\r" +

        "Measurement Format: " +

        selectedMeasurementFormat +

        "\r" +

        "Value Accuracy: " +

        (
            selectedValueAccuracy ==
            "accurate"
                ? "Accurate"
                : "Normal"
        ) +

        "\r\r" +

        "Old items removed: " +

        removed +

        "\r" +

        "Pages processed: " +

        processedPages +

        "\r\r" +

        "Trim rectangle: 0.5 pt + LOCKED\r" +

        "Margin rectangle: 0.5 pt\r\r" +

        "All measurement lines:\r" +

        "Arrowheads at START + END\r\r" +

        "Vertical line → text frame: 6 pt\r" +

        "Horizontal line → text frame: 6 pt below\r\r" +

        "Inside Margin Width:\r" +

        "Value frame = 6 pt below line\r\r" +

        "Inside Margin Height:\r" +

        "Value frame = 6 pt right of line\r" +

        "Value = 100 pt UP\r\r" +

        "Frame Gaps:\r" +

        "Trim → Frame\r" +

        "Frame → Margin"

    );


} catch (err) {

    app.scriptPreferences.measurementUnit =
        oldUnit;


    alert(

        "Error " +
        err.number +
        ":\r\r" +
        err.message

    );
}
