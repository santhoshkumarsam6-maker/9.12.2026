var doc = app.activeDocument;

// Add new page
var page = doc.pages.add();

// Margin settings
var mp = page.marginPreferences;
var pageWidth = doc.documentPreferences.pageWidth;
var pageHeight = doc.documentPreferences.pageHeight;

// Margin boundaries
var top = mp.top;
var left = mp.left;
var right = pageWidth - mp.right;
var bottom = pageHeight - mp.bottom;

// Box size
var boxSize = 150; // 150 pt x 150 pt
var gap = 20;

// Start position
var x = left;
var y = top;

// Swatches
var swatches = doc.swatches;

for (var i = 0; i < swatches.length; i++) {

    var sw = swatches[i];

    // Skip default swatches
    if (sw.name == "None" || sw.name == "Paper" || sw.name == "Registration") continue;

    // Move to next row if outside margin
    if (x + boxSize > right) {
        x = left;
        y += boxSize + 40;
    }

    // Stop if bottom margin reached
    if (y + boxSize > bottom) break;

    // Create color frame
    var rect = page.rectangles.add();
    rect.geometricBounds = [y, x, y + boxSize, x + boxSize];
    rect.fillColor = sw;
    rect.strokeWeight = 0; // remove outer line

    // Create text frame for color name
    var txt = page.textFrames.add();
    txt.geometricBounds = [y + boxSize + 5, x, y + boxSize + 25, x + boxSize];
    txt.contents = sw.name;
    txt.texts[0].pointSize = 10;

    // Move to next column
    x += boxSize + gap;
}