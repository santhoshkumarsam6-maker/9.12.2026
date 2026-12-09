// Ensure a document is open
if (app.documents.length > 0) {
    var doc = app.activeDocument;  // Access the active document

    // Loop through all the paragraphs in the document
    var paragraphs = doc.stories.everyItem().paragraphs.everyItem().getElements();
    var anchorFound = false;

    for (var i = 0; i < paragraphs.length; i++) {
        var paragraph = paragraphs[i];

        // Check if the paragraph starts with "Art."
        if (paragraph.contents.indexOf("Art.") === 0) {

            // Create a new anchor text frame to move the entire paragraph
            var anchorTextFrame = doc.textFrames.add();
            anchorTextFrame.contents = paragraph.contents;  // Move the entire paragraph content to the anchor frame

            // Apply the "MN" object style to the anchor text frame
            try {
                var objectStyle = doc.objectStyles.itemByName("MN"); // Use your style name here
                anchorTextFrame.applyObjectStyle(objectStyle);  // Apply the object style
            } catch (e) {
                alert("Error applying 'MN' object style: " + e.message);
            }

            // Position the new text frame to be anchored at the exact location of the original paragraph
            var insertionPoint = paragraph.insertionPoints[0];  // Get the first insertion point of the paragraph
            var anchoredObject = insertionPoint.insertionPoints[0].textFrames.add({  // Add a new frame at the insertion point
                anchor: anchorTextFrame,
                geometricBounds: [insertionPoint.baseline, insertionPoint.horizontalOffset, insertionPoint.baseline + 10, insertionPoint.horizontalOffset + 100] // Adjust the size as needed
            });

            // Remove the original paragraph from the document (cut it)
            paragraph.remove();

            // Mark that the anchor object was successfully created
            anchorFound = true;
        }
    }

    // If no paragraph starting with "Art." was found
    if (anchorFound) {
        alert("Anchor objects have been created for paragraphs starting with 'Art.' and 'MN' object style has been applied inline.");
    } else {
        alert("No paragraph starting with 'Art.' was found.");
    }
} else {
    alert("No document is open.");
}