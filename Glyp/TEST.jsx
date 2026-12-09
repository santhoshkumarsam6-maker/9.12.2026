if (app.documents.length > 0) {
    var doc = app.activeDocument;
    var page = app.activeWindow.activePage; // Targets the currently visible page


    var pageBounds = page.bounds;
    var margins = page.marginPreferences;
	var top = pageBounds[0]+margins.top
	var bottom = pageBounds[2]-margins.bottom

if (page.side === PageSideOptions.LEFT_HAND) {
  left = pageBounds[1] + margins.right;  // Outside margin on left page
        right = pageBounds[3] - margins.left;  // Inside (spine) margin on left page
    } else {
        left = pageBounds[1] + margins.left;   // Inside (or standard left) margin
        right = pageBounds[3] - margins.right; // Outside (or standard right) margin
}
   var textFrame = page.textFrames.add({
        geometricBounds: [top, left, bottom, right],
        contents: " link to other frame yts"
    });

} else {
    alert("Please open a document first.");
}
