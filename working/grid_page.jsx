#target "InDesign"

if(app.documents.length==0){
    alert("Open a document first.");
    exit();
}

var doc = app.activeDocument;
var spread = app.activeWindow.activeSpread;

if(!(spread instanceof MasterSpread)){
    alert("Open a Master Spread.");
    exit();
}

var pageWidth  = doc.documentPreferences.pageWidth;
var pageHeight = doc.documentPreferences.pageHeight;

var black = doc.swatches.itemByName("Black");
var none  = doc.swatches.itemByName("None");

// FORMAT VALUE (POINTS → PICAS)
function formatValue(v){
    var picas = v / 12; // 1 pica = 12 points
    return (parseFloat(picas.toFixed(3)).toString()) + " p";
}

// CLEAR OLD
function clearAll(page){
    var items = page.pageItems;
    for(var i = items.length-1; i >= 0; i--){
        try{
            if(items[i].label=="DIM" || items[i].label=="DIM_MAIN" || items[i].label=="TRIM" || items[i].label=="MARGIN"){
                items[i].remove();
            }
        }catch(e){}
    }
}

// DRAW FRAME
function drawFrame(page,bounds,label){
    var r = page.rectangles.add();
    r.geometricBounds = bounds;
    r.strokeWeight = 1; // UPDATED
    r.strokeColor = black;
    r.fillColor = none;
    r.label = label;
    return r;
}

// DRAW DIM
function drawDim(page,y1,x1,y2,x2,value,isVertical){

    // prevent zero-length issues
    if(y1 == y2) y2 += 0.01;
    if(x1 == x2) x2 += 0.01;

    var line = page.graphicLines.add();
    line.geometricBounds=[y1,x1,y2,x2];
    line.strokeWeight=1; // UPDATED
    line.strokeColor=black;

    var cx=(x1+x2)/2;
    var cy=(y1+y2)/2;

    var tf = page.textFrames.add();
    tf.contents = formatValue(value);

    var t=tf.parentStory.texts[0];
    try{
        t.appliedFont = app.fonts.itemByName("Minion Pro\tRegular");
    }catch(e){}
    t.pointSize=10;

    tf.textFramePreferences.autoSizingReferencePoint = AutoSizingReferenceEnum.CENTER_POINT;
    tf.textFramePreferences.autoSizingType = AutoSizingTypeEnum.HEIGHT_AND_WIDTH;

    if(isVertical){
        var offset = 30;
        tf.rotationAngle = 90;
        tf.geometricBounds=[cy-20, cx-offset, cy+20, cx-offset+40];
    }else{
        tf.geometricBounds=[cy-15, cx-40, cy+15, cx+40];
    }

    tf.strokeWeight = 0;
    tf.strokeColor = "None";

    var grp = page.groups.add([line, tf]);
    grp.label = "DIM";

    return grp;
}

// MAIN
for(var i=0;i<spread.pages.length;i++){

    var page = spread.pages[i];

    clearAll(page);

    var m = page.marginPreferences;

    var top = m.top;
    var bottom = m.bottom;

    var inside = (page.side==PageSideOptions.LEFT_HAND)? m.right : m.left;
    var outside = (page.side==PageSideOptions.LEFT_HAND)? m.left : m.right;

    var marginW = pageWidth - inside - outside;
    var marginH = pageHeight - top - bottom;

    var centerX = inside + (marginW/2);
    var centerY = top + (marginH/2);

    var allItems = [];

    // TRIM
    allItems.push(drawFrame(page,[0,0,pageHeight,pageWidth],"TRIM"));

    // MARGIN
    allItems.push(drawFrame(page,[top,inside,pageHeight-bottom,pageWidth-outside],"MARGIN"));

    // DIMENSIONS
    allItems.push(drawDim(page,0,pageWidth/2,top,pageWidth/2,top,false));
    allItems.push(drawDim(page,pageHeight-bottom,pageWidth/2,pageHeight,pageWidth/2,bottom,false));
    allItems.push(drawDim(page,pageHeight/2,0,pageHeight/2,inside,inside,false));
    allItems.push(drawDim(page,pageHeight/2,pageWidth-outside,pageHeight/2,pageWidth,outside,false));
    allItems.push(drawDim(page,centerY,inside,centerY,pageWidth-outside,marginW,false));
    allItems.push(drawDim(page,top,centerX,pageHeight-bottom,centerX,marginH,true));

    // FINAL SINGLE GROUP
    var finalGroup = page.groups.add(allItems);
    finalGroup.label = "DIM_MAIN";
}

alert("All elements grouped together.");