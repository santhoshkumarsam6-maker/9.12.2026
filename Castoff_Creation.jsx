// ===============================
// InDesign Chapter Table Generator
// Columns: Chapters | Pages | Blank | Total
// Font: Minion Pro, 11 pt
// Header and total bold, FM normal
// Last three columns center-aligned
// ===============================

// ===== HELPER: Roman numerals =====
function toRoman(num){
    var roman=["M","CM","D","CD","C","XC","L","XL","X","IX","V","IV","I"];
    var val=[1000,900,500,400,100,90,50,40,10,9,5,4,1];
    var str="";
    for(var i=0;i<val.length;i++){
        while(num>=val[i]){
            num-=val[i];
            str+=roman[i];
        }
    }
    return str.toLowerCase();
}

// ===== Select InDesign file =====
var file = File.openDialog("Select an InDesign file", "*.indd");
if(!file) exit();
var srcDoc = app.open(file);

// ===== Style selection dialog =====
var styleNames=[];
for(var i=0;i<srcDoc.paragraphStyles.length;i++) styleNames.push(srcDoc.paragraphStyles[i].name);

var dlg = new Window("dialog","Select Chapter Styles");
dlg.orientation="column";
dlg.alignChildren="left";
dlg.add("statictext",undefined,"Choose Chapter Paragraph Styles (leave optional styles as '--None--'):");

var dropdowns=[];
var totalStyleTabs = 4;   // Style 1 + 3 optional styles

for(var i=0;i<totalStyleTabs;i++){
    var group=dlg.add("group");
    group.add("statictext",undefined,"Style "+(i+1)+":");

    var listItems=[];
    if(i===0){
        // First style is required
        listItems=styleNames;
    }else{
        // Remaining styles are optional
        listItems.push("--None--");
        for(var j=0;j<styleNames.length;j++){
            listItems.push(styleNames[j]);
        }
    }

    dropdowns[i]=group.add("dropdownlist",undefined,listItems);
    dropdowns[i].selection=0;
}
// Buttons
var btns=dlg.add("group");
btns.add("button",undefined,"OK");
btns.add("button",undefined,"Cancel");
if(dlg.show()!=1) exit();

// ===== Collect selected styles =====
var selectedStyles=[];
for(var i=0;i<dropdowns.length;i++){
    var sel=dropdowns[i].selection;
    if(sel && sel.text!=="--None--") selectedStyles.push(sel.text);
}
if(selectedStyles.length===0){
    alert("You must select at least the first style.");
    exit();
}

// ===== Find chapter paragraphs =====
var chapterParas=[];
for(var s=0;s<srcDoc.stories.length;s++){
    var paras=srcDoc.stories[s].paragraphs;
    for(var p=0;p<paras.length;p++){
        if(!paras[p].parentTextFrames.length) continue;
        var paraStyleName=paras[p].appliedParagraphStyle.name;
        for(var k=0;k<selectedStyles.length;k++){
            if(paraStyleName===selectedStyles[k]){
                chapterParas.push(paras[p]);
                break;
            }
        }
    }
}
if(chapterParas.length===0){
    alert("No paragraphs found with selected styles.");
    exit();
}

// ===== Sort by page =====
chapterParas.sort(function(a,b){
    var aPage=a.parentTextFrames[0].parentPage ? a.parentTextFrames[0].parentPage.documentOffset : 0;
    var bPage=b.parentTextFrames[0].parentPage ? b.parentTextFrames[0].parentPage.documentOffset : 0;
    return aPage-bPage;
});

// ===== Create new document =====
var newDoc=app.documents.add();
var page=newDoc.pages[0];
var mp=page.marginPreferences;
var pageW=newDoc.documentPreferences.pageWidth;
var pageH=newDoc.documentPreferences.pageHeight;

var tf=page.textFrames.add();
tf.geometricBounds=[mp.top,mp.left,pageH-mp.bottom,pageW-mp.right];
var frameWidth=tf.geometricBounds[3]-tf.geometricBounds[1];

// ===== Create table with exact rows =====
var rows=1 + 1 + chapterParas.length + 1; // header + FM + chapters + total
var cols=4;
var table=tf.insertionPoints[0].tables.add({bodyRowCount:rows,columnCount:cols});

// Column widths
var colFactors=[0.45,0.2,0.15,0.2];
for(var c=0;c<cols;c++) table.columns[c].width=frameWidth*colFactors[c];

// ===== Table headers =====
table.rows[0].cells[0].contents="Chapters";
table.rows[0].cells[1].contents="Pages";
table.rows[0].cells[2].contents="Blank";
table.rows[0].cells[3].contents="Total";

// ===== Add FM row (row 1) =====
var firstChapterPageIndex=chapterParas[0].parentTextFrames[0].parentPage.documentOffset;
var fmBlank=0;
for(var pg=0;pg<firstChapterPageIndex;pg++){
    if(srcDoc.pages[pg].textFrames.length===0 && srcDoc.pages[pg].allGraphics.length===0) fmBlank++;
}
var fmTotal=firstChapterPageIndex;

var fmRow=table.rows[1];
fmRow.cells[0].contents="FM";
fmRow.cells[1].contents=firstChapterPageIndex>0 ? toRoman(1)+"–"+toRoman(fmTotal) : "";
fmRow.cells[2].contents=fmBlank.toString();
fmRow.cells[3].contents=fmTotal.toString();

// ===== Fill chapter rows =====
var chapterStartRow=2;
var totalBlank=fmBlank;
var totalPages=fmTotal;

for(var i=0;i<chapterParas.length;i++){
    var rowIndex=chapterStartRow+i;
    var para=chapterParas[i];
    if(!para.parentTextFrames.length) continue;

    var startPage=para.parentTextFrames[0].parentPage;
    var startIndex=startPage.documentOffset;
    var startName=startPage.name;

    var endIndex;
    if(i<chapterParas.length-1 && chapterParas[i+1].parentTextFrames.length>0){
        endIndex=chapterParas[i+1].parentTextFrames[0].parentPage.documentOffset-1;
    } else endIndex=srcDoc.pages.length-1;

    var chapterPages=endIndex-startIndex+1;
    totalPages+=chapterPages;

    var blankPages=0;
    for(var pg=startIndex;pg<=endIndex;pg++){
        if(srcDoc.pages[pg].textFrames.length===0 && srcDoc.pages[pg].allGraphics.length===0) blankPages++;
    }
    totalBlank+=blankPages;

    var endName=srcDoc.pages[endIndex].name;
    var pageRange=startName===endName ? startName : startName+"–"+endName;

    table.rows[rowIndex].cells[0].contents=para.contents.replace(/\r/g,"");
    table.rows[rowIndex].cells[1].contents=pageRange;
    table.rows[rowIndex].cells[2].contents=blankPages.toString();
    table.rows[rowIndex].cells[3].contents=chapterPages.toString();
}

// ===== Add total row =====
var lastRow=table.rows[table.rows.length-1];
lastRow.cells[0].contents="Total";
lastRow.cells[1].contents="";
lastRow.cells[2].contents=totalBlank.toString();
lastRow.cells[3].contents=totalPages.toString();

// ===== Apply font and alignment =====
for(var r=0;r<table.rows.length;r++){
    for(var c=0;c<cols;c++){
        var cellText=table.rows[r].cells[c].texts[0];
        try{
            cellText.appliedFont=app.fonts.item("Minion Pro");
            cellText.pointSize=12;

            // Alignment: Chapter left, last three columns center
            if(c===0){
                cellText.justification=Justification.LEFT_ALIGN;
            } else {
                cellText.justification=Justification.CENTER_ALIGN;
            }

            // Bold header (row 0) and total (last row) only
            if(r===0 || r===table.rows.length-1){
                if(app.fonts.item("Minion Pro\tBold").isValid) cellText.fontStyle="Bold";
            } else {
                // FM row and chapter rows normal
                cellText.fontStyle="Regular";
            }
        }catch(e){}
    }
}

alert("✅ Chapter table created: FM normal, digits centered, Minion Pro 12 pt, header and total bold.");