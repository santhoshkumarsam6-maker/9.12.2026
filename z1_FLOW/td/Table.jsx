var cells = app.selection[0].cells;

for (var i = 0; i < cells.length; i++) {
    var para = cells[i].paragraphs[0];

    // Decimal tab at 20 pt
    para.tabStops.add(20, 2);
}
