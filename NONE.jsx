if (app.selection.length > 0) {
    var txt = app.selection[0].texts[0];

    txt.appliedCharacterStyle =
        app.activeDocument.characterStyles.itemByName("[None]");

    txt.clearOverrides(OverrideType.CHARACTER_ONLY);
}