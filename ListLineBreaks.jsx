// ListLineBreaks.jsx - list line breaks inside sentences before translation.
// Read-only: the document is not changed. Writes a CSV report and shows a summary.
// Linguist Coder - https://www.linguist-coder.com
// Tested: InDesign 2027 (22.0) on Windows.
#target indesign

(function () {
    if (app.documents.length === 0) { alert("Open a document first."); return; }
    var doc = app.activeDocument;

    var JA = "(?<=[\\x{3040}-\\x{30FF}\\x{4E00}-\\x{9FFF}])";
    var CHECKS = [
        ["Forced line break inside a sentence (Latin)", "(?<=[[:lower:],;])\\n(?=[[:lower:]])", false],
        ["Paragraph return inside a sentence (Latin)", "(?<=[[:lower:],;])\\r(?=[[:lower:]])", true],
        ["Forced line break after Japanese text", JA + "\\n", false],
        ["Paragraph return after Japanese text, no full stop", JA + "\\r", true],
        ["Any forced line break", "\\n"],
        ["Discretionary line break", "~k"]
    ];

    // Search everything, then put the user's options back.
    var o = app.findChangeGrepOptions;
    var saved = {
        includeFootnotes: o.includeFootnotes, includeHiddenLayers: o.includeHiddenLayers,
        includeLockedLayersForFind: o.includeLockedLayersForFind,
        includeLockedStoriesForFind: o.includeLockedStoriesForFind, includeMasterPages: o.includeMasterPages
    };
    // Keep the whole Find what side of the GREP tab (text and Find Format),
    // because the searches below clear it. Nothing is written here.
    var savedFind = {};
    var fp = app.findGrepPreferences.properties;
    for (var pk in fp) if (pk !== "parent" && pk !== "properties") savedFind[pk] = fp[pk];

    // InDesign gives back a Find Format style only as a name, so a style in a
    // style group can come back as another style with the same name.
    var styleSet = false;
    var STYLE_KEYS = ["appliedParagraphStyle", "appliedCharacterStyle"];
    for (var sk = 0; sk < STYLE_KEYS.length; sk++) {
        var sv = savedFind[STYLE_KEYS[sk]];
        if (sv && String(sv) !== "") styleSet = true;
    }
    if (styleSet && !confirm("Find Format contains a paragraph or character style. " +
            "The script clears Find Format to search and then tries to restore it. " +
            "If the style belongs to a style group, InDesign may restore a different style " +
            "with the same name, and your next Find/Change would search for that style.\n\nContinue?")) return;

    function pageOf(t) {
        try {
            var f = t.parentTextFrames;
            if (!f || f.length === 0) return "overset";
            var p = f[0].parentPage;
            return p ? p.name : "pasteboard";
        } catch (e) { return "?"; }
    }
    // Text on both sides of the break. A forced line break comes back from
    // .contents as an enumeration, not a string, so the break is marked by type.
    function context(t, isReturn) {
        try {
            var para = t.paragraphs[0];
            var s = para.contents, at = t.index - para.index;
            var before = s.substring(Math.max(0, at - 40), at);
            var after = s.substring(at + 1, at + 41);
            if (isReturn) {
                var next = para.parentStory.paragraphs.nextItem(para);
                after = next && next.isValid ? next.contents.substr(0, 40) : "";
            }
            var mark = isReturn ? "[PARAGRAPH RETURN]" : "[LINE BREAK]";
            return (before + mark + after).replace(/[\x00-\x1f\u2028\uFEFF]/g, " ").replace(/^ +| +$/g, "");
        } catch (e) { return ""; }
    }
    // Quote every cell. A cell that starts with = + - @ gets a leading apostrophe
    // so a spreadsheet does not read it as a formula.
    function csv(s) {
        s = String(s);
        if (/^[=+\-@]/.test(s)) s = "'" + s;
        return '"' + s.replace(/"/g, '""') + '"';
    }
    // Write everything back, then compare. A key is reported only if its value
    // still differs from what was saved (read-only keys follow the others).
    function same(x, y) {
        if (x === y) return true;
        if (x instanceof Array || y instanceof Array) {
            if (!(x instanceof Array && y instanceof Array) || x.length !== y.length) return false;
            for (var i = 0; i < x.length; i++) if (!same(x[i], y[i])) return false;
            return true;
        }
        if (typeof x !== typeof y) return false;
        try { if (x && y && x.id !== undefined && y.id !== undefined) return x.id === y.id; } catch (e) {}
        return String(x) === String(y);
    }
    function restore() {
        var failed = [], k;
        try { app.findGrepPreferences = NothingEnum.NOTHING; } catch (e) { failed.push("find preferences"); }
        for (k in savedFind) { try { app.findGrepPreferences[k] = savedFind[k]; } catch (e) {} }
        for (k in savedFind) {
            try { if (!same(app.findGrepPreferences[k], savedFind[k])) failed.push(k); } catch (e) { failed.push(k); }
        }
        for (k in saved) {
            try { o[k] = saved[k]; } catch (e) {}
            try { if (o[k] !== saved[k]) failed.push(k); } catch (e) { failed.push(k); }
        }
        return failed;
    }

    var rows = [["Check", "Page", "Text around the break"]];
    var summary = [];
    try {
        o.includeFootnotes = true; o.includeHiddenLayers = true; o.includeLockedLayersForFind = true;
        o.includeLockedStoriesForFind = true; o.includeMasterPages = true;
        for (var i = 0; i < CHECKS.length; i++) {
            app.findGrepPreferences = NothingEnum.NOTHING;
            app.findGrepPreferences.findWhat = CHECKS[i][1];
            var hits = doc.findGrep();
            summary.push(hits.length + "  " + CHECKS[i][0]);
            if (i >= 4) continue;   // the last two are counts only
            for (var k = 0; k < hits.length; k++) rows.push([CHECKS[i][0], pageOf(hits[k]), context(hits[k], CHECKS[i][2])]);
        }
    } catch (err) {
        var f1 = restore();
        alert("The search stopped: " + err.message + (f1.length ? "\nCould not restore: " + f1.join(", ") : ""));
        return;
    }
    var notRestored = restore();

    // Save the CSV next to the document (desktop if unsaved). Never overwrite:
    // add -2, -3 ... if a report with that name exists.
    var folder = Folder.desktop;
    try { if (doc.saved) folder = doc.filePath; } catch (e) {}
    var base = doc.name.replace(/\.indd$/i, "").replace(/[\\\/:*?"<>|]/g, "_").substr(0, 100) + "-line-breaks";
    var file = null, ok = false;
    try {
        file = File(folder + "/" + base + ".csv");
        for (var n = 2; file.exists; n++) file = File(folder + "/" + base + "-" + n + ".csv");
        file.encoding = "UTF-8";
        if (file.open("w")) {
            try {
                ok = file.write("\uFEFF");
                for (var r = 0; ok && r < rows.length; r++) {
                    var line = [];
                    for (var c = 0; c < rows[r].length; c++) line.push(csv(rows[r][c]));
                    ok = file.writeln(line.join(","));
                }
            } catch (e) { ok = false; }
            try { if (!file.close()) ok = false; } catch (e) { ok = false; }
        }
    } catch (e) { ok = false; }
    var where = file ? file.fsName : String(folder);

    alert("Line breaks in " + doc.name + "\n\n" + summary.join("\n") +
          "\n\nThe document was not changed." +
          (ok ? "\nReport: " + where : "\nThe report could not be saved, or is incomplete: " + where) +
          (notRestored.length ? "\nCould not restore these Find/Change settings: " + notRestored.join(", ") : ""));
})();
