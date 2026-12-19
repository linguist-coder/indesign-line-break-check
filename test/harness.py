# Runs ListLineBreaks.jsx against a hidden test document (never the user's active document).
import os, re, sys, win32com.client
HERE = os.path.dirname(os.path.abspath(__file__))
SRC = open(os.path.join(HERE, '..', 'ListLineBreaks.jsx'), encoding='ascii').read()
OUT = os.path.join(HERE, 'out').replace('\\', '/'); os.makedirs(OUT, exist_ok=True)

setup = r'''
var RESULT = "", TESTDOC = null, DUP = null;
var ORIG_O = app.findChangeGrepOptions.properties, ORIG_F = app.findGrepPreferences.properties;
try {
TESTDOC = app.documents.add(false);
TESTDOC.viewPreferences.horizontalMeasurementUnits = MeasurementUnits.POINTS; TESTDOC.viewPreferences.verticalMeasurementUnits = MeasurementUnits.POINTS;
function setFLB(story) { var c = story.contents; if (c.indexOf("|") < 0) return; story.contents = c.replace(/\|/g, "\n"); return;
  app.findTextPreferences = NothingEnum.NOTHING; app.changeTextPreferences = NothingEnum.NOTHING;
  app.findTextPreferences.findWhat = "|"; app.changeTextPreferences.changeTo = "^n"; story.changeText();
  app.findTextPreferences = NothingEnum.NOTHING; app.changeTextPreferences = NothingEnum.NOTHING;
}
var pg = TESTDOC.pages[0];
var a = pg.textFrames.add({geometricBounds: [40, 40, 300, 560]});
a.contents = "From the heart of the Alps|to the rest of the world\rPress the button.|The lamp turns green.\rRemove the cover and check that the\rfilter is seated correctly.\rLinguist Coder|1-2-3 Example Street|Tokyo\r\u96fb\u6e90\u30dc\u30bf\u30f3\u3092|\u4e09\u79d2\u9593\u62bc\u3057\u307e\u3059\u3002";
setFLB(a.parentStory);
var st0 = a.parentStory;
var fnote = st0.paragraphs[0].insertionPoints[-2].footnotes.add();
fnote.texts[0].insertionPoints[-1].contents = "Footnote with a\nbreak inside";
var tb = st0.insertionPoints[-1].tables.add({bodyRowCount: 1, columnCount: 2});
tb.cells[0].contents = "Table cell with a\nbreak inside"; tb.cells[1].contents = "OK";
var locked = pg.textFrames.add({geometricBounds: [320, 40, 360, 560], contents: "Locked story with a|break inside"});
setFLB(locked.parentStory); locked.locked = true;
var m = TESTDOC.masterSpreads[0].pages[0].textFrames.add({geometricBounds: [740, 40, 770, 560], contents: "Parent page footer with a|break inside"});
setFLB(m.parentStory);
var ov = pg.textFrames.add({geometricBounds: [440, 40, 452, 100], contents: "Overset text that keeps going and going and going with a|break inside"});
setFLB(ov.parentStory);
var pb = pg.textFrames.add({geometricBounds: [40, -300, 100, -40], contents: "Pasteboard note with a|break inside"});
setFLB(pb.parentStory);
var lay = TESTDOC.layers.add({name: "Hidden"});
var hid = pg.textFrames.add(lay, undefined, undefined, {geometricBounds: [380, 40, 420, 560], contents: "Hidden layer with a|break inside"});
setFLB(hid.parentStory); lay.visible = false;
app.findChangeGrepOptions.includeHiddenLayers = false; app.findChangeGrepOptions.includeMasterPages = false;
app.findChangeGrepOptions.includeLockedStoriesForFind = false;
app.findChangeGrepOptions.includeLockedLayersForFind = false; app.findChangeGrepOptions.includeFootnotes = false;
var GRP = TESTDOC.paragraphStyleGroups.add({name: "Group"}); var ROOTDUP = TESTDOC.paragraphStyles.add({name: "Dup"}); DUP = GRP.paragraphStyles.add({name: "Dup"});
var sf = pg.textFrames.add(TESTDOC.layers.lastItem(), undefined, undefined, {geometricBounds: [460, 40, 520, 560], contents: "keepme root\rkeepme group"});
sf.parentStory.paragraphs[0].appliedParagraphStyle = ROOTDUP; sf.parentStory.paragraphs[1].appliedParagraphStyle = DUP;
app.findGrepPreferences = NothingEnum.NOTHING; app.findGrepPreferences.findWhat = "keepme"; app.findGrepPreferences.pointSize = 13; app.findGrepPreferences.fontStyle = "Bold";
if (SET_STYLE) { app.findGrepPreferences.pointSize = NothingEnum.NOTHING; app.findGrepPreferences.fontStyle = NothingEnum.NOTHING; app.findGrepPreferences.appliedParagraphStyle = DUP; }
TESTDOC.save(File("%s/linebreak-test.indd"));
''' % OUT

body = SRC.replace('#target indesign', '')
body = body.replace('if (app.documents.length === 0) { alert("Open a document first."); return; }', '')
body = body.replace('var doc = app.activeDocument;', 'var doc = TESTDOC;')
body = body.replace('alert("Line breaks in "', 'RESULT = ("Line breaks in "')
assert 'TESTDOC' in body and 'RESULT = (' in body

tail = r'''
var o = app.findChangeGrepOptions, g = app.findGrepPreferences;
var hitTxt = []; if (SET_STYLE) { var rr = TESTDOC.findGrep(); for (var q = 0; q < rr.length; q++) hitTxt.push(rr[q].paragraphs[0].contents.replace(/\r/, "")); }
RESULT += "\n--modified=" + TESTDOC.modified + " options=" + [o.includeFootnotes, o.includeHiddenLayers, o.includeLockedLayersForFind, o.includeLockedStoriesForFind, o.includeMasterPages].join(",") + " find=" + g.findWhat + " size=" + g.pointSize + " style=" + g.fontStyle + (SET_STYLE ? " style search finds=[" + hitTxt.join("|") + "]" : "");
'''
cleanup = r'''
} catch (err) { RESULT += "\nERR line " + err.line + ": " + err.message; }
finally {
  try { app.findGrepPreferences = NothingEnum.NOTHING; } catch (e) {}
  try { if (TESTDOC && TESTDOC.isValid) TESTDOC.close(SaveOptions.NO); } catch (e) {}
  for (var ok1 in ORIG_O) { try { app.findChangeGrepOptions[ok1] = ORIG_O[ok1]; } catch (e) {} }
  for (var ok2 in ORIG_F) { if (ok2 !== 'parent' && ok2 !== 'properties') { try { app.findGrepPreferences[ok2] = ORIG_F[ok2]; } catch (e) {} } }
}
RESULT;
'''

a = win32com.client.Dispatch('InDesign.Application.2027')
# refuse to run if the operator has a style in Find Format: the cleanup could not restore it exactly
chk = a.DoScript('var g = app.findGrepPreferences; String(g.appliedParagraphStyle) + "|" + String(g.appliedCharacterStyle);', 1246973031)
if chk != '|': raise SystemExit('A style is set in Find Format (%s). Clear it before running the test.' % chk)
for f in os.listdir(OUT):
    if f.startswith('linebreak-test-line-breaks') and f.endswith('.csv'): os.remove(os.path.join(OUT, f))
open(os.path.join(OUT, 'linebreak-test-line-breaks.csv'), 'w').write('seed')
print(a.DoScript('var SET_STYLE = false;' + setup + body + tail + cleanup, 1246973031))
print('docs', a.Documents.Count)
assert open(os.path.join(OUT, 'linebreak-test-line-breaks.csv')).read() == 'seed', 'existing report overwritten'
print(open(os.path.join(OUT, 'linebreak-test-line-breaks-2.csv'), encoding='utf-8-sig').read())
# induced failure: the third search throws
fail = body.replace('var hits = doc.findGrep();', 'if (i === 2) throw new Error("induced"); var hits = doc.findGrep();')
fail = fail.replace('alert("The search stopped: "', 'RESULT = ("The search stopped: "')
assert fail != body
print('--- induced failure ---')
print(a.DoScript('var SET_STYLE = false;' + setup + fail + tail + cleanup, 1246973031))
print('csv files', sorted(f for f in os.listdir(OUT) if f.endswith('.csv')))
print('docs', a.Documents.Count)
# a grouped paragraph style in Find Format, and the user answers No to the warning
no = body.replace('if (styleSet && !confirm(', 'if (styleSet && (RESULT = "asked: no") && true) return; if (false && !confirm(')
assert no != body
before = sorted(f for f in os.listdir(OUT) if f.endswith('.csv'))
print('--- grouped style, answer No ---')
print(a.DoScript('var SET_STYLE = true;' + setup + no + tail + cleanup, 1246973031))
print('new csv', sorted(f for f in os.listdir(OUT) if f.endswith('.csv')) != before)
print('docs', a.Documents.Count)
