# Which paragraph style does Find Format target when two styles share a name?
# Uses a hidden test document only; restores the user's find preferences.
import win32com.client
js = r'''
var out = [], d = null, ORIG = app.findGrepPreferences.properties;
try {
  d = app.documents.add(false);
  var g = d.paragraphStyleGroups.add({name: "Group"});
  var root = d.paragraphStyles.add({name: "Dup"});
  var grp = g.paragraphStyles.add({name: "Dup"});
  var tf = d.pages[0].textFrames.add({geometricBounds: [3, 3, 20, 40], contents: "keepme root\rkeepme group"});
  tf.parentStory.paragraphs[0].appliedParagraphStyle = root;
  tf.parentStory.paragraphs[1].appliedParagraphStyle = grp;
  function hits(label) {
    var r = d.findGrep(), t = [];
    for (var i = 0; i < r.length; i++) t.push(r[i].paragraphs[0].contents.replace(/\r/, ""));
    var ps = app.findGrepPreferences.appliedParagraphStyle;
    out.push(label + ": " + r.length + " [" + t.join("|") + "] pref=" + (typeof ps === "string" ? "string " + ps : ps.name + "@" + ps.parent.name));
  }
  app.findGrepPreferences = NothingEnum.NOTHING;
  app.findGrepPreferences.findWhat = "keepme";
  hits("text only");
  app.findGrepPreferences.appliedParagraphStyle = grp;
  hits("grouped object");
  var saved = app.findGrepPreferences.properties;
  app.findGrepPreferences = NothingEnum.NOTHING;
  for (var k in saved) if (k !== "parent" && k !== "properties") { try { app.findGrepPreferences[k] = saved[k]; } catch (e) {} }
  hits("after properties round trip");
  app.findGrepPreferences.appliedParagraphStyle = grp;
  var obj = app.findGrepPreferences.appliedParagraphStyle;
  app.findGrepPreferences = NothingEnum.NOTHING;
  app.findGrepPreferences.findWhat = "keepme";
  app.findGrepPreferences.appliedParagraphStyle = obj;
  hits("after direct read and write");
  app.findGrepPreferences.appliedParagraphStyle = root;
  hits("root object");
} catch (e) { out.push("ERR " + e.line + ": " + e.message); }
finally {
  try { if (d && d.isValid) d.close(SaveOptions.NO); } catch (e) {}
  try { app.findGrepPreferences = NothingEnum.NOTHING; } catch (e) {}
  for (var k2 in ORIG) if (k2 !== "parent" && k2 !== "properties") { try { app.findGrepPreferences[k2] = ORIG[k2]; } catch (e) {} }
}
out.join("\n") + "\ndocs=" + app.documents.length;
'''
a = win32com.client.Dispatch('InDesign.Application.2027')
chk = a.DoScript('var g = app.findGrepPreferences; String(g.appliedParagraphStyle) + "|" + String(g.appliedCharacterStyle);', 1246973031)
if chk != '|': raise SystemExit('A style is set in Find Format (%s). Clear it before running the probe.' % chk)
print(a.DoScript(js, 1246973031))
