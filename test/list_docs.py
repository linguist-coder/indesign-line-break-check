# Lists open documents; closes only the hidden test document this harness creates.
import sys, win32com.client
a = win32com.client.Dispatch('InDesign.Application.2027')
js = r'''
var r = [];
for (var i = app.documents.length - 1; i >= 0; i--) {
  var d = app.documents[i];
  r.push(d.name + " visible=" + d.visible);
  if (CLOSE && d.name === "linebreak-test.indd" && !d.visible) { d.close(SaveOptions.NO); r.push("  closed"); }
}
r.join("\n") + "\nn=" + app.documents.length;
'''
print(a.DoScript(('var CLOSE = %s;' % ('true' if '--close' in sys.argv else 'false')) + js, 1246973031))
