using System;
using System.Reflection;
using System.Windows.Forms;
using System.IO;
class Smoke
{
    [STAThread]
    static void Main(string[] args)
    {
        var t = Assembly.LoadFrom("CIS-Assistant.exe").GetType("Q");
        var flags = BindingFlags.NonPublic | BindingFlags.Static | BindingFlags.Instance;
        var lang = t.GetNestedType("Choice", flags).GetField("index", flags);
        Console.WriteLine("Default: " + lang.GetValue(null));
        for (int i = 0; i < 9; i++)
        {
            lang.SetValue(null, i);
            using (var form = (Form)Activator.CreateInstance(t, true))
            {
                var boxes = (TextBox[])t.GetField("boxes", flags).GetValue(form);
                var ver = (ComboBox)t.GetField("ver", flags).GetValue(form);
                foreach (string v in new[] { "17.2.0", "17.4.0" })
                {
                    ver.SelectedItem = v;
                    if (ver.Text != v || !boxes[2].Text.Contains("SPB_" + v.Substring(0, 4)))
                        throw new Exception("version");
                    foreach (var ext in new[] { ".mdb", ".accdb" })
                    {
                        boxes[0].Text = @"C:\Samples\Parts Test" + ext;
                        var id = (string)t.GetMethod("databaseId", flags).Invoke(form, null);
                        if (id != "Parts Test")
                            throw new Exception("name");
                        if (v == "17.4.0" && File.Exists(@"C:\Cadence\SPB_17.4\tools\bin\Capture.exe"))
                        {
                            if (i == 1 && args.Length == 1)
                            {
                                var root = Path.GetFullPath(args[0]);
                                Directory.CreateDirectory(root);
                                var db = Path.Combine(root, "Parts Test" + ext);
                                t.GetMethod("create", flags).Invoke(null, new object[] { db });
                                boxes[0].Text = db;
                                var doc = (System.Xml.XmlDocument)t.GetMethod("make", flags)
                                              .Invoke(form, new object[] { db, boxes[2].Text, id, null });
                                if (doc.DocumentElement["DSNName"].InnerText != id)
                                    throw new Exception("DSN");
                                Console.WriteLine(ext + " -> " + id + " OK");
                            }
                            var method = t.GetMethod("profile", flags);
                            var path = (string)method.Invoke(form, new object[] { id });
                            if (Path.GetFileName(path) != "Parts Test.dbc" ||
                                path == (string)method.Invoke(form, new object[] { id }))
                                throw new Exception("profile");
                        }
                    }
                }
                Console.WriteLine(i + " " + form.Text);
            }
        }
    }
}