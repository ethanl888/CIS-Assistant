using System;
using System.IO;
using System.Collections.Generic;
using System.Windows.Forms;
using System.Drawing;

partial class Q
{
    static readonly string[] languages = { "简体中文", "English", "繁體中文",   "Français",  "日本語",
                                           "Deutsch",  "हिन्दी",   "Tiếng Việt", "Nederlands" };
    static string pref
    {
        get {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "QiusuoCIS",
                                "language.txt");
        }
    }
    static class Choice
    {
        internal static int index = ReadLanguage();
    }
    static int language
    {
        get {
            return Choice.index;
        }
    }
    static int ReadLanguage()
    {
        try
        {
            int i = Array.IndexOf(languages, File.ReadAllText(pref));
            return i < 0 ? 1 : i;
        }
        catch (IOException)
        {
            return 1;
        }
        catch (UnauthorizedAccessException)
        {
            return 1;
        }
    }
    static Dictionary<string, string[]> translations;
    static string T(string id)
    {
        if (translations == null)
        {
            var data = new Dictionary<string, string[]>();
            using (var sr = new StreamReader(typeof(Q).Assembly.GetManifestResourceStream("languages")))
            {
                string line;
                while ((line = sr.ReadLine()) != null)
                {
                    var row = line.Split('|');
                    if (row.Length != languages.Length)
                        throw new InvalidDataException(line);
                    string key = row[0];
                    switch (key)
                    {
                    case "Switch":
                        row[0] = "重新加载助手？未保存的输入将丢失。";
                        break;
                    case "Intro":
                        row[0] = "核对 INI 和数据库。目录留空使用 Cadence 默认值。配置前请关闭 Capture。";
                        break;
                    case "InstallPrompt":
                        row[0] = "安装到当前用户目录并创建桌面快捷方式？";
                        break;
                    case "Warning":
                        row[0] = "请选择或输入数据库名。用户 DSN 将保存密码，同一用户的程序可读取。";
                        break;
                    }
                    data.Add(key, row);
                }
            }
            translations = data;
        }
        return translations[id][language];
    }
    static string E(string zh, string en)
    {
        return language == 0 || language == 2 ? zh : en;
    }
    static bool restart;
    void LanguageMenu()
    {
        var menu = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Bounds = new Rectangle(535, 62, 195, 30),
                                  AccessibleName = "Language" };
        menu.Items.AddRange(languages);
        menu.SelectedIndex = language;
        Controls.Add(menu);
        menu.BringToFront();
        menu.SelectionChangeCommitted += delegate
        {
            if (menu.SelectedIndex == language)
                return;
            if (MessageBox.Show(this, T("Switch"), title, MessageBoxButtons.OKCancel) != DialogResult.OK)
            {
                menu.SelectedIndex = language;
                return;
            }
            try
            {
                Directory.CreateDirectory(app);
                File.WriteAllText(pref, menu.Text);
                restart = true;
                Close();
            }
            catch (Exception e)
            {
                MessageBox.Show(e.Message);
                menu.SelectedIndex = language;
            }
        };
        Fit(this);
    }
    static void Fit(Control root)
    {
        foreach (Control c in root.Controls)
        {
            if (c is Label || c is Button || c is CheckBox)
            {
                float size = c.Font.Size;
                while (size > 7 &&
                       TextRenderer
                               .MeasureText(c.Text, c.Font,
                                            new Size(Math.Max(12, c.Width - (c is CheckBox ? 24 : 8)), 2000),
                                            TextFormatFlags.WordBreak)
                               .Height > c.Height - 3)
                {
                    size -= 0.5f;
                    c.Font = new Font(c.Font.FontFamily, size, c.Font.Style);
                }
            }
        }
    }
    static string Guide(string chinese)
    {
        if (language == 0)
            return chinese;
        return title + "  7.0\r\n\r\n" + T("Intro") + "\r\n\r\n" + T("Guide") +
               ("\r\n\r\nAccess: Parts.accdb / Parts.mdb → DSN: Parts → Parts.dbc\r\n\r\nMySQL  ·  ODBC ANSI x64  ·  " +
                "TLS\r\n") +
               T("Warning") + "\r\n\r\n" + T("向 AI 提需求") + "   Ctrl + Enter   →   " + T("再议") + " / " +
               T("确认执行") + " / " + T("取消");
    }
}
