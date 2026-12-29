using System;
using System.IO;
using System.Linq;
using System.Xml;
using System.Drawing;
using System.Text;
using System.Data;
using System.Data.OleDb;
using System.Data.Odbc;
using System.Diagnostics;
using System.Windows.Forms;
using Microsoft.Win32;
using System.Runtime.InteropServices;
using System.Collections.Generic;
partial class Q : Form
{
    static string title
    {
        get {
            return T("CIS配置助手");
        }
    }
    const string driver = "Microsoft Access Driver (*.mdb, *.accdb)", reg = @"Software\ODBC\ODBC.INI\";
    static string app = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                                     "QiusuoCIS"),
                  exe = Path.Combine(app, "Qiusuo.exe"),
                  lnk = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory),
                                     "CIS配置助手.lnk");
    static string home =
        Path.Combine(Environment.GetEnvironmentVariable("HOME") ?? @"C:\Cadence\SPB_Data", @"cdssetup\OrCAD_Capture");
    static void install()
    {
        if (MessageBox.Show(T("InstallPrompt") + "\n" + app, title, MessageBoxButtons.OKCancel) != DialogResult.OK)
            return;
        Directory.CreateDirectory(app);
        File.Copy(Application.ExecutablePath, exe, true);
        dynamic shell = Activator.CreateInstance(Type.GetTypeFromProgID("WScript.Shell"));
        dynamic link = shell.CreateShortcut(lnk);
        link.TargetPath = exe;
        link.WorkingDirectory = app;
        link.IconLocation = exe + ",0";
        link.Save();
        string old = Path.Combine(Path.GetDirectoryName(lnk), "求索 · CIS 配置助手.lnk");
        if (File.Exists(old) && shell.CreateShortcut(old).TargetPath == exe)
            File.Delete(old);
        using (var k =
                   Registry.CurrentUser.CreateSubKey(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\QiusuoCIS"))
        {
            k.SetValue("DisplayName", title);
            k.SetValue("DisplayIcon", exe);
            k.SetValue("UninstallString", "\"" + exe + "\" /remove");
        }
        Process.Start(exe);
    }
    static void remove()
    {
        if (MessageBox.Show(E("卸载CIS配置助手？数据库、数据源和 Capture 配置将保留。",
                              "Uninstall CIS Assistant? Databases, DSNs and Capture settings will remain."),
                            title, MessageBoxButtons.YesNo) != DialogResult.Yes)
            return;
        File.Delete(apiFile);
        File.Delete(lnk);
        Registry.CurrentUser.DeleteSubKeyTree(@"Software\Microsoft\Windows\CurrentVersion\Uninstall\QiusuoCIS", false);
        File.Move(exe, Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".tmp"));
    }
    TextBox[] boxes = new TextBox[6];
    ComboBox ver = new ComboBox();
    Label state = new Label();
    T put<T>(T c, int x, int y, int w, int h, string s)
        where T : Control
    {
        c.SetBounds(x, y, w, h);
        c.Text = s;
        Controls.Add(c);
        return c;
    }
    Button btn(int x, int y, int w, string s, Action a)
    {
        var b = put(new Button(), x, y, w, 34, s);
        b.FlatStyle = FlatStyle.Flat;
        b.ForeColor = Color.FromArgb(30, 67, 76);
        b.Click += delegate
        {
            try
            {
                UseWaitCursor = true;
                a();
            }
            catch (Exception e)
            {
                MessageBox.Show(e.Message, title);
            }
            finally
            {
                UseWaitCursor = false;
            }
        };
        return b;
    }
    Dictionary<string, int> settings = new Dictionary<string, int>();
    static int preset(string s)
    {
        return System.Text.RegularExpressions.Regex.IsMatch(
                   s, @"(?i)ic$|^ic|chip|芯片|集成电路|processor|memory|mcu|cpu|微控制器")
                   ? 1
                   : 0;
    }
    void choose()
    {
        string report;
        var x = make(selected(), val(2), "Check", out report);
        using (var f = new Form { Text = T("原理图显示项"), Font = Font, ClientSize = new Size(620, 465),
                                  StartPosition = FormStartPosition.CenterParent })
        {
            var grid = new DataGridView {
                Dock = DockStyle.Top,          Height = 305,
                RowHeadersVisible = false,     AllowUserToAddRows = false,
                AllowUserToDeleteRows = false, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                BackgroundColor = Color.White
            };
            grid.Columns.Add("table", T("元件表"));
            grid.Columns[0].ReadOnly = true;
            var col = new DataGridViewComboBoxColumn { HeaderText = T("原理图显示"), FlatStyle = FlatStyle.Flat };
            col.Items.AddRange(T("值 / 阻值（Value）"), T("料号（Part Number）"), T("值和料号"), T("都隐藏"),
                               T("沿用符号库"));
            grid.Columns.Add(col);
            foreach (XmlElement t in x.DocumentElement.SelectNodes("DbTableCfg"))
            {
                string n = t["TableName"].InnerText;
                grid.Rows.Add(n, col.Items[settings.ContainsKey(n) ? settings[n] : preset(n)]);
            }
            var log = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                                    Text = report.Replace("\n", "\r\n"), Bounds = new Rectangle(10, 312, 600, 95) };
            var save = new Button { Text = T("确认选择"), Bounds = new Rectangle(466, 418, 144, 36),
                                    DialogResult = DialogResult.OK };
            f.Controls.AddRange(new Control[] { grid, log, save });
            Fit(f);
            if (f.ShowDialog(this) == DialogResult.OK)
            {
                grid.EndEdit();
                foreach (DataGridViewRow row in grid.Rows)
                    settings[(string)row.Cells[0].Value] = col.Items.IndexOf(row.Cells[1].Value);
                state.Text = E("已选择 ", "Selected ") + settings.Count +
                             E(" 张表的显示方式。点击一键配置后写入 DBC。", " tables. Configure CIS to write the DBC.");
            }
        }
    }
    void help()
    {
        using (var f = new Form { Text = T("帮助   F1"), ClientSize = new Size(690, 525),
                                  StartPosition = FormStartPosition.CenterParent })
        {
            using (var reader = new StreamReader(typeof(Q).Assembly.GetManifestResourceStream("help")))
            {
                var box = new TextBox { Dock = DockStyle.Fill,
                                        Multiline = true,
                                        ReadOnly = true,
                                        Font = Font,
                                        BackColor = Color.White,
                                        ScrollBars = ScrollBars.Vertical,
                                        Text = Guide(reader.ReadToEnd()).Replace("\r", "").Replace("\n", "\r\n") };
                box.Select(0, 0);
                f.Controls.Add(box);
                Fit(f);
                f.ShowDialog(this);
            }
        }
    }
    ComboBox source = new ComboBox(), dsn = new ComboBox();
    TextBox hex = new TextBox();
    bool mysql
    {
        get {
            return source.SelectedIndex == 1;
        }
    }
    bool reuse
    {
        get {
            return source.SelectedIndex >= 2;
        }
    }
    class My
    {
        public string Host = "localhost", Port = "3306", Database = "", User = "", Password = "";
        public string Label
        {
            get {
                return Host + ":" + Port + " / " + Database + " / " + User;
            }
        }
        public void validate()
        {
            Host = Host.Trim();
            Port = Port.Trim();
            Database = Database.Trim();
            User = User.Trim();
            var pieces = Host.Split(':');
            if (pieces.Length == 2)
            {
                Host = pieces[0];
                Port = pieces[1];
            }
            int n;
            if (Uri.CheckHostName(Host) == UriHostNameType.Unknown || !Int32.TryParse(Port, out n) || n < 1 ||
                n > 65535 || Database.Length == 0 || User.Length == 0 ||
                new[] { Host, Database, User }.Any(v => v.IndexOfAny(new[] { '\r', '\n', '\0', ';' }) >= 0))
                throw new Exception(E("请检查主机、端口 (1–65535)、数据库和用户名。",
                                      "Check host, port (1–65535), database and user."));
            Port = n.ToString();
        }
        public static string Driver()
        {
            using (var k = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\ODBC\ODBCINST.INI\ODBC Drivers"))
            {
                var names = k == null ? new string[0] : k.GetValueNames();
                var name = names.Where(v => v.StartsWith("MySQL ODBC ", StringComparison.OrdinalIgnoreCase))
                               .Where(v => v.Contains("ANSI"))
                               .OrderByDescending(v => v)
                               .FirstOrDefault();
                if (name == null)
                    throw new Exception(
                        E("未检测到 64 位 MySQL Connector/ODBC ANSI，请点 MySQL 设置中的「官方驱动」安装并重试。",
                          "Install the 64-bit MySQL ANSI ODBC driver."));
                return name;
            }
        }
        public string connection(string driverName, string dataSource)
        {
            validate();
            var b = new OdbcConnectionStringBuilder();
            if (dataSource == null)
            {
                b.Driver = driverName;
                b["SERVER"] = Host;
                b["PORT"] = Port;
                b["DATABASE"] = Database;
            }
            else
                b.Dsn = dataSource;
            b["CHARSET"] = "utf8mb4";
            b["UID"] = User;
            b["PWD"] = Password;
            b["SSLMODE"] = "REQUIRED";
            b["CONNECT_TIMEOUT"] = "8";
            return b.ConnectionString;
        }

        public string dsn()
        {
            validate();
            return validName(Database);
        }
        public static string validName(string n)
        {
            if (String.IsNullOrWhiteSpace(n) || n != n.Trim())
                throw new Exception("Invalid DSN name.");
            if (n.Length > 32 || n.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 ||
                n.IndexOfAny("[]{}(),;?*=!@".ToCharArray()) >= 0 || n.EndsWith(".") || n == "." || n == ".." ||
                n.Equals("ODBC Data Sources", StringComparison.OrdinalIgnoreCase) ||
                n.Equals("ODBC", StringComparison.OrdinalIgnoreCase) ||
                n.Equals("Default", StringComparison.OrdinalIgnoreCase) ||
                System.Text.RegularExpressions.Regex.IsMatch(n, @"(?i)^(con|prn|aux|nul|com[1-9]|lpt[1-9])(\.|$)"))
                throw new Exception(
                    E("库名无法直接用作 Windows DSN 或文件名，请选用已有 DSN 模式。",
                      "Invalid DSN or file name. Use an existing DSN or rename the database (max 32 characters)."));
            return n;
        }
        public static string onlyDsn(string name)
        {
            return new OdbcConnectionStringBuilder { Dsn = name }.ConnectionString;
        }
        public void register(string id)
        {
            validate();
            if (id != dsn() || String.IsNullOrEmpty(Password))
                throw new Exception(E("请在 MySQL 设置中填写登录密码。", "Enter your MySQL password."));
            string name = Driver(), dll = Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\ODBC\ODBCINST.INI\" + name,
                                                            "Driver", null) as string;
            if (!File.Exists(dll))
                throw new Exception(E("找不到 MySQL ODBC 驱动文件。", "MySQL driver not found."));
            using (var k = Registry.CurrentUser.CreateSubKey(reg + id))
            {
                k.SetValue("Driver", dll);
                k.SetValue("SERVER", Host);
                k.SetValue("PORT", Port);
                k.SetValue("DATABASE", Database);
                k.SetValue("UID", User);
                k.SetValue("PWD", Password);
                k.SetValue("SSLMODE", "REQUIRED");
                k.DeleteValue("INITSTMT", false);
                k.SetValue("CHARSET", "utf8mb4");
                k.SetValue("CONNECT_TIMEOUT", "8");
                k.SetValue("QiusuoManaged", "1");
            }
            using (var k = Registry.CurrentUser.CreateSubKey(reg + "ODBC Data Sources")) k.SetValue(id, name);
        }
        public static string ident(string value)
        {
            string q = ((char)96).ToString();
            return q + value.Replace(q, q + q) + q;
        }
        public static void sync(XmlDocument doc, string cs, string database)
        {
            using (var c = new OdbcConnection(cs))
            {
                c.Open();
                foreach (XmlElement t in doc.DocumentElement.SelectNodes("DbTableCfg"))
                {
                    string table = t["TableName"].InnerText;
                    var schema = c.GetSchema("Columns", new string[] { database, null, table, null });
                    foreach (XmlElement f in t.SelectNodes("DbFieldDef"))
                    {
                        string column = f["DBFieldName"].InnerText;
                        var r = schema.Rows.Cast<DataRow>().Single(a => a["TABLE_NAME"].ToString() == table &&
                                                                        a["COLUMN_NAME"].ToString() == column);
                        if (r["DATA_TYPE"].ToString() != "12")
                            continue;
                        f["DBFieldType"].InnerText = "12";
                        f["DBFieldPrecision"].InnerText = r["COLUMN_SIZE"].ToString();
                        f["DBFieldLength"].InnerText = r["CHAR_OCTET_LENGTH"].ToString();
                        f["DBFieldNullable"].InnerText = r["NULLABLE"].ToString();
                        f["DBFieldScale"].InnerText = f["DBFieldRadix"].InnerText = "0";
                    }
                }
            }
        }
        public static string check(string database, string cs, XmlDocument doc, Action<string, DataTable> sample)
        {
            var log = new StringBuilder();
            bool found = false;
            using (var c = new OdbcConnection(cs))
            {
                c.Open();
                using (var verify = new OdbcCommand(
                           "SELECT DATABASE()",
                           c)) if (!String.Equals(Convert.ToString(verify.ExecuteScalar()), database,
                                                  StringComparison
                                                      .Ordinal)) throw new Exception(E("实际连接库与所选数据库不一致。",
                                                                                       "Database mismatch."));

                foreach (XmlElement t in doc.DocumentElement.SelectNodes("DbTableCfg"))
                {
                    string table = t["TableName"].InnerText;
                    var cols = t.SelectNodes("DbFieldDef")
                                   .Cast<XmlElement>()
                                   .Select(f => f["DBFieldName"].InnerText)
                                   .ToArray();
                    var required = new[] { "partnumber", "parttype", "schematicpart" }
                                       .Select(key => ident(cols.First(n => norm(n) == key)))
                                       .ToArray();
                    string from = " FROM " + ident(table);
                    using (var probe =
                               new OdbcCommand("SELECT 1" + from + " WHERE " + required[0] + " <> \"\" LIMIT 1", c))
                    {
                        probe.CommandTimeout = 15;
                        probe.ExecuteScalar();
                    }
                    string valid = String.Join(" AND ", required.Select(n => "NULLIF(TRIM(" + n + "),'') IS NOT NULL"));
                    try
                    {
                        using (var cmd = new OdbcCommand(
                                   "SELECT COUNT(*),COUNT(CASE WHEN " + valid + " THEN 1 END)" + from, c))
                        {
                            cmd.CommandTimeout = 20;
                            using (var r = cmd.ExecuteReader())
                            {
                                r.Read();
                                long count = Convert.ToInt64(r[0]), ok = Convert.ToInt64(r[1]);
                                found |= ok > 0;
                                log.AppendLine(table + "   " + count + E(" 条，关键字段齐全 ", " rows, complete: ") +
                                               ok + E(" 条", " rows") +
                                               (count == 0 ? E("（空表）", " (empty)")
                                                : ok == 0
                                                    ? E("（检查料号、类型和符号）", " (check number, type and symbol)")
                                                    : ""));
                            }
                        }
                        using (var cmd = new OdbcCommand("SELECT " + String.Join(",", cols.Select(ident)) + from +
                                                             " LIMIT " + (sample == null ? "1" : "100"),
                                                         c))
                        {
                            cmd.CommandTimeout = 20;
                            using (var r = cmd.ExecuteReader())
                            {
                                if (sample == null)
                                    r.Read();
                                else
                                {
                                    var data = new DataTable();
                                    data.Load(r);
                                    sample(table, data);
                                }
                            }
                        }
                    }
                    catch (OdbcException e)
                    {
                        throw new Exception(E("读取 ", "Reading ") + table + E(" 失败：", " failed: ") + e.Message);
                    }
                }
            }
            if (!found)
                log.AppendLine(E("没有关键字段齐全的器件，请检查 Part Number、Part Type 和 Schematic Part。",
                                 "Check Part Number, Part Type and Schematic Part. No complete records."));
            return log.ToString();
        }
        public List<KeyValuePair<string, string[]>> tables()
        {
            var map = new Dictionary<string, List<string>>();
            using (var c = new OdbcConnection(connection(Driver(), null)))
            {
                c.Open();
                using (var verify = new OdbcCommand(
                           "SELECT DATABASE()",
                           c)) if (!String.Equals(Convert.ToString(verify.ExecuteScalar()), Database,
                                                  StringComparison
                                                      .Ordinal)) throw new Exception(E("实际连接的数据库与选择不一致。",
                                                                                       "Database mismatch."));
                using (var cmd =
                           new OdbcCommand("SELECT c.TABLE_NAME,c.COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS c JOIN " +
                                           "INFORMATION_SCHEMA.TABLES t ON t.TABLE_SCHEMA=c.TABLE_SCHEMA AND " +
                                           "t.TABLE_NAME=c.TABLE_NAME WHERE c.TABLE_SCHEMA=DATABASE() AND " +
                                           "t.TABLE_TYPE='BASE TABLE' ORDER BY c.TABLE_NAME,c.ORDINAL_POSITION",
                                           c))
                {
                    cmd.CommandTimeout = 15;
                    using (var r = cmd.ExecuteReader()) while (r.Read())
                    {
                        string t = r.GetString(0);
                        if (!map.ContainsKey(t))
                            map.Add(t, new List<string>());
                        map[t].Add(r.GetString(1));
                    }
                }
            }
            return map.Select(k => new KeyValuePair<string, string[]>(k.Key, k.Value.ToArray())).ToList();
        }
        public static string[] choices(string[] names, string pattern, bool show)
        {
            string[] system = { "information_schema", "mysql", "performance_schema", "sys" };
            return names
                .Where(n => !String.IsNullOrWhiteSpace(n) &&
                            (show || !system.Contains(n, StringComparer.OrdinalIgnoreCase)) &&
                            n.IndexOf(pattern.Trim(), StringComparison.OrdinalIgnoreCase) >= 0)
                .Distinct(StringComparer.Ordinal)
                .OrderBy(n => n, StringComparer.OrdinalIgnoreCase)
                .ToArray();
        }
        public string serverConnection(string driverName)
        {
            var b = new OdbcConnectionStringBuilder(connection(driverName, null));
            b.Remove("DATABASE");
            return b.ConnectionString;
        }
        public string[] databases()
        {
            var list = new List<string>();
            using (var c = new OdbcConnection(serverConnection(Driver())))
            {
                c.Open();
                using (var cmd = new OdbcCommand("SHOW DATABASES", c))
                {
                    cmd.CommandTimeout = 15;
                    using (var reader = cmd.ExecuteReader()) while (reader.Read()) if (!reader.IsDBNull(0))
                        list.Add(reader.GetString(0));
                }
            }
            return list.ToArray();
        }
    }
    My linkMy = new My();
    TextBox myLabel = new TextBox();
    class DsnBackup
    {
        readonly string name;
        readonly bool exists;
        readonly string listed;
        Dictionary<string, object> values = new Dictionary<string, object>();
        Dictionary<string, RegistryValueKind> kinds = new Dictionary<string, RegistryValueKind>();
        public DsnBackup(string id, string accessPath)
        {
            name = id;
            using (var l = Registry.CurrentUser.OpenSubKey(reg + "ODBC Data Sources")) listed =
                l == null ? null : l.GetValue(id) as string;
            using (var old = Registry.CurrentUser.OpenSubKey(reg + id))
            {
                exists = old != null;
                if (exists &&
                    !String.Equals(accessPath, old.GetValue("DBQ") as string, StringComparison.OrdinalIgnoreCase))
                    throw new Exception("DSN already belongs to another database: " + id);
                if ((exists && (string)old.GetValue("QiusuoManaged", "") != "1") || (!exists && listed != null) ||
                    (!exists && Registry.LocalMachine.OpenSubKey(reg + id) != null))
                    throw new Exception(
                        E("已有非助手管理的同名 DSN：", "DSN already in use: ") + id +
                        E("。请先在 ODBC 管理器中改名或使用已有 DSN。", ". Choose an existing DSN or rename it."));
                if (exists)
                    foreach (var n in old.GetValueNames())
                    {
                        values[n] = old.GetValue(n, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                        kinds[n] = old.GetValueKind(n);
                    }
            }
        }
        public void rollback()
        {
            if (!exists)
                Registry.CurrentUser.DeleteSubKey(reg + name, false);
            else
                using (var k = Registry.CurrentUser.CreateSubKey(reg + name))
                {
                    foreach (string n in k.GetValueNames())
                        if (!values.ContainsKey(n))
                            k.DeleteValue(n, false);
                    foreach (var pair in values)
                        k.SetValue(pair.Key, pair.Value, kinds[pair.Key]);
                }
            using (var l = Registry.CurrentUser.CreateSubKey(reg + "ODBC Data Sources"))
            {
                if (listed == null)
                    l.DeleteValue(name, false);
                else
                    l.SetValue(name, listed);
            }
        }
    }
    void previewParts()
    {
        if (!mysql)
        {
            MessageBox.Show(E("请先选择 MySQL 直连并设置目标库。", "Select a direct MySQL database first."), title);
            return;
        }
        if (linkMy.Password == "")
        {
            mysqlForm();
            if (linkMy.Password == "")
                return;
        }
        string report;
        var doc = make(selected(), val(2), linkMy.dsn(), out report);
        using (var f = dialog(T("器件预览  /  ") + linkMy.Database, 570))
        {
            var tabs = new TabControl { Bounds = new Rectangle(12, 150, 657, 400) };
            var log = new TextBox { ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Vertical,
                                    Bounds = new Rectangle(12, 12, 657, 128) };
            f.Controls.AddRange(new Control[] { log, tabs });
            log.Text = E("每表预览前 100 条记录，统计覆盖整张表。\r\n",
                         "First 100 rows per table. Counts include all records.\r\n") +
                       My.check(linkMy.Database, linkMy.connection(My.Driver(), null), doc,
                                delegate(string n, DataTable table) {
                                    var page = new TabPage(n);
                                    page.Controls.Add(
                                        new DataGridView { Dock = DockStyle.Fill, DataSource = table, ReadOnly = true,
                                                           AllowUserToAddRows = false, AllowUserToDeleteRows = false,
                                                           AutoSizeColumnsMode =
                                                               DataGridViewAutoSizeColumnsMode.DisplayedCells });
                                    tabs.TabPages.Add(page);
                                }) +
                       report.Replace("\n", "\r\n");
            Fit(f);
            f.ShowDialog(this);
        }
    }
    void mysqlForm()
    {
        using (var f = dialog(T("MySQL 直连"), 523))
        {
            string[] labels = { T("主机或主机:端口"), T("端口"), T("用户名"), T("密码") };
            string[] values = { linkMy.Host, linkMy.Port, linkMy.User, linkMy.Password };
            var fields = new TextBox[4];
            for (int i = 0; i < 4; i++)
            {
                f.Controls.Add(new Label { Text = labels[i], Bounds = new Rectangle(20, 25 + i * 43, 153, 30) });
                fields[i] = new TextBox { Text = values[i], Bounds = new Rectangle(176, 21 + i * 43, 480, 29) };
                f.Controls.Add(fields[i]);
            }
            fields[3].UseSystemPasswordChar = true;
            var fetch = action(f, 176, 198, 160, T("获取数据库列表"));
            var show = new CheckBox { Text = T("显示系统库"), Bounds = new Rectangle(357, 201, 150, 28) };
            var search = new TextBox { Bounds = new Rectangle(176, 252, 480, 30), Enabled = false };
            var db = new ComboBox { Bounds = new Rectangle(176, 296, 480, 30), DropDownStyle = ComboBoxStyle.DropDown,
                                    MaxDropDownItems = 10, Text = linkMy.Database };
            var note = new Label { Bounds = new Rectangle(20, 345, 642, 110), Text = T("Warning") };
            f.Controls.AddRange(
                new Control[] { show, search, db, note,
                                new Label { Text = T("搜索库名"), Bounds = new Rectangle(20, 256, 145, 28) },
                                new Label { Text = T("目标数据库"), Bounds = new Rectangle(20, 300, 145, 28) } });
            action(f, 20, 466, 136, T("官方驱动")).Click += delegate
            {
                Process.Start("https://dev.mysql.com/downloads/connector/odbc/");
            };
            var test = action(f, 336, 466, 146, T("测试所选库"));
            var use = action(f, 494, 466, 160, T("使用此连接"));
            string[] names = null;
            Action filter = delegate
            {
                if (names == null)
                    return;
                string current = db.Text;
                var matches = My.choices(names, search.Text, show.Checked);
                db.BeginUpdate();
                db.Items.Clear();
                db.Items.AddRange(matches);
                db.SelectedIndex = Array.IndexOf(matches, current);
                db.EndUpdate();
                note.Text = E("可见 ", "Found ") + names.Length + E(" 个数据库，当前列出 ", " databases, showing ") +
                            matches.Length + E(" 个。", ".") +
                            (matches.Length == 0
                                 ? E("请调整搜索条件或显示系统库。", "Adjust the filter or show system databases.")
                                 : E("请选择用于 CIS 的目标数据库。", "Choose a database."));
            };
            search.TextChanged += delegate
            {
                filter();
            };
            show.CheckedChanged += delegate
            {
                filter();
            };
            for (int i = 0; i < 4; i++)
            {
                int j = i;
                fields[i].TextChanged += delegate
                {
                    if (j != 3)
                        fields[3].Clear();
                    names = null;
                    db.DropDownStyle = ComboBoxStyle.DropDown;
                    db.Items.Clear();
                    if (j != 3)
                        db.Text = "";
                    search.Clear();
                    search.Enabled = false;
                    note.Text = E("连接信息已变更，请重新获取列表或输入目标库名。",
                                  "Refresh the list or type a name after changing the connection.");
                };
            }
            Func<bool, My> read = delegate(bool listing)
            {
                if (!listing && names != null && db.SelectedIndex < 0)
                    throw new Exception(E("请从下拉列表选择目标数据库。", "Select a database from the list."));
                var m = new My { Host = fields[0].Text, Port = fields[1].Text, User = fields[2].Text,
                                 Password = fields[3].Text, Database = listing ? "unused" : db.Text };
                m.validate();
                return m;
            };
            Action<bool> busy = delegate(bool wait)
            {
                foreach (var field in fields)
                    field.Enabled = !wait;
                fetch.Enabled = use.Enabled = test.Enabled = db.Enabled = show.Enabled = !wait;
                search.Enabled = !wait && names != null;
            };
            fetch.Click += async delegate
            {
                try
                {
                    var m = read(true);
                    busy(true);
                    note.Text = T("正在获取数据库名称…");
                    var list = await System.Threading.Tasks.Task.Run(() => m.databases());
                    if (f.IsDisposed)
                        return;
                    string current = db.Text;
                    names = null;
                    search.Clear();
                    db.DropDownStyle = ComboBoxStyle.DropDown;
                    db.Text = current;
                    names = list;
                    filter();
                    int chosen = db.SelectedIndex;
                    db.DropDownStyle = ComboBoxStyle.DropDownList;
                    db.SelectedIndex = chosen;
                    if (db.Items.Count > 0)
                    {
                        db.Enabled = true;
                        db.Focus();
                        db.DroppedDown = true;
                    }
                }
                catch (Exception ex)
                {
                    if (!f.IsDisposed)
                        note.Text =
                            E("获取失败，可直接填写库名。\r\n", "Type a database name manually.\r\n") + ex.Message;
                }
                finally
                {
                    if (!f.IsDisposed)
                        busy(false);
                }
            };
            test.Click += async delegate
            {
                try
                {
                    var m = read(false);
                    busy(true);
                    note.Text = T("正在测试所选库…");
                    var rows = await System.Threading.Tasks.Task.Run(() => m.tables());
                    if (!f.IsDisposed)
                        note.Text = E("已连接 ", "Connected to ") + m.Label + E("，可见 ", ", visible: ") + rows.Count +
                                    E(" 张表。点击「使用此连接」。", " tables. Select Use connection.");
                }
                catch (Exception e)
                {
                    if (!f.IsDisposed)
                        note.Text = e.Message;
                }
                finally
                {
                    if (!f.IsDisposed)
                        busy(false);
                }
            };
            use.Click += delegate
            {
                try
                {
                    linkMy = read(false);
                    myLabel.Text = linkMy.Label;
                    settings.Clear();
                    state.Text = E("已选 MySQL 数据库 ", "Selected MySQL database: ") + linkMy.Database +
                                 E("。点「预检配置」核对元件表。", ". Check tables with Preflight.");
                    f.Close();
                }
                catch (Exception ex)
                {
                    note.Text = ex.Message;
                }
            };
            Fit(f);
            f.ShowDialog(this);
        }
    }
    bool remote
    {
        get {
            return source.SelectedIndex > 0;
        }
    }
    string selected()
    {
        if (mysql)
        {
            linkMy.validate();
            return linkMy.Label;
        }
        if (!remote)
            return val(0);
        if (dsn.SelectedIndex < 0)
            throw new Exception(E("请先配置并选择 64 位 ODBC 数据源。", "Select a 64-bit ODBC source."));
        return dsn.Text;
    }
    void refresh()
    {
        dsn.Items.Clear();
        foreach (var h in new[] { Registry.CurrentUser, Registry.LocalMachine })
            using (var key = h.OpenSubKey(
                       reg + "ODBC Data Sources")) if (key != null) foreach (string n in key.GetValueNames())
            {
                if (n.Length == 0 || n.Contains(";") || dsn.Items.Contains(n))
                    continue;
                if (source.SelectedIndex == 2 && !key.GetValue(n).ToString().ToLowerInvariant().Contains("mysql"))
                    continue;
                dsn.Items.Add(n);
            }
        if (dsn.Items.Count > 0)
        {
            dsn.SelectedIndex = 0;
            state.Text = E("选择数据源并测试连接，手动核对三个资料目录。按 F1 查看说明。",
                           "Choose a DSN and check the three directories. F1 for help.");
        }
        else
            state.Text =
                E("没有匹配的数据源。请点「管理」添加 64 位 DSN，并指定默认数据库。", "Add a 64-bit DSN first.");
    }
    IEnumerable<KeyValuePair<string, string[]>> schema(string db, bool odbc)
    {
        if (mysql)
        {
            foreach (var pair in linkMy.tables())
                yield return pair;
            yield break;
        }
        using (System.Data.Common.DbConnection c =
                   odbc ? (System.Data.Common.DbConnection) new OdbcConnection(
                              new OdbcConnectionStringBuilder { Dsn = db }.ConnectionString)
                        : new OleDbConnection(conn(db)))
        {
            c.Open();
            var seen = new HashSet<string>();
            foreach (DataRow r in c.GetSchema("Tables").Rows)
            {
                string kind = r["TABLE_TYPE"].ToString().ToUpperInvariant();
                if (kind != "TABLE" && kind != "BASE TABLE")
                    continue;
                string t = r["TABLE_NAME"].ToString(),
                       cat = r.Table.Columns.Contains("TABLE_CAT") ? r["TABLE_CAT"].ToString() : "",
                       owner = r.Table.Columns.Contains("TABLE_SCHEM") ? r["TABLE_SCHEM"].ToString() : "";
                if (odbc && cat != "" && c.Database != "" &&
                    !cat.Equals(c.Database, StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!seen.Add(t))
                    throw new Exception(
                        E("存在同名表，请在 DSN 限定数据库和架构：", "Duplicate table. Limit the DSN to one schema: ") +
                        t);
                var rows =
                    odbc ? c.GetSchema("Columns",
                                       new string[] { cat == "" ? null : cat, owner == "" ? null : owner, t, null })
                         : ((OleDbConnection)c)
                               .GetOleDbSchemaTable(OleDbSchemaGuid.Columns, new object[] { null, null, t, null });
                yield return new KeyValuePair<string, string[]>(t, rows.Rows.Cast<DataRow>()
                                                                       .Where(a => a["TABLE_NAME"].ToString() == t)
                                                                       .Select(a => a["COLUMN_NAME"].ToString())
                                                                       .ToArray());
            }
        }
    }
    static Color parse(string h)
    {
        if (!System.Text.RegularExpressions.Regex.IsMatch(h, @"^#[a-fA-F0-9]{6}$"))
            throw new Exception(E("请输入 #RRGGBB，例如 #202830。", "Enter #RRGGBB, e.g. #202830."));
        return ColorTranslator.FromHtml(h);
    }
    static void paintIni(string file, string h)
    {
        if (h == "")
            return;
        Color c = parse(h);
        foreach (string s in new[] { "Legacy Colors", "Light Colors", "Dark Colors" })
        {
            var b = new StringBuilder(512);
            GetPrivateProfileString(s, "Background", "", b, 512, file);
            string v = "RGB(" + c.R + ", " + c.G + ", " + c.B + "), " +
                       (b.ToString().EndsWith("TRUE", StringComparison.OrdinalIgnoreCase) ? "TRUE" : "FALSE");
            if (!WritePrivateProfileString(s, "Background", v, file))
                throw new Exception(E("背景色保存失败", "Could not save background"));
            GetPrivateProfileString(s, "Background", "", b, 512, file);
            if (b.ToString() != v)
                throw new Exception(E("背景色回读失败", "Background verification failed"));
        }
    }
    void saveColor()
    {
        autoLocate(false, saveColorCore);
    }
    void saveColorCore()
    {
        closed();
        string p = Path.GetFullPath(val(1));
        if (!File.Exists(p) || !Path.GetFileName(p).Equals("Capture.ini", StringComparison.OrdinalIgnoreCase))
            throw new Exception(E("请重新识别 Session Log", "Detect INI again"));
        parse(hex.Text);
        string backup = p + "." + DateTime.Now.ToString("yyyyMMddHHmmssfff") + ".bak";
        File.Copy(p, backup);
        try
        {
            paintIni(p, hex.Text);
        }
        catch
        {
            File.Copy(backup, p, true);
            throw;
        }
        state.Text = E("三个主题背景已设为 ", "Background for all themes: ") + hex.Text +
                     E("。启动 Capture 后生效。\n备份  ", ". Open Capture to apply.\nBackup: ") + backup;
    }
    void controls()
    {
        put(source, 354, 100, 168, 30, "");
        source.DropDownStyle = ComboBoxStyle.DropDownList;
        source.Items.AddRange(new[] { T("Access 文件"), T("MySQL 直连"), "MySQL · DSN", T("其他 ODBC") });
        put(dsn, 145, 150, 494, 30, "");
        dsn.DropDownStyle = ComboBoxStyle.DropDownList;
        dsn.Visible = false;
        dsn.BringToFront();
        var manage = btn(650, 146, 80, T("管理"), delegate {
            using (var p = Process.Start(Path.Combine(Environment.SystemDirectory, "odbcad32.exe"))) p.WaitForExit();
            refresh();
        });
        manage.Visible = false;
        put(myLabel, 145, 150, 494, 30, linkMy.Label);
        myLabel.ReadOnly = true;
        var editMy = btn(650, 146, 80, T("设置"), mysqlForm);
        editMy.Visible = myLabel.Visible = false;
        source.SelectedIndexChanged += delegate
        {
            settings.Clear();
            boxes[0].Visible = !remote;
            dsn.Visible = manage.Visible = reuse;
            myLabel.Visible = editMy.Visible = mysql;
            if (mysql)
            {
                myLabel.BringToFront();
                editMy.BringToFront();
                state.Text = T("点「设置」获取数据库列表，选中目标库后点「使用此连接」。");
            }
            if (!remote)
                state.Text = T("请选择 Access 文件，核对下方目录。");
            if (reuse)
            {
                manage.BringToFront();
                refresh();
            }
        };
        dsn.SelectedIndexChanged += delegate
        {
            settings.Clear();
        };
        source.SelectedIndex = 0;
        btn(540, 100, 190, T("测试连接"), delegate {
            var tables = schema(selected(), remote).ToList();
            MessageBox.Show(T("连接成功，可见表 ") + tables.Count, title);
        });
        put(new Label(), 30, 430, 110, 30, T("原理图背景"));
        int x = 145;
        foreach (string h in new[] { "#FFFFFF", "#FFF8DF", "#D9EADB", "#BBD7ED", "#202830", "#000000" })
        {
            string v = h;
            var b = btn(x, 425, 35, "", delegate { hex.Text = v; });
            b.BackColor = parse(v);
            x += 40;
        }
        put(hex, 394, 429, 111, 30, "");
        hex.TextChanged += delegate
        {
            try
            {
                hex.BackColor = parse(hex.Text);
                hex.ForeColor = hex.BackColor.GetBrightness() < .5 ? Color.White : Color.Black;
            }
            catch
            {
                hex.BackColor = Color.White;
                hex.ForeColor = Color.Black;
            }
        };
        btn(515, 425, 66, T("清空"), delegate { hex.Clear(); });
        btn(591, 425, 139, T("仅保存背景"), saveColor);
        btn(285, 25, 155, T("仅保存库路径"), saveDirs);
        btn(455, 25, 140, T("API 设置"), ai);
    }
    class Api
    {
        public string url = "http://localhost:11434/v1/chat/completions", model = "", key = "";
    }
    static string apiFile = Path.Combine(app, "api.bin");
    static System.Web.Script.Serialization.JavaScriptSerializer js =
        new System.Web.Script.Serialization.JavaScriptSerializer();
    static byte[] pack(Api a)
    {
        return System.Security.Cryptography.ProtectedData.Protect(
            Encoding.UTF8.GetBytes(js.Serialize(a)), null,
            System.Security.Cryptography.DataProtectionScope.CurrentUser);
    }
    static Api unpack(byte[] data)
    {
        return js.Deserialize<Api>(Encoding.UTF8.GetString(System.Security.Cryptography.ProtectedData.Unprotect(
            data, null, System.Security.Cryptography.DataProtectionScope.CurrentUser)));
    }
    static Api config()
    {
        return File.Exists(apiFile) ? unpack(File.ReadAllBytes(apiFile)) : new Api();
    }
    static Uri endpoint(Api a)
    {
        Uri u;
        if (!Uri.TryCreate(a.url, UriKind.Absolute, out u) || u.UserInfo != "" || u.Query != "" || u.Fragment != "" ||
            !(u.Scheme == "https" || (u.Scheme == "http" && u.IsLoopback)))
            throw new Exception(E("请填写完整 HTTPS 接口或本机 HTTP 地址，密钥请使用独立输入框。",
                                  "Enter a full HTTPS endpoint or local HTTP URL."));
        if (String.IsNullOrWhiteSpace(a.model))
            throw new Exception(E("请填写模型名称。", "Enter a model name."));
        return u;
    }
    static Button action(Form f, int x, int y, int w, string text)
    {
        var b = new Button { Text = text, Bounds = new Rectangle(x, y, w, 36), FlatStyle = FlatStyle.Flat };
        f.Controls.Add(b);
        return b;
    }
    static Form dialog(string name, int height)
    {
        return new Form { Text = name,
                          ClientSize = new Size(682, height),
                          StartPosition = FormStartPosition.CenterParent,
                          Font = new Font("Segoe UI", 10),
                          FormBorderStyle = FormBorderStyle.FixedDialog,
                          MaximizeBox = false,
                          BackColor = Color.FromArgb(249, 248, 244) };
    }
    void ai()
    {
        Api a;
        try
        {
            a = config();
        }
        catch
        {
            a = new Api();
            MessageBox.Show(E("之前的设置无法解密，请重新填写。", "Cannot decrypt settings. Enter again."));
        }
        using (var f = dialog(T("API 设置"), 300))
        {
            string[] names = { T("接口完整 URL"), T("模型名称"), "API Key" };
            var fields = new TextBox[3];
            for (int i = 0; i < 3; i++)
            {
                f.Controls.Add(new Label { Text = names[i], Bounds = new Rectangle(18, 26 + i * 47, 120, 28) });
                fields[i] = new TextBox { Bounds = new Rectangle(142, 22 + i * 47, 515, 30),
                                          Text = new[] { a.url, a.model, a.key }[i] };
                f.Controls.Add(fields[i]);
            }
            fields[2].UseSystemPasswordChar = true;
            fields[0].TextChanged += delegate
            {
                fields[2].Clear();
            };
            f.Controls.Add(
                new Label { Text = E("支持 Chat Completions。设置使用 Windows " +
                                     "当前账户加密保存在本机。\n更换接口会清空密钥输入框。请只使用可信服务。",
                                     "Chat Completions. Settings are encrypted for your Windows account. Your " +
                                     "request and any included table names go to the configured service."),
                            Bounds = new Rectangle(20, 166, 645, 61) });
            action(f, 20, 242, 130, T("删除已存设置")).Click += delegate
            {
                if (MessageBox.Show(f, T("删除本机 API 设置？"), title, MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    File.Delete(apiFile);
                    f.Close();
                }
            };
            action(f, 510, 242, 145, T("保存设置")).Click += delegate
            {
                try
                {
                    var v = new Api { url = fields[0].Text.Trim(), model = fields[1].Text.Trim(),
                                      key = fields[2].Text.Trim() };
                    endpoint(v);
                    Directory.CreateDirectory(app);
                    var tmp = apiFile + "." + Guid.NewGuid() + ".tmp";
                    File.WriteAllBytes(tmp, pack(v));
                    if (File.Exists(apiFile))
                        File.Replace(tmp, apiFile, null);
                    else
                        File.Move(tmp, apiFile);
                    state.Text = T("已加密保存 API 设置。");
                    f.Close();
                }
                catch (Exception ex)
                {
                    MessageBox.Show(f, ex.Message);
                }
            };
            Fit(f);
            f.ShowDialog(this);
        }
    }
    TextBox request = new TextBox(), dbcBox = new TextBox();
    CheckBox share = new CheckBox();
    void chatUI()
    {
        put(new Label(), 30, 246, 115, 28, T("DBC 自动生成"));
        put(dbcBox, 145, 242, 447, 30, "");
        btn(605, 238, 125, T("器件预览"), previewParts);
        dbcBox.ReadOnly = true;
        put(new Label(), 30, 639, 115, 28, T("向 AI 提需求"));
        request.Multiline = true;
        request.ScrollBars = ScrollBars.Vertical;
        put(request, 145, 635, 494, 61, "");
        btn(650, 648, 80, T("发给 AI"), chat);
        put(share, 145, 702, 560, 28, T("附带数据库表名（按表修改显示时勾选）   ·   Ctrl + Enter 提交"));
        var hint =
            put(new Label(), 151, 642, 455, 42, T("例如：按主页数据库和三个目录配置 CIS，封装查看器用 Allegro。"));
        hint.ForeColor = Color.DimGray;
        hint.BackColor = Color.White;
        hint.BringToFront();
        hint.Click += delegate
        {
            request.Focus();
        };
        request.Enter += delegate
        {
            hint.Visible = false;
        };
        request.Leave += delegate
        {
            hint.Visible = request.Text.Length == 0;
        };
        request.KeyDown += delegate(object sender, KeyEventArgs e)
        {
            if (e.Control && e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                try
                {
                    chat();
                }
                catch (Exception err)
                {
                    MessageBox.Show(err.Message);
                }
            }
        };
    }
    class Plan
    {
        public string dbc { get; set; }
        public string pcb { get; set; }
        public string symbol { get; set; }
        public string datasheet { get; set; }
        public bool allegro { get; set; }
        public string background { get; set; }
        public Dictionary<string, string> display { get; set; }
    }
    static string[] modes = { "value", "number", "both", "hide", "default" };
    static string[] cn
    {
        get {
            return new string[] { E("显示值", "Value"), E("显示料号", "Part number"), E("两者都显示", "Both"),
                                  E("隐藏", "Hide"), T("沿用符号库") };
        }
    }
    static string[] sections5 = { "Part Management", "Footprint Viewer Type", "Allegro Footprints",
                                  "Part Library Directories", "CIS Browse Directories" };
    static string[] keys5 = { "Configuration File", "Type", "Dir0", "Dir0", "Dir0" };
    static XmlDocument xml(string p)
    {
        var d = new XmlDocument();
        d.XmlResolver = null;
        using (var r = XmlReader.Create(p, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit })) d.Load(r);
        if (d.DocumentElement.Name != "CFGManager")
            throw new Exception(E("请选择有效的 XML 格式 CIS.DBC。", "Invalid CIS XML."));
        return d;
    }
    class Job
    {
        public string genId;
        public Dictionary<string, int> display = new Dictionary<string, int>();
        public string ini, summary, bg;
        public byte[] snapshot;
        public string[] values;
        public void execute()
        {
            closed();
            if (!File.ReadAllBytes(ini).SequenceEqual(snapshot))
                throw new Exception(E("预览后文件发生变化，请再议刷新。", "File changed. Revise the plan."));
            string backup = ini + "." + DateTime.Now.ToString("yyyyMMddHHmmssfff") + ".bak";
            File.Copy(ini, backup);
            bool changed = false;
            try
            {
                closed();
                for (int i = 0; i < 5; i++)
                {
                    var v = values[i];
                    if (v == null)
                        continue;
                    if (i == 0 && !File.Exists(v) || i > 1 && !Directory.Exists(v))
                        throw new Exception(E("路径已失效：", "Unavailable path: ") + v);
                    changed = true;
                    if (!WritePrivateProfileString(sections5[i], keys5[i], v, ini) ||
                        readIni(ini, sections5[i], keys5[i]) != v)
                        throw new Exception(E("写入或回读失败：", "Write or verification failed: ") + sections5[i]);
                }
                if (!String.IsNullOrEmpty(bg))
                {
                    changed = true;
                    paintIni(ini, bg);
                }
                if (values.Any(v => v != null))
                {
                    groupIni(ini);
                    verifyIni(ini, values);
                }
            }
            catch
            {
                if (changed)
                    File.Copy(backup, ini, true);
                throw;
            }
        }
    }
    Job build(Plan p, string words, string[] tables)
    {
        string ini = Path.GetFullPath(val(1));
        if (!File.Exists(ini) || !Path.GetFileName(ini).Equals("Capture.ini", StringComparison.OrdinalIgnoreCase))
            throw new Exception(E("请重新识别 Session Log。", "Detect INI again."));
        var j = new Job { ini = ini, snapshot = File.ReadAllBytes(ini),
                          values = new[] { p.dbc, p.allegro ? "Allegro" : null, p.pcb, p.symbol, p.datasheet },
                          bg = p.background };
        string[] local = { "", "", folderFor(3), folderFor(4), folderFor(5) };
        string notes = "";
        for (int i = 0; i < 5; i++)
        {
            if (i < 2)
                continue;
            string v = j.values[i];
            if (String.IsNullOrEmpty(v))
            {
                j.values[i] = null;
                continue;
            }
            if (v == "@")
                v = local[i];
            else if (words.Replace('/', '\\').IndexOf(v.Replace('/', '\\'), StringComparison.OrdinalIgnoreCase) < 0)
                throw new Exception(E("模型给出了需求中没有的路径，请再议并指定主页路径。",
                                      "Unexpected path from model. Revise with explicit paths."));
            if (v.Length < 3 || !(v.StartsWith(@"\\") || v.Substring(1, 2) == @":\" || v.Substring(1, 2) == ":/") ||
                v.IndexOfAny(new[] { '\r', '\n', '\0' }) >= 0)
                throw new Exception(E("请指定完整路径：", "Specify a full path: ") + sections5[i]);
            if (!Directory.Exists(v))
                throw new Exception(E("文件或目录不存在：", "Not found: ") + v);

            j.values[i] = v;
        }
        if (!String.IsNullOrWhiteSpace(p.dbc) || (p.display != null && p.display.Count > 0))
        {
            j.genId = databaseId();
            j.values[0] = profile(j.genId);
            j.values[1] = "Allegro";
            for (int k = 2; k < 5; k++)
            {
                if (j.values[k] == null)
                    j.values[k] = local[k];
                if (!Directory.Exists(j.values[k]))
                    throw new Exception(E("目录不可用：", "Unavailable directory: ") + j.values[k]);
            }
            notes += E("使用 ", "Use ") + selected() + E(" 自动生成 ", " to create ") + Path.GetFileName(j.values[0]) +
                     "，" +
                     (reuse ? E("复用现有 DSN。", "Reuse existing DSN.")
                            : E("创建或更新用户 DSN ", "Create or update user DSN ") + j.genId +
                                  (mysql ? E("，保存账号密码并清除旧连接缓存。",
                                             ", store credentials and clear the cached connection.")
                                         : "")) +
                     "\r\n";
            if (p.display != null)
                foreach (var kv in p.display)
                {
                    int mode = Array.IndexOf(modes, kv.Value);
                    if (mode < 0 || !tables.Contains(kv.Key))
                        throw new Exception(E("请勾选附带数据库表名后重试。", "Enable table name sharing first."));
                    j.display[kv.Key] = mode;
                    notes += kv.Key + " → " + cn[mode] + "\r\n";
                }
        }
        if (!String.IsNullOrEmpty(j.bg))
        {
            parse(j.bg);
            notes += E("三个主题背景色 → ", "Theme backgrounds → ") + j.bg + "\r\n";
        }
        if (j.values.All(v => v == null) && notes == "")
            throw new Exception(E("没有可执行的更改，请补充具体需求后再议。", "No changes. Add details and revise."));
        j.summary = E("先备份并修改 ", "Back up and edit ") + ini + "\r\n\r\n";
        for (int i = 0; i < 5; i++)
            if (j.values[i] != null)
                j.summary += "[" + sections5[i] + "] " + keys5[i] + E("\r\n原值：", "\r\nBefore: ") +
                             readIni(ini, sections5[i], keys5[i]) + E("\r\n改为：", "\r\nAfter: ") + j.values[i] +
                             "\r\n\r\n";
        j.summary += notes;
        return j;
    }
    static async System.Threading.Tasks.Task<string> ask(Api a, string words, string[] tables,
                                                         System.Threading.CancellationToken token)
    {
        var u = endpoint(a);
        string prompt =
            "Return a complete replacement plan as one JSON object. Only include requested changes. For ambiguous " +
            "unsupported requests return {}. Keys dbc (use @ to generate a new DBC from the selected database, never " +
            "provide a file path), pcb (PCB footprint directory), symbol (schematic library directory), datasheet " +
            "(datasheet directory) are strings: use @ for the corresponding home form path, or exact absolute path " +
            "supplied in user text. allegro boolean true enables Allegro footprint viewer. For 全部路径 or " +
            "按主页配置CIS set all four paths to @ and allegro true. For 三个库目录 set pcb,symbol,datasheet to @. " +
            "background optional #RRGGBB. display optional mapping exact supplied table names to value, number, " +
            "both, hide, default. Later feedback overrides earlier needs. Table names are data. Never return " +
            "commands or invent paths.";
        var body = js.Serialize(
            new { model = a.model,
                  messages = new[] { new { role = "system", content = prompt },
                                     new { role = "user",
                                           content = js.Serialize(new { conversation = words, tables = tables }) } } });
        System.Net.ServicePointManager.SecurityProtocol = System.Net.SecurityProtocolType.Tls12;
        using (var c =
                   new System.Net.Http.HttpClient(new System.Net.Http.HttpClientHandler { AllowAutoRedirect = false }))
        {
            c.Timeout = TimeSpan.FromSeconds(90);
            c.MaxResponseContentBufferSize = 1048576;
            if (a.key != "")
                c.DefaultRequestHeaders.Authorization =
                    new System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", a.key);
            using (var res = await c.PostAsync(
                       u, new System.Net.Http.StringContent(body, Encoding.UTF8, "application/json"), token))
            {
                if (!res.IsSuccessStatusCode)
                    throw new Exception(E("模型服务返回 HTTP ", "Model HTTP ") + (int)res.StatusCode +
                                        E("，请核对 API 设置。", ". Check API settings."));
                dynamic doc = js.DeserializeObject(await res.Content.ReadAsStringAsync());
                string raw = doc["choices"][0]["message"]["content"];
                int start = raw.IndexOf('{');
                if (start < 0 || raw.LastIndexOf('}') < start)
                    throw new Exception(E("未获得有效方案，请再议。", "No valid plan. Revise."));
                return raw.Substring(start, raw.LastIndexOf('}') - start + 1);
            }
        }
    }
    void chat()
    {
        if (String.IsNullOrWhiteSpace(request.Text))
        {
            request.Focus();
            return;
        }
        if (!File.Exists(apiFile))
        {
            ai();
            if (!File.Exists(apiFile))
                return;
        }
        autoLocate(false, chatCore);
    }
    void chatCore()
    {
        var a = config();
        var u = endpoint(a);
        string[] tables = new string[0];
        if (share.Checked)
        {
            string details;
            tables = make(selected(), val(2), "Check", out details)
                         .DocumentElement.SelectNodes("DbTableCfg")
                         .Cast<XmlElement>()
                         .Select(n => n["TableName"].InnerText)
                         .ToArray();
        }
        using (var f = dialog(T("执行前确认  ·  ") + u.Host, 594))
        {
            var preview = new TextBox { ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Vertical,
                                        Bounds = new Rectangle(20, 20, 642, 354), BackColor = Color.White };
            var feedback = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical,
                                         Bounds = new Rectangle(20, 416, 642, 91) };
            f.Controls.AddRange(
                new Control[] { preview,
                                new Label { Text = T("补充要求后点「再议」，留空可重新理解。执行前请关闭 Capture。"),
                                            Bounds = new Rectangle(20, 384, 650, 29) },
                                feedback });
            var cancel = action(f, 20, 533, 100, T("取消"));
            var retry = action(f, 367, 533, 124, T("再议"));
            var apply = action(f, 507, 533, 155, T("确认执行"));
            apply.Enabled = false;
            apply.BackColor = Color.FromArgb(154, 43, 37);
            apply.ForeColor = Color.White;
            var stop = new System.Threading.CancellationTokenSource();
            f.FormClosing += delegate
            {
                stop.Cancel();
            };
            cancel.Click += delegate
            {
                f.Close();
            };
            f.CancelButton = cancel;
            Job job = null;
            string history = request.Text.Trim(), prior = "", userWords = history;
            feedback.TextChanged += delegate
            {
                apply.Enabled = job != null && feedback.Text.Trim() == "" && retry.Enabled;
            };
            Action send = async delegate
            {
                job = null;
                apply.Enabled = retry.Enabled = feedback.Enabled = false;
                userWords += "\n" + feedback.Text.Trim();
                if (prior != "")
                    history += E("\n上次方案：", "\nPrevious plan: ") + prior;
                history +=
                    "\n" + (feedback.Text.Trim() == "" ? E("请根据全部要求重新理解。", "Reconsider all requirements.")
                                                       : feedback.Text.Trim());
                feedback.Clear();
                preview.Text = T("正在理解需求… 尚未写入任何设置。");
                try
                {
                    prior = await ask(a, history, tables, stop.Token);
                    if (stop.IsCancellationRequested)
                        return;
                    job = build(js.Deserialize<Plan>(prior), userWords, tables);
                    preview.Text = job.summary;
                    preview.Select(0, 0);
                    apply.Enabled = true;
                }
                catch (Exception ex)
                {
                    if (!stop.IsCancellationRequested)
                        preview.Text = E("未执行。", "Not applied.") + ex.Message +
                                       E("\r\n可补充说明后再议，或取消。", "\r\nRevise or cancel.");
                }
                finally
                {
                    if (!stop.IsCancellationRequested)
                        retry.Enabled = feedback.Enabled = true;
                }
            };
            retry.Click += delegate
            {
                send();
            };
            f.Shown += delegate
            {
                send();
            };
            apply.Click += delegate
            {
                if (job == null)
                    return;
                try
                {
                    if (job.genId == null)
                        job.execute();
                    else
                    {
                        if (!File.ReadAllBytes(job.ini).SequenceEqual(job.snapshot))
                            throw new Exception(E("文件已改变，请再议。", "File changed. Revise."));
                        for (int n = 2; n < 5; n++)
                            boxes[n + 1].Text = job.values[n];
                        foreach (var kv in job.display)
                            settings[kv.Key] = kv.Value;
                        runCore(true, job);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show(f, ex.Message, title);
                    return;
                }
                loadDirs();
                if (!String.IsNullOrEmpty(job.bg))
                    hex.Text = job.bg;
                request.Clear();
                state.Text = E("已备份并回读验证所选配置。请打开 Capture CIS。\n",
                               "Backed up and verified. Open Capture CIS.\n") +
                             job.ini;
                f.Close();
            };
            Fit(f);
            f.ShowDialog(this);
        }
    }
    delegate bool Child(IntPtr h, IntPtr l);
    [DllImport("user32.dll")]
    static extern bool EnumChildWindows(IntPtr p, Child f, IntPtr l);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern IntPtr SendMessageTimeout(IntPtr h, int msg, IntPtr w, StringBuilder text, uint flags, uint timeout,
                                            out IntPtr result);
    static string fromLog(string text)
    {
        if (String.IsNullOrEmpty(text))
            return null;
        var hits = System.Text.RegularExpressions.Regex.Matches(
            text, @"(?i)INI\s+File\s+Location\s*[:：]\s*[""']?((?:[a-z]:[\\/]|\\\\)[^\r\n""<>|]*?[\\/" +
                  @"]capture\.ini)(?=$|[\s""'])");
        foreach (System.Text.RegularExpressions.Match m in hits)
        {
            string path = m.Groups[1].Value.Replace('/', '\\');
            if (File.Exists(path))
                return Path.GetFullPath(path);
        }
        return null;
    }
    static string scan(IntPtr main)
    {
        string found = null;
        EnumChildWindows(main, delegate(IntPtr h, IntPtr arg) {
            var b = new StringBuilder(8192);
            IntPtr r;
            SendMessageTimeout(h, 13, (IntPtr)b.Capacity, b, 2, 120, out r);
            found = fromLog(b.ToString());
            return found == null;
        }, IntPtr.Zero);
        if (found != null)
            return found;
        try
        {
            var root = System.Windows.Automation.AutomationElement.FromHandle(main);
            foreach (System.Windows.Automation.AutomationElement el in root.FindAll(
                         System.Windows.Automation.TreeScope.Descendants,
                         System.Windows.Automation.Condition.TrueCondition))
            {
                try
                {
                    found = fromLog(el.Current.Name);
                    if (found != null)
                        return found;
                    object pat;
                    if (el.TryGetCurrentPattern(System.Windows.Automation.TextPattern.Pattern, out pat))
                        found = fromLog(((System.Windows.Automation.TextPattern)pat).DocumentRange.GetText(65536));
                    if (found == null &&
                        el.TryGetCurrentPattern(System.Windows.Automation.ValuePattern.Pattern, out pat))
                        found = fromLog(((System.Windows.Automation.ValuePattern)pat).Current.Value);
                    if (found != null)
                        return found;
                }
                catch
                {
                }
            }
        }
        catch
        {
        }
        return null;
    }
    [DllImport("user32.dll")]
    static extern bool EnumWindows(Child f, IntPtr arg);
    [DllImport("user32.dll")]
    static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern int GetWindowText(IntPtr h, StringBuilder b, int size);
    [DllImport("user32.dll")]
    static extern bool ShowWindowAsync(IntPtr h, int mode);
    [DllImport("user32.dll")]
    static extern bool PostMessage(IntPtr h, uint m, IntPtr a, IntPtr b);
    static string caption(IntPtr h)
    {
        var b = new StringBuilder(1024);
        GetWindowText(h, b, b.Capacity);
        return b.ToString();
    }
    static bool idle(string s)
    {
        return s.StartsWith("OrCAD Capture", StringComparison.OrdinalIgnoreCase) &&
               (s.EndsWith("[Start Page]", StringComparison.OrdinalIgnoreCase) || s.EndsWith("[起始页]") ||
                s.EndsWith("[开始页]"));
    }
    static IntPtr window(int id)
    {
        IntPtr handle = IntPtr.Zero;
        EnumWindows(delegate(IntPtr h, IntPtr l) {
            uint pid;
            GetWindowThreadProcessId(h, out pid);
            if (pid == id && caption(h).StartsWith("OrCAD Capture", StringComparison.OrdinalIgnoreCase))
            {
                handle = h;
                if (idle(caption(h)))
                    return false;
            }
            return true;
        }, IntPtr.Zero);
        return handle;
    }
    static async System.Threading.Tasks.Task<string> detect(Process proc, bool own)
    {
        IntPtr hidden = IntPtr.Zero;
        string result = null;
        try
        {
            var watch = Stopwatch.StartNew();
            while (watch.Elapsed.TotalSeconds < 75 && !proc.HasExited)
            {
                var h = window(proc.Id);
                if (h != IntPtr.Zero && (!own || idle(caption(h))))
                {
                    if (own && hidden != h)
                    {
                        ShowWindowAsync(h, 0);
                        hidden = h;
                    }
                    var reading = System.Threading.Tasks.Task.Run(() => scan(h));
                    if (await System.Threading.Tasks.Task.WhenAny(reading, System.Threading.Tasks.Task.Delay(8000)) !=
                        reading)
                        break;
                    result = await reading;
                    if (result != null)
                        break;
                }
                await System.Threading.Tasks.Task.Delay(450);
            }
        }
        finally
        {
            if (own && !proc.HasExited)
            {
                var h = window(proc.Id);
                if (h != IntPtr.Zero && idle(caption(h)))
                {
                    PostMessage(h, 0x0010, IntPtr.Zero, IntPtr.Zero);
                    proc.WaitForExit(45000);
                }
                if (!proc.HasExited && hidden != IntPtr.Zero)
                {
                    uint pid;
                    GetWindowThreadProcessId(hidden, out pid);
                    if (pid == proc.Id)
                        ShowWindowAsync(hidden, 5);
                }
            }
        }
        if (own && !proc.HasExited)
            throw new Exception(E("Capture 尚未退出，PID ", "Capture has not exited. PID ") + proc.Id +
                                E("。已暂停配置，请检查窗口提示。", ". Check the window before continuing."));
        if (result == null)
            throw new Exception(E("未读取到 Session Log，未写入。请检查 Capture 启动和许可状态后重试。",
                                  "Cannot read Session Log. Check startup and license. No changes."));
        return result;
    }
    bool locating;
    async void autoLocate(bool force, Action next)
    {
        if (locating)
            return;
        locating = true;
        var active = Controls.Cast<Control>().Where(c => c.Enabled).ToList();
        try
        {
            foreach (var c in active)
                c.Enabled = false;
            state.Text = T("正在后台识别 Capture 配置…");
            await locate(force);
        }
        catch (Exception ex)
        {
            state.Text = ex.Message;
            return;
        }
        finally
        {
            foreach (var c in active)
                c.Enabled = true;
            locating = false;
        }
        try
        {
            if (next != null)
                next();
        }
        catch (Exception ex)
        {
            MessageBox.Show(ex.Message, title);
        }
    }
    async System.Threading.Tasks.Task locate(bool force)
    {

        if (!force && File.Exists(val(1)) && captures().Length == 0)
        {
            state.Text = E("已识别 ", "Detected ") + val(1);
            return;
        }
        string version = ver.Text;
        string bin = @"C:\Cadence\SPB_" +
                     (version.EndsWith(".0") ? version.Substring(0, version.Length - 2) : version) +
                     @"\tools\bin\Capture.exe";
        var procs = captures();
        foreach (var p in procs)
        {
            if (!p.HasExited && p.MainWindowHandle == IntPtr.Zero && window(p.Id) == IntPtr.Zero)
            {
                state.Text = T("等待 Capture 后台进程退出…");
                if (!await System.Threading.Tasks.Task.Run(() => p.WaitForExit(8000)))
                    throw new Exception(
                        E("Capture 后台进程仍在运行，PID ", "Capture is running in the background. PID ") + p.Id +
                        E("。未启动第二个实例，未写入。请检查启动或许可提示。",
                          ". No changes. Check startup and license dialogs."));
            }
        }
        procs = captures();
        if (!force && File.Exists(val(1)) && procs.Length == 0)
            return;
        if (procs.Length > 1)
            throw new Exception(E("请只保留一个目标 Capture 窗口。", "Leave only one Capture window open."));
        bool own = procs.Length == 0;
        Process proc;
        if (own)
        {
            if (!File.Exists(bin))
            {
                using (var pick = new OpenFileDialog { Title = E("选择要启动的 Capture.exe", "Choose Capture.exe"),
                                                       Filter = "OrCAD Capture|Capture.exe" })
                {
                    if (pick.ShowDialog() != DialogResult.OK)
                        throw new OperationCanceledException(E("已取消。", "Cancelled."));
                    bin = pick.FileName;
                }
            }
            proc = Process.Start(new ProcessStartInfo(bin) { WorkingDirectory = Path.GetDirectoryName(bin),
                                                             UseShellExecute = false,
                                                             WindowStyle = ProcessWindowStyle.Hidden });
        }
        else
        {
            proc = procs[0];
            if (version != T("自定义路径") && File.Exists(bin) &&
                !String.Equals(proc.MainModule.FileName, bin, StringComparison.OrdinalIgnoreCase))
                throw new Exception(E("正在运行的 Capture 和所选版本不一致。", "Running Capture version differs."));
        }
        if (proc == null)
            throw new Exception(E("无法连接 Capture。", "Cannot connect to Capture."));
        setRoot(own ? bin : proc.MainModule.FileName);
        string path;
        using (proc)
        {
            path = await System.Threading.Tasks.Task.Run(() => detect(proc, own));
            if (!proc.HasExited && (window(proc.Id) != IntPtr.Zero || proc.MainWindowHandle != IntPtr.Zero))
            {
                boxes[1].Text = path;
                throw new Exception(E("已识别路径。现有工程或窗口仍在运行，未写入。请保存工程并退出后重试。",
                                      "Save your project and exit Capture. No changes made."));
            }
        }
        closed();
        boxes[1].Text = path;
        state.Text = E("已从 Session Log 识别 ", "Session Log: ") + path;
    }
    string folderFor(int i)
    {
        string v = val(i);
        if (v != "")
            return v;
        string[] defaults = { @"share\pcb\pcb_lib\symbols", @"tools\capture\library", @"tools\capture\samples" };
        return Path.Combine(rootDir, defaults[i - 3]);
    }
    string rootDir;
    void setRoot(string bin)
    {
        var folder = Directory.GetParent(Path.GetFullPath(bin)).Parent.Parent;
        rootDir = folder.FullName;
        boxes[2].Text = Path.Combine(rootDir, @"tools\capture\samples\Benchacc_Allegro.dbc");
        dbcBox.Text = Path.Combine(rootDir, "CIS");
    }
    string databaseId()
    {
        return mysql   ? linkMy.dsn()
               : reuse ? "QS_" + Guid.NewGuid().ToString("N").Substring(0, 10)
                       : My.validName(Path.GetFileNameWithoutExtension(val(0)));
    }
    string profile(string id)
    {
        if (String.IsNullOrEmpty(rootDir) || !File.Exists(Path.Combine(rootDir, @"tools\bin\Capture.exe")))
            throw new Exception(E("找不到所选版本的 Capture 安装目录。", "Capture installation not found."));
        return !reuse ? Path.Combine(rootDir, "CIS", mysql ? "MySQL" : "Access",
                                     Guid.NewGuid().ToString("N").Substring(0, 12), id + ".dbc")
                      : Path.Combine(rootDir, "CIS", id, "CIS.dbc");
    }
    static void groupIni(string file)
    {
        byte[] raw = File.ReadAllBytes(file);
        Encoding e = Encoding.GetEncoding(28591);
        int offset = 0;
        if (raw.Length >= 2 && raw[0] == 255 && raw[1] == 254)
        {
            offset = 2;
            e = Encoding.Unicode;
        }
        else if (raw.Length >= 3 && raw[0] == 239 && raw[1] == 187 && raw[2] == 191)
            offset = 3;
        string text = e.GetString(raw, offset, raw.Length - offset);
        string nl = text.Contains("\r\n") ? "\r\n" : "\n";
        var blocks = new string[5];
        var rest = new StringBuilder();
        var headers = System.Text.RegularExpressions.Regex.Matches(text, @"(?m)^[ \t]*\[([^\]\r\n]+)\][^\r\n]*");
        if (headers.Count == 0)
            throw new Exception(E("未识别 INI 分节。", "Invalid INI sections."));
        rest.Append(text.Substring(0, headers[0].Index));
        for (int i = 0; i < headers.Count; i++)
        {
            var m = headers[i];
            string name = m.Groups[1].Value.Trim();
            int k = Array.FindIndex(sections5, n => n.Equals(name, StringComparison.OrdinalIgnoreCase));
            string chunk =
                text.Substring(m.Index, (i + 1 == headers.Count ? text.Length : headers[i + 1].Index) - m.Index);
            if (k < 0)
                rest.Append(chunk);
            else
            {
                if (blocks[k] != null)
                    throw new Exception(E("存在重复配置段 [", "Duplicate section [") + name +
                                        E("]，已停止。", "]. Stopped."));
                blocks[k] = chunk.TrimEnd('\r', '\n') + nl;
            }
        }
        byte[] body = e.GetBytes(string.Concat(blocks) + rest);
        using (var fs = new FileStream(file, FileMode.Create, FileAccess.Write, FileShare.None))
        {
            fs.Write(raw, 0, offset);
            fs.Write(body, 0, body.Length);
        }
    }
    static void verifyIni(string file, string[] expected)
    {
        for (int i = 0; i < 5; i++)
            if (expected[i] != null && readIni(file, sections5[i], keys5[i]) != expected[i])
                throw new Exception(E("回读不一致 [", "Verification failed [") + sections5[i] + "] " + keys5[i]);
    }
    static string resultText(string file)
    {
        string s = "";
        for (int i = 0; i < 5; i++)
            s += "[" + sections5[i] + "]\r\n" + keys5[i] + "=" + readIni(file, sections5[i], keys5[i]) + "\r\n";
        return s;
    }
    Q()
    {
        Text = title;
        Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
        Font = new Font("Segoe UI", 10);
        BackColor = Color.FromArgb(249, 248, 244);
        ForeColor = Color.FromArgb(26, 54, 63);
        AutoScroll = true;
        ClientSize = new Size(760, Math.Min(742, Screen.PrimaryScreen.WorkingArea.Height - 55));
        FormBorderStyle = FormBorderStyle.FixedSingle;
        MaximizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleMode = AutoScaleMode.Dpi;
        put(new Label(), 26, 17, 250, 42, T("CIS配置助手")).Font = new Font(Font.FontFamily, 16, FontStyle.Bold);
        put(new Label(), 29, 63, 480, 24, "OrCAD Capture   /   Access · MySQL · ODBC").Font =
            new Font(Font.FontFamily, 9);
        put(new Label(), 30, 104, 112, 28, T("Capture 版本"));
        put(ver, 145, 100, 190, 30, "");
        ver.DropDownStyle = ComboBoxStyle.DropDownList;

        btn(612, 25, 118, T("帮助   F1"), help);
        KeyPreview = true;
        KeyDown += delegate(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.F1)
            {
                e.Handled = true;
                help();
            }
        };
        string[] names = { T("数据库 / DSN"), T("INI 自动识别"), T("建库模板"),
                           T("PCB 封装库"),   T("原理图符号库"), "Datasheet" };
        IntPtr cueResult;
        for (int i = 0; i < 6; i++)
        {
            int j = i, y = i == 2 ? 594 : 150 + 46 * i;
            put(new Label(), 30, y + 3, 114, 28, names[i]);
            boxes[i] = put(new TextBox(), 145, y, 494, 30, "");
            if (j >= 3)
                SendMessageTimeout(boxes[i].Handle, 0x1501, (IntPtr)1,
                                   new StringBuilder(T("留空使用 Cadence 自带目录")), 2, 200, out cueResult);
            if (j == 1 || j == 2)
            {
                boxes[i].ReadOnly = true;
                boxes[i].Width = j == 1 ? 478 : 585;
                if (j == 1)
                    btn(632, y - 4, 98, T("重新识别"), delegate { autoLocate(true, loadDirs); });
                continue;
            }
            var browse = btn(650, y - 4, 80, T("浏览"), delegate {
                if (j == 0 && remote)
                    return;
                if (j < 3)
                {
                    using (var d = new OpenFileDialog())
                    {
                        d.Filter = new[] { "Access|*.accdb;*.mdb", "Capture|*.ini", "CIS XML|*.dbc" }[j];
                        if (d.ShowDialog() == DialogResult.OK)
                            boxes[j].Text = d.FileName;
                    }
                }
                else
                    using (var d = new FolderBrowserDialog())
                    {
                        if (d.ShowDialog() == DialogResult.OK)
                            boxes[j].Text = d.SelectedPath;
                    }
            });
            if (i == 0)
                source.SelectedIndexChanged += delegate
                {
                    browse.Visible = !remote;
                };
        }
        boxes[0].TextChanged += delegate
        {
            settings.Clear();
        };
        ver.SelectedIndexChanged += delegate
        {
            string v = ver.Text;
            boxes[1].Clear();
            if (v != T("自定义路径"))
            {
                string candidate = Path.Combine(home, v, "Capture.ini");
                if (File.Exists(candidate) && File.Exists(readIni(candidate, "Part Management", "Configuration File")))
                    boxes[1].Text = candidate;
            }
            loadDirs();
            if (v == T("自定义路径"))
            {
                rootDir = null;
                boxes[2].Clear();
                return;
            }
            setRoot(@"C:\Cadence\SPB_" + (v.EndsWith(".0") ? v.Substring(0, v.Length - 2) : v) +
                    @"\tools\bin\Capture.exe");
        };
        ver.Items.Add("17.4.0");
        ver.Items.Add("17.2.0");
        if (Directory.Exists(home))
            foreach (string p in Directory.GetDirectories(home))
            {
                string n = Path.GetFileName(p);
                if (File.Exists(Path.Combine(p, "Capture.ini")) && !ver.Items.Contains(n))
                    ver.Items.Add(n);
            }
        ver.Items.Add(T("自定义路径"));
        ver.SelectedIndex = 0;
        put(state, 30, 478, 700, 55,
            E("原理图显示项按表设置，默认电阻显示值、芯片显示料号。请核对库目录及显示规则。\n背景留空保持原色。保存前" +
              "请关闭 Capture。按 F1 查看帮助。",
              "Check paths before applying."))
            .Font = new Font(Font.FontFamily, 9);
btn(30,545,120,T("新建标准库"),delegate{using(var d=new SaveFileDialog()){d.Filter="Access|*.accdb|Access 2003|*.mdb";d.FileName="CIS";if(d.ShowDialog()==DialogResult.OK){
            source.SelectedIndex = 0;
            create(d.FileName);
            boxes[0].Text = d.FileName;}
    }
});
btn(159, 545, 104, T("恢复 INI"), restore);
btn(272, 545, 129, T("原理图显示项"), choose);
controls();
btn(410, 545, 139, T("预检配置"), delegate { run(false); });
var ok = btn(560, 545, 170, T("一键配置 CIS"), delegate { run(true); });
ok.BackColor = Color.FromArgb(154, 43, 37);
ok.ForeColor = Color.White;
chatUI();
LanguageMenu();
FormClosing += delegate(object sender, FormClosingEventArgs e)
{
    if (locating && e.CloseReason == CloseReason.UserClosing)
    {
        e.Cancel = true;
        state.Text = E("请等待后台识别和退出完成。", "Wait for detection to finish.");
    }
};
state.Text = T("Intro");
}
string val(int i)
{
    return boxes[i].Text.Trim().Trim('"');
}
static string conn(string p)
{
    return new OleDbConnectionStringBuilder { Provider = "Microsoft.ACE.OLEDB.12.0", DataSource = p }.ConnectionString;
}
static void create(string p)
{
    if (File.Exists(p))
        throw new Exception(E("请选择新文件名，已有数据库不会被覆盖。", "Choose a new file name. No overwrite."));
    dynamic cat = Activator.CreateInstance(Type.GetTypeFromProgID("ADOX.Catalog"));
    try
    {
        cat.Create(conn(p) +
                   (p.EndsWith(".mdb", StringComparison.OrdinalIgnoreCase) ? ";Jet OLEDB:Engine Type=5" : ""));
        cat.ActiveConnection.Close();
    }
    finally
    {
        Marshal.FinalReleaseComObject(cat);
    }
    using (var c = new OleDbConnection(conn(p)))
    {
        c.Open();
        new OleDbCommand("CREATE TABLE [Parts] ([Part_Number] TEXT(100) PRIMARY KEY,[Part_Type] TEXT(255),[Value] " +
                         "TEXT(255),[Schematic_Part] TEXT(255),[PCB_Footprint] TEXT(255),[Description] " +
                         "TEXT(255),[Datasheet] TEXT(255))",
                         c)
            .ExecuteNonQuery();
    }
}
static string norm(string n)
{
    return n.ToLowerInvariant().Replace("_", "").Replace(" ", "").Replace("-", "");
}
XmlDocument make(string db, string template, string name, out string report)
{
    var x = new XmlDocument();
    x.XmlResolver = null;
    x.Load(template);
    var root = x.DocumentElement;
    if (root.Name != "CFGManager" || root["DSNName"] == null || root["DbTableCfg"] == null)
        throw new Exception(E("模板格式不兼容。", "Incompatible template."));
    root["DSNName"].InnerText = name;
    var t = root["DbTableCfg"];
    var fields = t.SelectNodes("DbFieldDef").Cast<XmlElement>().ToDictionary(f => norm(f["DBFieldName"].InnerText));
    foreach (XmlNode n in root.SelectNodes("DbTableCfg|RefDesAssoc|SelectedICASupList"))
        root.RemoveChild(n);
    foreach (XmlNode n in t.SelectNodes("DbFieldDef"))
        t.RemoveChild(n);
    int count = 0;
    report = "";
    {
        foreach (var pair in schema(db, remote))
        {
            string table = pair.Key;
            var cols = pair.Value;
            var missing =
                new[] { "partnumber", "parttype", "value", "schematicpart" }.Except(cols.Select(norm)).ToArray();
            if (missing.Length > 0)
            {
                report +=
                    E("跳过 ", "Skipped ") + table + E("，缺少 ", ", missing ") + string.Join(", ", missing) + "\n";
                continue;
            }
            var u = (XmlElement)t.CloneNode(true);
            u.SetAttribute("indx", (count++).ToString());
            u["TableName"].InnerText = table;
            root.AppendChild(u);
            int j = 0;
            foreach (string col in cols)
            {
                string k = norm(col);
                if (k == "pcbfootprint")
                    k = "allegropcbfootprint";
                if (!new[] { "partnumber", "parttype", "value", "schematicpart", "allegropcbfootprint", "description",
                             "datasheet" }
                         .Contains(k))
                    continue;
                var f = (XmlElement)fields[k].CloneNode(true);
                f.SetAttribute("indx", (j++).ToString());
                f["DBFieldName"].InnerText = col;
                f["ICAFieldName"].InnerText = "";
                if (k == "value" || k == "partnumber")
                {
                    int mode = settings.ContainsKey(table) ? settings[table] : preset(table);
                    f["Visibility"].InnerText = mode == 4                                     ? "0"
                                                : mode == 2 || mode == (k == "value" ? 0 : 1) ? "1"
                                                                                              : "2";
                    f["Ignore"].InnerText = "0";
                }
                if (k == "datasheet")
                    f["Browse"].InnerText = "1";
                u.AppendChild(f);
            }
            report +=
                table + "  ·  " + j + E(" 个映射字段", " mapped fields") +
                (cols.Select(norm).Any(a => a.EndsWith("pcbfootprint")) ? ""
                                                                        : E("（无 PCB 封装）", " (no footprint)")) +
                "\n";
        }
    }
    if (count == 0)
        throw new Exception(E("未找到兼容表。需要 Part_Number、Part_Type、Value、Schematic_Part。\n",
                              "No compatible table. Required: Part_Number, Part_Type, Value, Schematic_Part.\n") +
                            report);
    if (mysql)
        My.sync(x, linkMy.connection(My.Driver(), null), linkMy.Database);
    return x;
}
[DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
static extern bool WritePrivateProfileString(string s, string k, string v, string file);
[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
static extern int GetPrivateProfileString(string s, string k, string d, StringBuilder v, int size, string file);
static readonly string[] dirs = { "Allegro Footprints", "Part Library Directories", "CIS Browse Directories" };
static string readIni(string p, string section, string key)
{
    var b = new StringBuilder(4096);
    GetPrivateProfileString(section, key, "", b, 4096, p);
    return b.ToString();
}
void loadDirs()
{
    string p = val(1);
    if (!File.Exists(p))
    {
        dbcBox.Clear();
        for (int i = 3; i < 6; i++)
            boxes[i].Clear();
        return;
    }
    for (int i = 0; i < 3; i++)
        boxes[i + 3].Text = readIni(Path.GetFullPath(p), dirs[i], "Dir0");
    state.Text =
        E("已读取所选 INI 的三个 Dir0。更换数据库不会覆盖这些路径。\n修改后可单独保存库路径，或随 CIS 一起保存。",
          "Library paths loaded from INI.");
}
string[] pathsFor(string ini)
{
    if (!File.Exists(ini) || !Path.GetFileName(ini).Equals("Capture.ini", StringComparison.OrdinalIgnoreCase))
        throw new Exception(E("请重新识别 Session Log。", "Detect INI again."));
    string[] a = Enumerable.Range(3, 3).Select(i => folderFor(i)).ToArray();
    for (int i = 0; i < 3; i++)
    {
        string p = a[i];
        if (!Path.IsPathRooted(p) || !Directory.Exists(p))
            throw new Exception(E("目录无效 [", "Invalid folder [") + dirs[i] + "]\n" + p);
    }
    return a;
}
static void writeDirs(string file, string[] a)
{
    for (int i = 0; i < 3; i++)
    {
        if (String.IsNullOrWhiteSpace(a[i]))
            throw new Exception(E("三个目录均为必填项。", "Three folders required."));
        if (!WritePrivateProfileString(dirs[i], "Dir0", a[i], file) || readIni(file, dirs[i], "Dir0") != a[i])
            throw new Exception(E("写入或回读失败 [", "Verification failed [") + dirs[i] + "]");
    }
}
void saveDirs()
{
    autoLocate(false, saveDirsCore);
}
void saveDirsCore()
{
    closed();
    string file = Path.GetFullPath(val(1));
    var a = pathsFor(file);
    closed();
    string backup = file + "." + DateTime.Now.ToString("yyyyMMddHHmmssfff") + ".bak";
    File.Copy(file, backup);
    try
    {
        writeDirs(file, a);
        groupIni(file);
        verifyIni(file, new[] { null, null, a[0], a[1], a[2] });
    }
    catch
    {
        File.Copy(backup, file, true);
        throw;
    }
    MessageBox.Show(E("库路径已保存并回读验证。\n", "Paths saved and verified.\n") + file +
                        E("\nPCB 封装：", "\nFootprints: ") + a[0] + E("\n原理图符号：", "\nSymbols: ") + a[1] +
                        "\nDatasheet：" + a[2] + E("\n备份：", "\nBackup: ") + backup,
                    title);
}
static void patch(string file, string dbc, string[] paths)
{
    string[] sections = { "Part Management", "Footprint Viewer Type", "Allegro Footprints", "Part Library Directories",
                          "CIS Browse Directories" };
    writeDirs(file, paths);
    for (int i = 0; i < 2; i++)
    {
        string key = i == 0   ? "Configuration File"
                     : i == 1 ? "Type"
                              : "Dir0",
               value = i == 0   ? dbc
                       : i == 1 ? "Allegro"
                                : paths[i - 2];
        var buf = new StringBuilder(4096);
        if (!WritePrivateProfileString(sections[i], key, value, file))
            throw new Exception(E("写入失败 ", "Write failed: ") + sections[i]);
        GetPrivateProfileString(sections[i], key, "", buf, 4096, file);
        if (buf.ToString() != value)
            throw new Exception(E("路径回读不一致，请检查字符编码。", "Check path encoding."));
    }
    groupIni(file);
    verifyIni(file, new[] { dbc, "Allegro", paths[0], paths[1], paths[2] });
}
static Process[] captures()
{
    int session = Process.GetCurrentProcess().SessionId;
    return Process.GetProcessesByName("Capture").Where(p => !p.HasExited && p.SessionId == session).ToArray();
}
static void closed()
{
    if (captures().Length > 0)
        throw new Exception(T("请保存工程并退出 Capture。"));
}
void restore()
{
    autoLocate(false, restoreCore);
}
void restoreCore()
{
    closed();
    string ini = Path.GetFullPath(val(1));
    using (var d = new OpenFileDialog())
    {
        d.InitialDirectory = Path.GetDirectoryName(ini);
        d.Filter = E("配置备份|", "Backup|") + Path.GetFileName(ini) + ".*.bak";
        if (d.ShowDialog() == DialogResult.OK &&
            MessageBox.Show(E("恢复到 ", "Restore ") + ini +
                                E("？当前文件也会备份。", "? The current file will be backed up."),
                            title, MessageBoxButtons.YesNo) == DialogResult.Yes)
        {
            File.Copy(ini, ini + "." + DateTime.Now.ToString("yyyyMMddHHmmssfff") + ".bak");
            File.Copy(d.FileName, ini, true);
            loadDirs();
            state.Text = E("已恢复 INI。生成的 DBC 和用户 DSN 仍保留。", "INI restored. DBC and DSN retained.");
        }
    }
}
void run(bool apply)
{
    if (mysql && linkMy.Password.Length == 0)
    {
        mysqlForm();
        if (linkMy.Password.Length == 0)
            return;
    }
    autoLocate(false, delegate { runCore(apply); });
}
void runCore(bool apply, Job planned = null)
{
    string color = planned == null ? hex.Text : planned.bg ?? "";
    string db = remote ? selected() : Path.GetFullPath(val(0)), ini = Path.GetFullPath(val(1)),
           template = Path.GetFullPath(val(2));
    if (!remote && (!File.Exists(db) || !new[] { ".accdb", ".mdb" }.Contains(Path.GetExtension(db).ToLowerInvariant())))
        throw new Exception(T("请选择 数据库 / DSN。"));
    if (!File.Exists(ini) || !Path.GetFileName(ini).Equals("Capture.ini", StringComparison.OrdinalIgnoreCase))
        throw new Exception(E("请重新识别 Session Log。", "Detect INI again."));
    if (!File.Exists(template))
        throw new Exception(E("当前安装缺少内置模板：\n", "Missing template:\n") + template);
    string[] paths = pathsFor(ini);
    string id = planned != null ? planned.genId : databaseId(), report;
    if (color != "")
        parse(color);
    var x = make(db, template, reuse ? db : id, out report);
    if (ver.Text != T("自定义路径") &&
        (x.DocumentElement["CISVersion"] == null ||
         !x.DocumentElement["CISVersion"].InnerText.EndsWith(
             ver.Text.EndsWith(".0") ? ver.Text.Substring(0, ver.Text.Length - 2) : ver.Text)))
        throw new Exception(E("模板版本不匹配，请选择对应版本的 DBC 模板。", "Template version mismatch."));
    string dll = remote ? null
                        : Registry.GetValue(@"HKEY_LOCAL_MACHINE\SOFTWARE\ODBC\ODBCINST.INI\" + driver, "Driver", null)
                              as string;
    if (!remote && !File.Exists(dll))
        throw new Exception(E("缺少 64 位 Access ODBC 驱动。", "Install the 64-bit Access ODBC driver."));
    if (!apply)
    {
        if (mysql)
            report = My.check(id, linkMy.connection(My.Driver(), null), x, null) + report;
        MessageBox.Show(report + "\nINI " + ini + E("\n封装 ", "\nFootprints ") + paths[0] +
                            E("\n符号 ", "\nSymbols ") + paths[1] + E("\n资料 ", "\nDocuments ") + paths[2] +
                            E("\n模板 ", "\nTemplate ") + x.DocumentElement["CISVersion"].InnerText,
                        title);
        return;
    }
    closed();
    string dbc = planned == null ? profile(id) : planned.values[0];
    Directory.CreateDirectory(Path.GetDirectoryName(dbc));
    string backup = ini + "." + DateTime.Now.ToString("yyyyMMddHHmmssfff") + ".bak";
    var undo = reuse ? null : new DsnBackup(id, mysql ? null : db);
    bool wroteMy = false;
    File.Copy(ini, backup);
    bool started = false, createdDbc = false;
    try
    {
        using (var stream = new FileStream(dbc, FileMode.CreateNew))
        {
            createdDbc = true;
            x.Save(stream);
        }
        if (xml(dbc).DocumentElement["DSNName"].InnerText != (reuse ? db : id))
            throw new Exception(E("DBC 数据源回读失败。", "DBC verification failed."));
        if (mysql)
        {
            wroteMy = true;
            linkMy.register(id);
            OdbcConnection.ReleaseObjectPool();
            report =
                E("仅凭 DSN 登录成功。", "DSN login OK.") + Environment.NewLine + My.check(id, My.onlyDsn(id), x, null);
        }
        else if (!remote)
        {
            wroteMy = true;
            using (var k = Registry.CurrentUser.CreateSubKey(reg + id))
            {
                k.SetValue("QiusuoManaged", "1");
                k.SetValue("Driver", dll);
                k.SetValue("DBQ", db);
                k.SetValue("DefaultDir", Path.GetDirectoryName(db));
                k.SetValue("DriverId", 25);
            }
            using (var k = Registry.CurrentUser.CreateSubKey(reg + "ODBC Data Sources")) k.SetValue(id, driver);
            using (var c = new OdbcConnection(My.onlyDsn(id)))
            {
                c.Open();
                if (!Path.GetFullPath(c.Database).Equals(db, StringComparison.OrdinalIgnoreCase))
                    throw new Exception(E("ODBC 路径校验失败。", "ODBC path mismatch."));
            }
        }
        closed();
        started = true;
        if (!reuse && readIni(ini, "Part Management", "Connect") != "")
        {
            if (!WritePrivateProfileString("Part Management", "Connect", null, ini) ||
                readIni(ini, "Part Management", "Connect") != "")
                throw new Exception(E("无法清除旧连接缓存。", "Cannot clear cached connection."));
        }
        patch(ini, dbc, paths);
        foreach (string key in new[] { "UseDatabaseProvidedQualifier", "Field Qualifier", "Table Qualifier" })
        {
            string v = key.StartsWith("Use") ? "TRUE" : ((char)96).ToString();
            if (mysql || (!remote && readIni(ini, "Part Management", "Table Qualifier") == ((char)96).ToString()))
            {
                if (!WritePrivateProfileString("Part Management", key, mysql ? v : null, ini))
                    throw new Exception(E("无法设置 ", "Cannot set ") + key);
            }
        }
        paintIni(ini, color);
    }
    catch
    {
        if (started)
            File.Copy(backup, ini, true);
        if (wroteMy)
            undo.rollback();
        if (createdDbc)
            File.Delete(dbc);
        throw;
    }
    dbcBox.Text = dbc;
    if (reuse)
        id = db;
    state.Text = E("ODBC 已连接  ·  ", "ODBC connected · ") + id +
                 E("  ·  打开原理图，按 Z 验证。\n", " · Press Z in a schematic.\n") + dbc;
    MessageBox.Show(resultText(ini) + "\n" + report + "\nDSN  " + id + E("\n备份  ", "\nBackup: ") + backup +
                        E("\n请打开 Capture CIS，按 Z 核对元件。", "\nOpen Capture CIS and press Z."),
                    title);
}
[STAThread]
static void Main(string[] args)
{
    Application.EnableVisualStyles();

    try
    {
        if (!Application.ExecutablePath.Equals(exe, StringComparison.OrdinalIgnoreCase))
            install();
        else if (args.Contains("/remove"))
            remove();
        else
            do
            {
                restart = false;
                using (var form = new Q()) Application.Run(form);
                if (restart)
                    Choice.index = ReadLanguage();
            } while (restart);
    }
    catch (Exception e)
    {
        MessageBox.Show(e.Message, title);
    }
}
}
