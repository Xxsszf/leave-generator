using System;
using System.IO;
using System.IO.Compression;
using System.Xml;
using System.Text;
using System.Text.RegularExpressions;
using System.Collections.Generic;
using System.Globalization;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using System.Diagnostics;
using System.Reflection;
using System.Runtime.InteropServices;

[assembly: AssemblyTitle("公假单生成器")]
[assembly: AssemblyDescription("导入名单、填写活动内容，按参与证明示例生成 Word 公假单")]
[assembly: AssemblyVersion("1.3.0.0")]

namespace LeaveGenerator {
    public class Student {
        public string Academy { get; set; }
        public string Name { get; set; }
        public Student(string academy, string name) { Academy = academy; Name = name; }
    }
    public class Roster {
        public List<Student> Students = new List<Student>();
        public string SheetName;
        public int AcademyCount {
            get { var set = new HashSet<string>(); foreach (var s in Students) set.Add(s.Academy); return set.Count; }
        }
    }
    public static class Engine {
        private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string TemplateBase64 = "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";
        private static XmlDocument Xml(string content) {
            var d = new XmlDocument(); d.PreserveWhitespace = true; d.XmlResolver = null;
            var settings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null, MaxCharactersInDocument = 30000000 };
            using (var sr = new StringReader(content)) using (var xr = XmlReader.Create(sr, settings)) d.Load(xr);
            return d;
        }
        private static string ReadEntry(ZipArchive zip, string path) {
            var entry = zip.GetEntry(path);
            if (entry == null) throw new InvalidDataException("文件缺少必要内容，请确认文件格式正确。");
            if (entry.Length > 30000000) throw new InvalidDataException("名单文件内容过大，请只保留需要的名单。");
            using (var stream = entry.Open()) using (var reader = new StreamReader(stream, Encoding.UTF8, true)) return reader.ReadToEnd();
        }
        private static string LocalText(XmlNode node) {
            var sb = new StringBuilder();
            foreach (XmlNode t in node.SelectNodes(".//*[local-name()='t']")) sb.Append(t.InnerText);
            return sb.ToString();
        }
        private static string Header(string text) { return Regex.Replace(text ?? "", @"[^\p{L}\p{Nd}]", ""); }
        private static bool AcademyHeader(string text) {
            return Array.IndexOf(new[] { "学院", "学院全称", "所在学院", "所属学院", "二级学院", "院系", "学院名称" }, Header(text)) >= 0;
        }
        private static bool NameHeader(string text) {
            return Array.IndexOf(new[] { "姓名", "学生姓名", "名字" }, Header(text)) >= 0;
        }
        private static Roster Extract(List<Dictionary<int,string>> rows, List<int> numbers, string sheet) {
            int academy = -1, name = -1, headerIndex = -1;
            for (int i = 0; i < Math.Min(rows.Count, 30); i++) {
                int a = -1, n = -1;
                foreach (var cell in rows[i]) { if (AcademyHeader(cell.Value)) a = cell.Key; if (NameHeader(cell.Value)) n = cell.Key; }
                if (a >= 0 && n >= 0) { academy = a; name = n; headerIndex = i; break; }
            }
            if (headerIndex < 0) return null;
            var result = new Roster { SheetName = sheet };
            var seen = new Dictionary<string,int>();
            for (int i = headerIndex + 1; i < rows.Count; i++) {
                string a, n;
                rows[i].TryGetValue(academy, out a); rows[i].TryGetValue(name, out n);
                a = (a ?? "").Trim(); n = (n ?? "").Trim();
                if (a.Length == 0 && n.Length == 0) continue;
                if (a.Length == 0 || n.Length == 0) throw new InvalidDataException("工作表“" + sheet + "”第 " + numbers[i] + " 行缺少" + (a.Length == 0 ? "学院" : "姓名") + "，请补全后重新导入。");
                if (a.Length > 100 || n.Length > 60) throw new InvalidDataException("第 " + numbers[i] + " 行的学院或姓名过长，请检查列内容。");
                string key = a + "\0" + n;
                if (seen.ContainsKey(key)) throw new InvalidDataException("发现重复名单：" + a + " / " + n + "（第 " + seen[key] + "、" + numbers[i] + " 行）。请核对后重新导入。");
                seen.Add(key, numbers[i]); result.Students.Add(new Student(a,n));
            }
            return result;
        }
        public static Roster LoadRoster(string path) {
            if (!File.Exists(path)) throw new FileNotFoundException("名单文件不存在，请重新选择。");
            if (new FileInfo(path).Length > 50000000) throw new InvalidDataException("名单文件超过 50 MB，请另存仅包含名单的文件。");
            var ext = Path.GetExtension(path).ToLowerInvariant();
            if (ext == ".csv") return LoadCsv(path);
            if (ext != ".xlsx") throw new InvalidDataException("请选择 .xlsx 或 .csv 文件。旧版 .xls 请先在 Excel 中另存为 .xlsx。");
            using (var file = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var zip = new ZipArchive(file, ZipArchiveMode.Read)) {
                var strings = new List<string>();
                if (zip.GetEntry("xl/sharedStrings.xml") != null) {
                    var sd = Xml(ReadEntry(zip,"xl/sharedStrings.xml"));
                    foreach (XmlNode si in sd.SelectNodes("/*[local-name()='sst']/*[local-name()='si']")) strings.Add(LocalText(si));
                }
                var workbook = Xml(ReadEntry(zip,"xl/workbook.xml"));
                var rels = Xml(ReadEntry(zip,"xl/_rels/workbook.xml.rels"));
                var targets = new Dictionary<string,string>();
                foreach (XmlNode rel in rels.DocumentElement.ChildNodes) {
                    if (rel.Attributes == null || rel.Attributes["Id"] == null) continue;
                    if (rel.Attributes["TargetMode"] != null && rel.Attributes["TargetMode"].Value == "External") continue;
                    targets[rel.Attributes["Id"].Value] = rel.Attributes["Target"].Value;
                }
                var matches = new List<Roster>();
                foreach (XmlNode sheet in workbook.SelectNodes("//*[local-name()='sheets']/*[local-name()='sheet']")) {
                    string id = sheet.Attributes["id", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"].Value;
                    if (!targets.ContainsKey(id)) continue;
                    string target = targets[id].Replace('\\','/');
                    string sheetPath = target.StartsWith("/") ? target.TrimStart('/') : new Uri(new Uri("http://local/xl/"),target).AbsolutePath.TrimStart('/');
                    var doc = Xml(ReadEntry(zip,sheetPath));
                    var rows = new List<Dictionary<int,string>>(); var nums = new List<int>();
                    foreach (XmlNode row in doc.SelectNodes("//*[local-name()='sheetData']/*[local-name()='row']")) {
                        var cells = new Dictionary<int,string>(); int next = 0;
                        foreach (XmlNode cell in row.SelectNodes("*[local-name()='c']")) {
                            int col = next;
                            if (cell.Attributes["r"] != null) {
                                col = 0; foreach (char ch in cell.Attributes["r"].Value) { if (ch < 'A' || ch > 'Z') break; col = col * 26 + ch - 'A' + 1; } col--;
                            }
                            next = col + 1;
                            string type = cell.Attributes["t"] == null ? "" : cell.Attributes["t"].Value;
                            XmlNode v = cell.SelectSingleNode("*[local-name()='v']");
                            string value = v == null ? "" : v.InnerText;
                            if (type == "s") { int index; if (!int.TryParse(value,out index) || index < 0 || index >= strings.Count) throw new InvalidDataException("Excel 文本索引异常，请重新另存文件。"); value = strings[index]; }
                            else if (type == "inlineStr") value = LocalText(cell);
                            cells[col] = value;
                        }
                        rows.Add(cells);
                        int rowNumber; nums.Add(row.Attributes["r"] != null && int.TryParse(row.Attributes["r"].Value,out rowNumber) ? rowNumber : rows.Count);
                    }
                    Roster roster = Extract(rows, nums, sheet.Attributes["name"].Value);
                    if (roster != null && roster.Students.Count > 0) matches.Add(roster);
                }
                if (matches.Count > 1) throw new InvalidDataException("多个工作表中都发现了名单。请把本次需要的名单单独另存为一个 Excel 文件，避免误选或漏人。");
                if (matches.Count == 1) return matches[0];
                throw new InvalidDataException("未找到有效名单。请在表格前 30 行设置“学院”和“姓名”两列表头，并在下方填写名单。");
            }
        }
        private static Roster LoadCsv(string path) {
            byte[] bytes = File.ReadAllBytes(path); string text;
            try { text = new UTF8Encoding(false,true).GetString(bytes).TrimStart('\uFEFF'); }
            catch (DecoderFallbackException) { text = Encoding.GetEncoding(936).GetString(bytes); }
            var rows = new List<Dictionary<int,string>>(); var nums = new List<int>();
            var fields = new List<string>(); var field = new StringBuilder(); bool quote = false; int line = 1, startLine = 1;
            for (int i = 0; i <= text.Length; i++) {
                char ch = i == text.Length ? '\n' : text[i];
                if (ch == '"') {
                    if (quote && i+1 < text.Length && text[i+1] == '"') { field.Append('"'); i++; }
                    else quote = !quote;
                } else if (ch == ',' && !quote) { fields.Add(field.ToString()); field.Clear(); }
                else if ((ch == '\r' || ch == '\n') && !quote) {
                    if (ch == '\r' && i+1 < text.Length && text[i+1] == '\n') i++;
                    fields.Add(field.ToString()); field.Clear();
                    var row = new Dictionary<int,string>(); for (int k=0;k<fields.Count;k++) row[k]=fields[k];
                    rows.Add(row); nums.Add(startLine); fields.Clear(); line++; startLine=line;
                } else { field.Append(ch); if (ch == '\n') line++; }
            }
            if (quote) throw new InvalidDataException("CSV 中有未闭合的引号，请使用 Excel 重新另存为 CSV。");
            var result = Extract(rows,nums,Path.GetFileName(path));
            if (result == null || result.Students.Count == 0) throw new InvalidDataException("CSV 中未找到名单，需要“学院”和“姓名”两列表头及至少一位同学。");
            return result;
        }
        public static Roster ParseTextRoster(string text) {
            text=(text??"").Trim();
            if(text.Length==0)throw new InvalidDataException("请先输入或粘贴名单，例如：商学院：张三 李四。");
            if(text.Length>100000)throw new InvalidDataException("文字名单超过 10 万字，请分批处理或使用 Excel 导入。");
            // A colon introduces each academy. The next academy may occur on the same line.
            var headers=Regex.Matches(text,@"(?<academy>[^\s:：,，;；、]+)\s*[:：]");
            if(headers.Count==0)throw new InvalidDataException("未找到学院名称和冒号。请按“学院：姓名 姓名”填写；中文、英文冒号均可。");
            if(text.Substring(0,headers[0].Index).Trim().Length>0)throw new InvalidDataException("第一处学院前还有未归属的文字或姓名，请补上对应的“学院：”，不要只粘贴姓名。");
            var result=new Roster{SheetName="文字名单"};var seen=new HashSet<string>();
            for(int i=0;i<headers.Count;i++) {
                var h=headers[i];string academy=h.Groups["academy"].Value;
                if(academy.Length>100)throw new InvalidDataException("学院名称过长，请检查冒号前的内容。");
                int start=h.Index+h.Length, end=i+1<headers.Count?headers[i+1].Index:text.Length;
                string namesText=text.Substring(start,end-start).Trim();
                if(namesText.IndexOf(':')>=0 || namesText.IndexOf('：')>=0)throw new InvalidDataException("“"+academy+"”后出现多余冒号或缺少学院名称，请检查“学院：姓名”的写法。");
                var names=Regex.Split(namesText,@"[\s,，、;；]+");int count=0;
                foreach(string name in names) {
                    if(name.Length==0)continue;
                    if(name.Contains("学院") || name.Contains("院系"))throw new InvalidDataException("发现“"+name+"”，可能是学院后缺少冒号。请检查后再解析，避免误算为姓名。");
                    if(new StringInfo(name).LengthInTextElements<2)throw new InvalidDataException("“"+academy+"”中出现单字片段“"+name+"”。姓名之间用空格分隔，姓名内部不要留空格；如需保留姓名内部空格，请用 Excel 导入。");
                    if(name.Length>60)throw new InvalidDataException("“"+academy+"”中的姓名过长，请检查姓名之间是否缺少分隔符。");
                    if(!seen.Add(academy+"\0"+name))throw new InvalidDataException("重复名单："+academy+" / "+name+"。请核对后再解析。");
                    result.Students.Add(new Student(academy,name));count++;
                }
                if(count==0)throw new InvalidDataException("“"+academy+"”后没有姓名，请补全或删除这个空学院分组。");
            }
            return result;
        }
        public static string NormalizeEvent(string text) {
            text = (text ?? "").Trim();
            text = Regex.Replace(text,@"^事项\s*[:：]?\s*", "");
            const string closing="如下同学参与。";
            if (text.EndsWith(closing)) text=text.Substring(0,text.Length-closing.Length).Trim();
            if (text.Length >= 2 && ((text[0]=='（' && text[text.Length-1]=='）') || (text[0]=='(' && text[text.Length-1]==')'))) text=text.Substring(1,text.Length-2).Trim();
            if (text.Length == 0) throw new InvalidDataException("请填写本次活动内容。");
            if (text.Length > 4000) throw new InvalidDataException("活动内容超过 4000 字，请精简后再生成。");
            return text.TrimEnd('。','；',';') + "。如下同学参与。";
        }
        private static XmlElement Element(XmlDocument d,string local) { return d.CreateElement("w",local,W); }
        private static XmlElement Prop(XmlDocument d, XmlNode parent,string local, string value) {
            var e=Element(d,local); var a=d.CreateAttribute("w","val",W); a.Value=value; e.Attributes.Append(a); parent.AppendChild(e); return e;
        }
        private static void TextParagraph(XmlDocument d,XmlNode p,XmlNamespaceManager ns,string text) {
            var oldRun=p.SelectSingleNode("w:r",ns);
            XmlNode run = oldRun == null ? Element(d,"r") : oldRun.CloneNode(true);
            foreach(XmlNode child in new List<XmlNode>(Nodes(run.ChildNodes))) if(child.LocalName!="rPr") run.RemoveChild(child);
            foreach(XmlNode child in new List<XmlNode>(Nodes(p.ChildNodes))) if(child.LocalName!="pPr") p.RemoveChild(child);
            var lines=Regex.Split(text,@"\r\n|\r|\n");
            for(int i=0;i<lines.Length;i++) {
                if(i>0)run.AppendChild(Element(d,"br"));
                var t=Element(d,"t"); t.SetAttribute("space","http://www.w3.org/XML/1998/namespace","preserve"); t.InnerText=lines[i]; run.AppendChild(t);
            }
            p.AppendChild(run);
        }
        private static IEnumerable<XmlNode> Nodes(XmlNodeList list) { foreach(XmlNode n in list)yield return n; }
        private static string WrapNames(string academy,List<string> names) {
            // Measure at the document font; wrap only between complete names.
            using(var image=new Bitmap(8,8)) using(var g=Graphics.FromImage(image)) using(var font=new Font("宋体",14,FontStyle.Bold,GraphicsUnit.Point)) {
                float max=(11906-3600)/20f*g.DpiX/72f-18f;
                var lines=new List<string>(); string line=academy+"：";
                foreach(string name in names) {
                    string candidate=line+(line.EndsWith("：")||line.Length==0 ? "" : " ")+name;
                    if(g.MeasureString(candidate,font,100000,StringFormat.GenericTypographic).Width > max && line.Length>0) {lines.Add(line);line=name;}
                    else line=candidate;
                }
                if(line.Length>0)lines.Add(line);
                return string.Join("\n",lines.ToArray());
            }
        }
        public static void Generate(Roster roster,string eventText,DateTime date,string issuer,string output) {
            if(roster==null || roster.Students.Count==0) throw new InvalidDataException("请先导入有效名单。");
            string bodyText=NormalizeEvent(eventText);
            issuer=(issuer??"").Trim(); if(issuer.Length==0)throw new InvalidDataException("请填写落款单位。");
            if(File.Exists(output))throw new IOException("文件已存在，请选择其他文件名，避免覆盖。");
            byte[] template=Convert.FromBase64String(TemplateBase64);
            using(var input=new MemoryStream(template)) using(var source=new ZipArchive(input,ZipArchiveMode.Read)) {
                var d=Xml(ReadEntry(source,"word/document.xml")); var ns=new XmlNamespaceManager(d.NameTable);ns.AddNamespace("w",W);
                XmlNode body=d.SelectSingleNode("/w:document/w:body",ns); var ps=body.SelectNodes("w:p",ns);
                if(ps.Count<16)throw new InvalidDataException("内置模板损坏。");
                TextParagraph(d,ps[2],ns,bodyText);
                TextParagraph(d,ps[4],ns,issuer);
                var issuerPr=ps[4].SelectSingleNode("w:pPr",ns);
                foreach(var tag in new[]{"ind","jc"}){var el=issuerPr.SelectSingleNode("w:"+tag,ns); if(el!=null)issuerPr.RemoveChild(el);}
                Prop(d,issuerPr,"jc","right");
                TextParagraph(d,ps[5],ns,date.ToString("yyyy年M月d日",CultureInfo.InvariantCulture));
                var prototype=ps[14].CloneNode(true);
                var order=new List<string>();var groups=new Dictionary<string,List<string>>();
                foreach(var s in roster.Students){if(!groups.ContainsKey(s.Academy)){order.Add(s.Academy);groups[s.Academy]=new List<string>();}groups[s.Academy].Add(s.Name);}
                var remove=new List<XmlNode>();for(int i=9;i<ps.Count;i++)remove.Add(ps[i]);foreach(var p in remove)body.RemoveChild(p);
                var sect=body.SelectSingleNode("w:sectPr",ns);
                foreach(var academy in order) {
                    var p=prototype.CloneNode(true); p.Attributes.RemoveNamedItem("paraId","http://schemas.microsoft.com/office/word/2010/wordml");
                    string wrapped=WrapNames(academy,groups[academy]);TextParagraph(d,p,ns,wrapped);
                    var pp=p.SelectSingleNode("w:pPr",ns);
                    foreach(var tag in new[]{"jc","spacing","snapToGrid","keepLines"}){var el=pp.SelectSingleNode("w:"+tag,ns);if(el!=null)pp.RemoveChild(el);}
                    Prop(d,pp,"snapToGrid","0"); Prop(d,pp,"jc","left");
                    var spacing=Element(d,"spacing"); spacing.SetAttribute("line",W,"320");spacing.SetAttribute("lineRule",W,"auto");spacing.SetAttribute("after",W,"80");pp.AppendChild(spacing);
                    // Short groups remain together; a long academy list may continue on the next page.
                    if(wrapped.Split('\n').Length<=5)Prop(d,pp,"keepLines","1");
                    body.InsertBefore(p,sect);
                }
                string staging=output+"."+Guid.NewGuid().ToString("N")+".tmp";
                try {
                    using(var f=new FileStream(staging,FileMode.CreateNew,FileAccess.ReadWrite)) using(var dest=new ZipArchive(f,ZipArchiveMode.Create)) {
                        foreach(var entry in source.Entries) {
                            var next=dest.CreateEntry(entry.FullName,CompressionLevel.Optimal);
                            using(var stream=next.Open()) {
                                if(entry.FullName=="word/document.xml") {
                                    var settings=new XmlWriterSettings {Encoding=new UTF8Encoding(false),Indent=false,CloseOutput=false};
                                    using(var writer=XmlWriter.Create(stream,settings))d.Save(writer);
                                } else using(var original=entry.Open())original.CopyTo(stream);
                            }
                        }
                    }
                    File.Move(staging,output);
                } finally {if(File.Exists(staging))File.Delete(staging);}
            }
        }
        public static string PersonalFolder() {
            string folder=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),"个人文件");
            Directory.CreateDirectory(folder); return folder;
        }
        public static string DefaultOutput() {
            string folder=Path.Combine(PersonalFolder(),"公假单生成结果");Directory.CreateDirectory(folder);
            return Path.Combine(folder,"公假单_"+DateTime.Now.ToString("yyyyMMdd_HHmmss_fff")+".docx");
        }
        private static string SaveFolderSettings {get{return Path.Combine(Path.GetDirectoryName(typeof(Engine).Assembly.Location),"保存位置.txt");}}
        public static string LoadSaveFolder() {
            try{return File.Exists(SaveFolderSettings)?File.ReadAllText(SaveFolderSettings,Encoding.UTF8).Trim():"";}
            catch(IOException){return "";}catch(UnauthorizedAccessException){return "";}
        }
        public static string NormalizeSaveFolder(string folder) {
            folder=Environment.ExpandEnvironmentVariables((folder??"").Trim().Trim('"'));
            if(folder.Length==0)return "";
            if(!Path.IsPathRooted(folder) || (!folder.StartsWith(@"\\") && !Regex.IsMatch(folder,@"^[A-Za-z]:[\\/]")))throw new InvalidDataException("保存位置请填写完整的文件夹路径，或点击“选择文件夹”。");
            try{return Path.GetFullPath(folder);}catch(ArgumentException){throw new InvalidDataException("保存位置包含无效字符，请重新选择文件夹。");}catch(NotSupportedException){throw new InvalidDataException("保存位置格式无效，请重新选择文件夹。");}
        }
        public static void RememberSaveFolder(string folder) {
            folder=NormalizeSaveFolder(folder);
            File.WriteAllText(SaveFolderSettings,folder,new UTF8Encoding(true));
        }
        public static string OutputInFolder(string folder) {
            folder=NormalizeSaveFolder(folder);
            if(folder.Length==0)return DefaultOutput();
            string root=Path.GetPathRoot(folder);
            if(!Directory.Exists(root))throw new DirectoryNotFoundException("所选保存位置的磁盘未连接或无法访问，请重新选择文件夹："+root);
            Directory.CreateDirectory(folder);
            string output=Path.Combine(folder,"公假单_"+DateTime.Now.ToString("yyyyMMdd_HHmmss_fff")+".docx");
            if(File.Exists(output))output=Path.Combine(folder,"公假单_"+DateTime.Now.ToString("yyyyMMdd_HHmmss_fff")+"_"+Guid.NewGuid().ToString("N").Substring(0,6)+".docx");
            return output;
        }
    }
    internal static class NightTheme {
        public static readonly Color Background=Color.Black;
        public static readonly Color Surface=Color.FromArgb(28,28,30);
        public static readonly Color Elevated=Color.FromArgb(44,44,46);
        public static readonly Color Text=Color.White;
        public static readonly Color Muted=Color.FromArgb(142,142,147);
        public static readonly Color Border=Color.FromArgb(56,56,58);
        public static readonly Color Accent=Color.FromArgb(10,132,255);
        public static readonly Color AccentHover=Color.FromArgb(64,156,255);
        public static readonly Color Success=Color.FromArgb(48,209,88);
        public static readonly Color Warning=Color.FromArgb(255,159,10);
        public static readonly Color Danger=Color.FromArgb(255,69,58);
        public static GraphicsPath Round(Rectangle bounds, int radius) {
            int d=Math.Max(2, radius*2);
            var path=new GraphicsPath();
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right-d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right-d, bounds.Bottom-d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom-d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
        [DllImport("dwmapi.dll")] private static extern int DwmSetWindowAttribute(IntPtr window,int attribute,ref int value,int size);
        [DllImport("uxtheme.dll",CharSet=CharSet.Unicode)] private static extern int SetWindowTheme(IntPtr window,string subApp,string subId);
        public static void TitleBar(IntPtr window) {
            try {int dark=1;if(DwmSetWindowAttribute(window,20,ref dark,4)!=0)DwmSetWindowAttribute(window,19,ref dark,4);} catch(DllNotFoundException){} catch(EntryPointNotFoundException){}
        }
        public static void NativeControl(IntPtr window) {try{SetWindowTheme(window,"DarkMode_Explorer",null);}catch(DllNotFoundException){}catch(EntryPointNotFoundException){}}
        public static void Apply(Control parent) {
            foreach(Control c in parent.Controls) {
                c.ForeColor=Text;
                if(c is TextBox) {c.BackColor=Surface;((TextBox)c).BorderStyle=BorderStyle.FixedSingle;c.HandleCreated+=delegate(object s,EventArgs e){NativeControl(((Control)s).Handle);};}
                else if(c is Button) {
                    var b=(Button)c;b.FlatStyle=FlatStyle.Flat;b.UseVisualStyleBackColor=false;b.BackColor=Elevated;b.FlatAppearance.BorderSize=0;b.Cursor=Cursors.Hand;
                }
                else if(c is DataGridView) {
                    var g=(DataGridView)c;g.BackgroundColor=Surface;g.GridColor=Color.FromArgb(44,44,46);g.EnableHeadersVisualStyles=false;g.BorderStyle=BorderStyle.None;
                    g.ColumnHeadersBorderStyle=DataGridViewHeaderBorderStyle.None;g.CellBorderStyle=DataGridViewCellBorderStyle.SingleHorizontal;
                    g.ColumnHeadersDefaultCellStyle=new DataGridViewCellStyle{BackColor=Surface,ForeColor=Muted,SelectionBackColor=Surface,SelectionForeColor=Muted,Font=new Font("Microsoft YaHei UI",9),Padding=new Padding(8,6,4,6)};
                    g.ColumnHeadersHeightSizeMode=DataGridViewColumnHeadersHeightSizeMode.DisableResizing;g.ColumnHeadersHeight=36;
                    g.DefaultCellStyle=new DataGridViewCellStyle{BackColor=Surface,ForeColor=Text,SelectionBackColor=Accent,SelectionForeColor=Color.White,Padding=new Padding(8,2,4,2)};
                    g.AlternatingRowsDefaultCellStyle=new DataGridViewCellStyle{BackColor=Surface};
                    g.HandleCreated+=delegate(object s,EventArgs e){NativeControl(((Control)s).Handle);};
                }
                else if(c is Label) c.BackColor=Color.Transparent;
                else if(c is Panel || c is TableLayoutPanel || c is FlowLayoutPanel)c.BackColor=Background;
                Apply(c);
            }
        }
    }
    public class NightButton: Button {
        public bool Primary;
        public NightButton(){SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);Cursor=Cursors.Hand;FlatStyle=FlatStyle.Flat;FlatAppearance.BorderSize=0;}
        protected override void OnPaint(PaintEventArgs e) {
            e.Graphics.SmoothingMode=SmoothingMode.AntiAlias;
            e.Graphics.Clear(Parent==null?NightTheme.Background:Parent.BackColor);
            bool hover=Enabled&&ClientRectangle.Contains(PointToClient(Cursor.Position));
            Color fill, fg;
            if(!Enabled){fill=NightTheme.Surface;fg=Color.FromArgb(72,72,74);}
            else if(Primary){fill=hover?NightTheme.AccentHover:NightTheme.Accent;fg=Color.White;}
            else{fill=hover?Color.FromArgb(72,72,74):NightTheme.Elevated;fg=Color.White;}
            var bounds=new Rectangle(0,0,Width-1,Height-1);
            using(var path=NightTheme.Round(bounds, Height/2)) using(var brush=new SolidBrush(fill)) e.Graphics.FillPath(brush, path);
            TextRenderer.DrawText(e.Graphics,Text,Font,ClientRectangle,fg,TextFormatFlags.HorizontalCenter|TextFormatFlags.VerticalCenter);
        }
        protected override void OnMouseEnter(EventArgs e){base.OnMouseEnter(e);Invalidate();}
        protected override void OnMouseLeave(EventArgs e){base.OnMouseLeave(e);Invalidate();}
        protected override void OnEnabledChanged(EventArgs e){base.OnEnabledChanged(e);Invalidate();}
    }
    public class NightDatePicker: DateTimePicker {
        public NightDatePicker(){SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);CalendarMonthBackground=NightTheme.Surface;CalendarForeColor=NightTheme.Text;CalendarTitleBackColor=NightTheme.Surface;CalendarTitleForeColor=NightTheme.Text;}
        protected override void OnPaint(PaintEventArgs e) {
            e.Graphics.SmoothingMode=SmoothingMode.AntiAlias;
            e.Graphics.Clear(Parent==null?NightTheme.Background:Parent.BackColor);
            var bounds=new Rectangle(0,0,Width-1,Height-1);
            using(var path=NightTheme.Round(bounds, Height/2)) using(var brush=new SolidBrush(NightTheme.Elevated)) e.Graphics.FillPath(brush, path);
            TextRenderer.DrawText(e.Graphics,Value.ToString("yyyy-MM-dd"),Font,new Rectangle(14,0,Width-36,Height),NightTheme.Text,TextFormatFlags.Left|TextFormatFlags.VerticalCenter);
            int x=Width-18,y=Height/2;
            using(var brush=new SolidBrush(NightTheme.Muted))e.Graphics.FillPolygon(brush,new[]{new Point(x-4,y-2),new Point(x+4,y-2),new Point(x,y+3)});
        }
        protected override void OnValueChanged(EventArgs e){base.OnValueChanged(e);Invalidate();}
        protected override void OnGotFocus(EventArgs e){base.OnGotFocus(e);Invalidate();}
        protected override void OnLostFocus(EventArgs e){base.OnLostFocus(e);Invalidate();}
    }
    public class TextRosterDialog: Form {
        private TextBox input;
        private DataGridView preview;
        private Label info;
        private Button use;
        public Roster ParsedRoster {get;private set;}
        public string DraftText {get{return input.Text;}}
        public TextRosterDialog(string draft) {
            Text="输入或粘贴文字名单";Font=new Font("Microsoft YaHei UI",10);ClientSize=new Size(800,650);MinimumSize=new Size(700,540);StartPosition=FormStartPosition.CenterParent;
            BackColor=NightTheme.Background;ForeColor=NightTheme.Text;AutoScaleMode=AutoScaleMode.Dpi;MinimizeBox=false;ShowInTaskbar=false;
            var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(22),ColumnCount=1,RowCount=7};
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,34));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,52));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,140));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,46));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,42));layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,48));Controls.Add(layout);
            layout.Controls.Add(new Label{Text="粘贴名单后，先解析预览再使用",Font=new Font(Font.FontFamily,15,FontStyle.Bold),AutoSize=true},0,0);
            var hint=new Label{Text="格式：学院：姓名 姓名。可全部写在一行，也可按学院换行。\n例如：计算机学院：张三 李四  商学院：王五 赵六",Dock=DockStyle.Fill};layout.Controls.Add(hint,0,1);
            input=new TextBox{Multiline=true,AcceptsReturn=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill,MaxLength=100000,Text=draft??""};layout.Controls.Add(input,0,2);
            var parse=new NightButton{Text="解析并预览名单",Size=new Size(190,36),Anchor=AnchorStyles.Left,Primary=true};parse.Click+=Parse;layout.Controls.Add(parse,0,3);
            info=new Label{Text="尚未解析。请核对预览中的学院、姓名和人数。",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,AutoEllipsis=true};layout.Controls.Add(info,0,4);
            preview=new DataGridView{Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,RowHeadersVisible=false,AutoGenerateColumns=false,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,SelectionMode=DataGridViewSelectionMode.FullRowSelect,MultiSelect=false};
            preview.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="学院",DataPropertyName="Academy",FillWeight=68,SortMode=DataGridViewColumnSortMode.NotSortable});preview.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="姓名",DataPropertyName="Name",FillWeight=32,SortMode=DataGridViewColumnSortMode.NotSortable});preview.RowTemplate.Height=30;layout.Controls.Add(preview,0,5);
            var buttons=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.RightToLeft,Padding=new Padding(0,8,0,0)};
            use=new NightButton{Text="使用此名单",Size=new Size(150,34),Enabled=false,Primary=true};use.Click+=delegate{if(ParsedRoster!=null){DialogResult=DialogResult.OK;Close();}};
            var cancel=new NightButton{Text="取消",Size=new Size(110,34),DialogResult=DialogResult.Cancel};buttons.Controls.Add(use);buttons.Controls.Add(cancel);layout.Controls.Add(buttons,0,6);CancelButton=cancel;
            input.TextChanged+=delegate{ParsedRoster=null;use.Enabled=false;preview.DataSource=null;info.Text="内容已修改，请重新解析预览。";info.ForeColor=NightTheme.Muted;};
            NightTheme.Apply(this);hint.ForeColor=NightTheme.Muted;info.ForeColor=NightTheme.Muted;
            HandleCreated+=delegate{NightTheme.TitleBar(Handle);};
        }
        private void Parse(object sender,EventArgs e) {
            try{var parsed=Engine.ParseTextRoster(input.Text);ParsedRoster=parsed;preview.DataSource=parsed.Students;preview.ClearSelection();use.Enabled=true;info.Text="解析成功："+parsed.AcademyCount+" 个学院，"+parsed.Students.Count+" 人。核对下表后点击“使用此名单”。";info.ForeColor=NightTheme.Success;}
            catch(InvalidDataException ex){ParsedRoster=null;preview.DataSource=null;use.Enabled=false;info.Text="解析失败，请检查输入。";info.ForeColor=NightTheme.Danger;MessageBox.Show(this,ex.Message,"名单需要检查",MessageBoxButtons.OK,MessageBoxIcon.Information);}
        }
    }
    public class MainForm: Form {
        private TextBox pathBox,eventBox,issuerBox,saveFolderBox;
        private DateTimePicker dateBox;
        private Label summary,status;
        private DataGridView grid;
        private Button generate,open,folder;
        private Roster roster;
        private string lastOutput;
        private string textRosterDraft="";
        public MainForm() {
            Text="公假单生成器"; Font=new Font("Microsoft YaHei UI",10); ClientSize=new Size(980,840); MinimumSize=new Size(860,780);
            StartPosition=FormStartPosition.CenterScreen;BackColor=NightTheme.Background;ForeColor=NightTheme.Text;AutoScaleMode=AutoScaleMode.Dpi;
            var layout=new TableLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(28,22,28,18),ColumnCount=1,RowCount=12};
            foreach(int h in new[]{42,28,46,42,32,116,32})layout.RowStyles.Add(new RowStyle(SizeType.Absolute,h));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent,100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute,34));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,42));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,50));layout.RowStyles.Add(new RowStyle(SizeType.Absolute,35));
            Controls.Add(layout);
            var heading=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,Margin=Padding.Empty};heading.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));heading.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,180));
            heading.Controls.Add(new Label{Text="公假单生成器",Font=new Font(Font.FontFamily,26,FontStyle.Bold),AutoSize=true,Anchor=AnchorStyles.Left,Margin=Padding.Empty},0,0);
            var credit=new Label{Text="公假单生成器",Font=new Font(Font.FontFamily,11),AutoSize=true,Anchor=AnchorStyles.Right,Margin=new Padding(0,10,2,0)};heading.Controls.Add(credit,1,0);layout.Controls.Add(heading,0,0);
            var subtitle=new Label{Text="导入文件或粘贴名单 → 填写活动内容 → 生成 Word",AutoSize=true};layout.Controls.Add(subtitle,0,1);
            var importPanel=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=3};importPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));importPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,140));importPanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,150));
            pathBox=new TextBox{ReadOnly=true,Dock=DockStyle.Fill,Text="请选择名单文件，或点击右侧“文字名单”",BackColor=Color.White};
            pathBox.Enter+=delegate{BeginInvoke((MethodInvoker)delegate{pathBox.Select(pathBox.TextLength,0);});};
            var import=new NightButton{Text="导入名单…",Dock=DockStyle.Fill}; import.Click+=Import;importPanel.Controls.Add(pathBox,0,0);importPanel.Controls.Add(import,1,0);layout.Controls.Add(importPanel,0,2);
            var textImport=new NightButton{Text="文字名单…",Dock=DockStyle.Fill};textImport.Click+=ImportText;importPanel.Controls.Add(textImport,2,0);
            var meta=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=4};
            meta.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,82));meta.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,175));meta.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,86));meta.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            meta.Controls.Add(new Label{Text="落款日期",AutoSize=true,Anchor=AnchorStyles.Left},0,0);
            dateBox=new NightDatePicker{Format=DateTimePickerFormat.Custom,CustomFormat="yyyy-MM-dd",Dock=DockStyle.Fill,Value=DateTime.Today};meta.Controls.Add(dateBox,1,0);
            meta.Controls.Add(new Label{Text="落款单位",AutoSize=true,Anchor=AnchorStyles.Left},2,0);
            issuerBox=new TextBox{Text="示例组织委员会",Dock=DockStyle.Fill};meta.Controls.Add(issuerBox,3,0);layout.Controls.Add(meta,0,3);
            layout.Controls.Add(new Label{Text="活动内容（直接填写正文，无需添加“事项：”和外层括号）",AutoSize=true,Anchor=AnchorStyles.Bottom|AnchorStyles.Left},0,4);
            eventBox=new TextBox{Multiline=true,ScrollBars=ScrollBars.Vertical,Dock=DockStyle.Fill,AcceptsReturn=true,MaxLength=4000};layout.Controls.Add(eventBox,0,5);
            summary=new Label{Text="名单预览 · 尚未导入",AutoSize=true,Anchor=AnchorStyles.Bottom|AnchorStyles.Left};layout.Controls.Add(summary,0,6);
            grid=new DataGridView{Dock=DockStyle.Fill,ReadOnly=true,AllowUserToAddRows=false,AllowUserToDeleteRows=false,RowHeadersVisible=false,AutoGenerateColumns=false,BackgroundColor=Color.White,BorderStyle=BorderStyle.FixedSingle,AutoSizeColumnsMode=DataGridViewAutoSizeColumnsMode.Fill,SelectionMode=DataGridViewSelectionMode.FullRowSelect,MultiSelect=false};
            grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="学院",DataPropertyName="Academy",FillWeight=68,SortMode=DataGridViewColumnSortMode.NotSortable});
            grid.Columns.Add(new DataGridViewTextBoxColumn{HeaderText="姓名",DataPropertyName="Name",FillWeight=32,SortMode=DataGridViewColumnSortMode.NotSortable});grid.RowTemplate.Height=30;layout.Controls.Add(grid,0,7);
            var rosterHint=new Label{Text="自动按学院分组；姓名、学院写法按名单保留。",AutoSize=true,Anchor=AnchorStyles.Left};layout.Controls.Add(rosterHint,0,8);
            var savePanel=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=4};savePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,82));savePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));savePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,122));savePanel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,104));
            savePanel.Controls.Add(new Label{Text="保存位置",AutoSize=true,Anchor=AnchorStyles.Left},0,0);
            saveFolderBox=new TextBox{Dock=DockStyle.Fill,Text=Engine.LoadSaveFolder()};savePanel.Controls.Add(saveFolderBox,1,0);
            var browseSave=new NightButton{Text="选择文件夹…",Dock=DockStyle.Fill};browseSave.Click+=ChooseSaveFolder;savePanel.Controls.Add(browseSave,2,0);
            var resetSave=new NightButton{Text="恢复默认",Dock=DockStyle.Fill};resetSave.Click+=delegate{saveFolderBox.Clear();SaveFolderPreference();};savePanel.Controls.Add(resetSave,3,0);layout.Controls.Add(savePanel,0,9);
            var buttons=new FlowLayoutPanel{Dock=DockStyle.Fill,FlowDirection=FlowDirection.LeftToRight};
            generate=new NightButton{Text="生成 Word 公假单",Size=new Size(220,40),Primary=true};generate.Click+=Generate;
            open=new NightButton{Text="打开生成文件",Size=new Size(150,40),Enabled=false};open.Click+=delegate{Launch(lastOutput);};
            folder=new NightButton{Text="打开保存位置",Size=new Size(150,40),Enabled=false};folder.Click+=delegate{Launch(Path.GetDirectoryName(lastOutput));};
            buttons.Controls.AddRange(new Control[]{generate,open,folder});layout.Controls.Add(buttons,0,10);
            status=new Label{Text="保存位置可自行修改并记住；留空时，自动保存至文档目录下的“公假单生成结果”。",Dock=DockStyle.Fill,AutoEllipsis=true,ForeColor=Color.DimGray,TextAlign=ContentAlignment.MiddleLeft};layout.Controls.Add(status,0,11);
            AllowDrop=true;DragEnter+=delegate(object s,DragEventArgs e){if(e.Data.GetDataPresent(DataFormats.FileDrop))e.Effect=DragDropEffects.Copy;};
            DragDrop+=delegate(object s,DragEventArgs e){var files=(string[])e.Data.GetData(DataFormats.FileDrop);if(files.Length>0)LoadFile(files[0]);};
            NightTheme.Apply(this);credit.ForeColor=NightTheme.Muted;subtitle.ForeColor=NightTheme.Muted;rosterHint.ForeColor=NightTheme.Muted;status.ForeColor=NightTheme.Muted;
            HandleCreated+=delegate{NightTheme.TitleBar(Handle);};
        }
        private bool SaveFolderPreference() {
            try{Engine.RememberSaveFolder(saveFolderBox.Text);status.Text=saveFolderBox.Text.Trim().Length==0?"已恢复自动保存位置。":"已记住保存位置："+saveFolderBox.Text;status.ForeColor=NightTheme.Muted;return true;}
            catch(IOException ex){status.Text="本次选择仍可使用，但无法记住保存位置："+ex.Message;status.ForeColor=NightTheme.Warning;return false;}
            catch(UnauthorizedAccessException){status.Text="本次选择仍可使用，但程序目录不可写，未能记住保存位置。";status.ForeColor=NightTheme.Warning;return false;}
        }
        private void ChooseSaveFolder(object sender,EventArgs e) {
            using(var dialog=new FolderBrowserDialog{Description="选择生成的 Word 公假单保存在哪个文件夹",ShowNewFolderButton=true}) {
                string current=saveFolderBox.Text.Trim();if(Directory.Exists(current))dialog.SelectedPath=current;
                if(dialog.ShowDialog(this)==DialogResult.OK){saveFolderBox.Text=dialog.SelectedPath;SaveFolderPreference();}
            }
        }
        private void Import(object sender,EventArgs e) {
            using(var dialog=new OpenFileDialog{Title="导入本次参与名单",Filter="名单文件 (*.xlsx;*.csv)|*.xlsx;*.csv|Excel 工作簿 (*.xlsx)|*.xlsx|CSV 文件 (*.csv)|*.csv",CheckFileExists=true})
                if(dialog.ShowDialog(this)==DialogResult.OK)LoadFile(dialog.FileName);
        }
        private void ImportText(object sender,EventArgs e) {
            using(var dialog=new TextRosterDialog(textRosterDraft)) {
                var result=dialog.ShowDialog(this);textRosterDraft=dialog.DraftText;
                if(result==DialogResult.OK && dialog.ParsedRoster!=null)SetRoster(dialog.ParsedRoster,"文字名单（手动输入或粘贴）");
            }
        }
        private void SetRoster(Roster loaded,string source) {
            roster=loaded;pathBox.Text=source;grid.DataSource=loaded.Students;grid.ClearSelection();
            summary.Text="名单预览 · "+loaded.Students.Count+" 人 · "+loaded.AcademyCount+" 个学院或名单分组 · "+loaded.SheetName;
            status.Text="名单已导入，请核对预览并填写活动内容后生成。";status.ForeColor=NightTheme.Muted;
        }
        private void LoadFile(string path) {
            try {
                UseWaitCursor=true;var loaded=Engine.LoadRoster(path);
                SetRoster(loaded,path);
            }catch(Exception ex){roster=null;grid.DataSource=null;summary.Text="名单预览 · 导入失败";pathBox.Text="请重新选择名单";ShowError(ex);}
            finally{UseWaitCursor=false;}
        }
        private void Generate(object sender,EventArgs e) {
            try {
                if(roster==null)throw new InvalidDataException("请先导入名单文件，或点击“文字名单”输入本次名单。");
                Engine.NormalizeEvent(eventBox.Text); if(issuerBox.Text.Trim().Length==0)throw new InvalidDataException("请填写落款单位。");
                UseWaitCursor=true;generate.Enabled=false;
                string output=Engine.OutputInFolder(saveFolderBox.Text);Engine.Generate(roster,eventBox.Text,dateBox.Value,issuerBox.Text,output);
                lastOutput=output;open.Enabled=true;folder.Enabled=true;
                bool remembered=SaveFolderPreference();string preferenceWarning=remembered?"":"（保存位置未能记住，下次需重新选择）";
                status.Text="已生成 "+roster.Students.Count+" 人公假单："+output+preferenceWarning;status.ForeColor=remembered?NightTheme.Success:NightTheme.Warning;
            }catch(Exception ex){ShowError(ex);}finally{generate.Enabled=true;UseWaitCursor=false;}
        }
        private void ShowError(Exception ex) {
            status.Text="未生成，请检查输入。";status.ForeColor=NightTheme.Danger;
            string message=ex is InvalidDataException || ex is IOException || ex is UnauthorizedAccessException ? ex.Message : "无法处理该文件。请检查文件是否为有效的 .xlsx 或 .csv，或换一个可写的保存位置。\n\n详细信息："+ex.Message;
            MessageBox.Show(this,message,"请检查",MessageBoxButtons.OK,MessageBoxIcon.Information);
        }
        private void Launch(string target) {try{Process.Start(new ProcessStartInfo(target){UseShellExecute=true});}catch(Exception ex){ShowError(ex);}}
    }
    static class Program {
        [STAThread] static int Main(string[] args) {
            Application.EnableVisualStyles();Application.SetCompatibleTextRenderingDefault(false);
            if(args.Length>0 && args[0]=="--generate") {
                try{
                    if(args.Length<4)throw new ArgumentException("--generate 名单文件 活动正文UTF8文本 输出docx [yyyy-MM-dd] [落款单位]");
                    var roster=Engine.LoadRoster(args[1]);DateTime date=args.Length>4?DateTime.ParseExact(args[4],"yyyy-MM-dd",CultureInfo.InvariantCulture):DateTime.Today;
                    Engine.Generate(roster,File.ReadAllText(args[2],Encoding.UTF8),date,args.Length>5?args[5]:"示例组织委员会",args[3]);return 0;
                }catch(Exception ex){if(args.Length>3)File.WriteAllText(args[3]+".error.txt",ex.Message,Encoding.UTF8);return 1;}
            }
            if(args.Length>1 && args[0]=="--screenshot") {
                using(var form=new MainForm()) {form.Show();Application.DoEvents();using(var bitmap=new Bitmap(form.Width,form.Height)){form.DrawToBitmap(bitmap,new Rectangle(Point.Empty,form.Size));bitmap.Save(args[1]);}}return 0;
            }
            Application.Run(new MainForm());return 0;
        }
    }
}
