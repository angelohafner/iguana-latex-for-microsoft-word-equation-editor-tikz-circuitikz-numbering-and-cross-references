using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

[assembly:ComVisible(true)]
[assembly:System.Reflection.AssemblyFileVersion("2.6.0.0")]
[Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IDTExtensibility2 {
    [DispId(1)] void OnConnection([MarshalAs(UnmanagedType.IDispatch)] object app,int mode,[MarshalAs(UnmanagedType.IDispatch)] object addin,[MarshalAs(UnmanagedType.SafeArray,SafeArraySubType=VarEnum.VT_VARIANT)] ref Array custom);
    [DispId(2)] void OnDisconnection(int mode,ref Array custom);
    [DispId(3)] void OnAddInsUpdate(ref Array custom);
    [DispId(4)] void OnStartupComplete(ref Array custom);
    [DispId(5)] void OnBeginShutdown(ref Array custom);
}
[Guid("000C0396-0000-0000-C000-000000000046"),InterfaceType(ComInterfaceType.InterfaceIsDual)]
public interface IRibbonExtensibility {
    [DispId(1)] string GetCustomUI(string id);
}
[Guid("92366778-D12F-450E-89E9-271F43875204"),InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface ICommands {
    [DispId(101)] void Insert(object control);
    [DispId(102)] void Edit(object control);
    [DispId(103)] void CopyTex(object control);
    [DispId(104)] void NumberEquation(object control);
    [DispId(105)] void CiteEquation(object control);
}
[Guid("94809F6F-6782-4732-B7AF-5AE889C48706"),ProgId("IguanaWord.Connect"),
 ClassInterface(ClassInterfaceType.None),ComDefaultInterface(typeof(ICommands))]
public class Connect : ICommands, IDTExtensibility2, IRibbonExtensibility {
    dynamic word;
    const string Prefix="IguanaWord/1 ";
    public void OnConnection(object app,int mode,object addin,ref Array custom){word=app;}
    public void OnDisconnection(int mode,ref Array custom){word=null;}
    public void OnAddInsUpdate(ref Array custom){}
    public void OnStartupComplete(ref Array custom){}
    public void OnBeginShutdown(ref Array custom){}
    public string GetCustomUI(string id){
        return @"<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui'>
          <ribbon><tabs><tab id='tabIguanaWord' label='Iguana LaTeX'>
          <group id='igMath' label='Formulas'>
          <button id='igNew' label='New Formula' imageMso='EquationInsert' size='large' onAction='Insert' supertip='Enter LaTeX or select source code in your document.'/>
          <button id='igEdit' label='Edit Formula' imageMso='EditText' size='large' onAction='Edit'/>
          <button id='igCopy' label='Copy LaTeX' imageMso='Copy' size='large' onAction='CopyTex'/>
          </group><group id='igRefs' label='References'>
          <button id='igNumber' label='Number Equation' imageMso='Numbering' size='large' onAction='NumberEquation'/>
          <button id='igCite' label='Cross-reference' imageMso='HyperlinkInsert' size='large' onAction='CiteEquation'/>
          </group></tab></tabs></ribbon></customUI>";
    }
    public void Insert(object control){Run(0);}
    public void Edit(object control){Run(1);}
    public void CopyTex(object control){Run(2);}
    public void NumberEquation(object control){References(false);}
    public void CiteEquation(object control){References(true);}
    const string Tag="IgEq_";
    // Older releases placed the number next to the inline picture. A 2.5 row
    // instead anchors the bookmark in the last cell, never on the cell marker.
    static string NumberKey(dynamic doc,dynamic pic){
        dynamic r=pic.Range;
        int p=r.Start, right=-1;
        if((bool)r.Information[12] && r.Cells[1].ColumnIndex==2){
            dynamic table=r.Tables[1];
            if(table.Rows.Count==1 && table.Range.Cells.Count==3 &&
               table.Cell(1,2).Range.InlineShapes.Count==1)
                right=table.Cell(1,3).Range.Start;
        }
        foreach(dynamic b in doc.Bookmarks){
            string key=b.Name;
            if(!key.StartsWith(Tag,StringComparison.Ordinal))continue;
            dynamic m=b.Range;
            if(m.Start==right ||
               (m.Start==p+2 && doc.Range(p+1,p+2).Text=="\t") ||
               (m.Start==p+3 && doc.Range(p+1,p+3).Text=="  ") ||
               (m.End==p-1 && doc.Range(p-1,p).Text=="\t"))return key;
        }
        return null;
    }
    static float TextWidth(dynamic pic){
        dynamic page=pic.Range.Sections[1].PageSetup;
        float width=page.TextColumns[1].Width;
        if(width<=0 || width>page.PageWidth)width=page.PageWidth-page.LeftMargin-page.RightMargin;
        return width;
    }
    static void FormatRow(dynamic row,dynamic pic,dynamic number){
        float width=TextWidth(pic);
        float points=number.Font.Size;
        if(points<6 || points>96)points=12;
        float side=Math.Min(width/4f,Math.Max(30f,points*(1.5f+0.55f*Math.Max(2,((string)number.Text).Length-2))));
        row.AllowAutoFit=false;
        row.Rows.Alignment=0;
        row.Rows.SetLeftIndent(0f,0);
        row.Rows.AllowBreakAcrossPages=0;
        row.Rows.HeightRule=0;
        row.Borders.Enable=0;
        row.LeftPadding=0f;row.RightPadding=0f;row.TopPadding=0f;row.BottomPadding=0f;
        row.Columns[1].SetWidth(side,0);
        row.Columns[2].SetWidth(width-2*side,0);
        row.Columns[3].SetWidth(side,0);
        for(int i=1;i<=3;i++){
            dynamic cell=row.Cell(1,i);
            cell.VerticalAlignment=1;
            dynamic content=cell.Range;
            dynamic f=content.ParagraphFormat;
            f.Alignment=i==3?2:1;
            f.LeftIndent=0f;f.RightIndent=0f;f.FirstLineIndent=0f;
            f.SpaceBefore=0f;f.SpaceAfter=0f;f.LineSpacingRule=0;
            f.TabStops.ClearAll();
            content.Font.Position=0;
            content.Font.Underline=0;
        }
        pic.LockAspectRatio=-1;
        float available=row.Cell(1,2).Width-1f;
        if(available>0 && pic.Width>available)pic.Width=available;
        pic.Range.Select();
    }
    // Leave surrounding user tables intact. Use the in-cell layout there.
    static void AlignInCell(dynamic pic,dynamic number){
        dynamic line=pic.Range,cell=line.Cells[1];
        float width=cell.Width-cell.LeftPadding-cell.RightPadding;
        dynamic format=line.ParagraphFormat;
        format.Alignment=0;format.FirstLineIndent=0f;format.LeftIndent=0f;format.RightIndent=0f;
        format.LineSpacingRule=0;
        format.TabStops.ClearAll();
        format.TabStops.Add(width/2f,1,0);
        format.TabStops.Add(width,2,0);
        line.Document.Range(line.Start-1,number.End).Font.Underline=0;
        pic.LockAspectRatio=-1;
        float limit=Math.Max(width*0.2f,width-84f);
        if(pic.Width>limit)pic.Width=limit;
        number.Font.Position=(int)Math.Min(300f,Math.Max(0f,(pic.Height-11f)/2f));
        pic.Range.Select();
    }
    static void LayoutNumber(dynamic doc,dynamic pic,string key){
        bool inCell=pic.Range.Information[12];
        int pos=pic.Range.Start;
        bool paired=false;
        string code=@"SEQ IguanaEq \* ARABIC";
        if(doc.Bookmarks.Exists(key)){
            dynamic old=doc.Bookmarks[key].Range;
            if(inCell && pic.Range.Cells[1].ColumnIndex==2){
                dynamic table=pic.Range.Tables[1];
                if(table.Rows.Count==1 && table.Range.Cells.Count==3 && table.Cell(1,3).Range.Start==old.Start){
                    FormatRow(table,pic,old);return;
                }
            }
            if(old.End<pos){
                // Move a legacy left-hand number, retaining any explicit SEQ restart.
                foreach(dynamic fld in old.Fields)if((int)fld.Type==12)code=((string)fld.Code.Text).Trim();
                int first=old.Start;
                if(first>0 && doc.Range(first-1,first).Text=="\u200B")first--;
                doc.Range(first,pos).Delete();
            }else{
                if(old.Start==pos+3)doc.Range(pos+1,pos+3).Text="\t";
                paired=true;
            }
        }
        pos=pic.Range.Start;
        int start=pos;
        dynamic paragraph=pic.Range.Paragraphs[1].Range;
        if(paired && pos>paragraph.Start && doc.Range(pos-1,pos).Text=="\t")start--;
        if(start>paragraph.Start){
            doc.Range(start,start).InsertBefore("\r");
            start++;
        }
        if(start==pic.Range.Start)doc.Range(start,start).InsertBefore("\t");
        if(!paired){
            int end=pic.Range.End;
            doc.Range(end,end).InsertAfter("\t( )");
            dynamic seq=doc.Fields.Add(doc.Range(end+2,end+3),-1,code,false);
            seq.Update();
            doc.Bookmarks.Add(key,doc.Range(end+1,seq.Result.End+2));
        }
        dynamic number=doc.Bookmarks[key].Range;
        int stop=number.End;
        int paraEnd=pic.Range.Paragraphs[1].Range.End-(inCell?2:1);
        if(stop<paraEnd)doc.Range(stop,stop).InsertAfter("\r");
        if(inCell){AlignInCell(pic,number);return;}
        // Convert in place so Word carries the image metadata, SEQ and bookmark
        // into the row. Leave a paragraph between otherwise adjoining tables.
        if(start>0 && doc.Range(start-1,start).Text.EndsWith("\a")){
            doc.Range(start,start).InsertBefore("\r");start++;stop++;
        }
        int limit=stop+1;
        if(limit<doc.Content.End && (bool)doc.Range(limit,limit).Information[12])limit=stop;
        dynamic row=doc.Range(start,limit).ConvertToTable(1,1,3);
        dynamic image=row.Cell(1,2).Range.InlineShapes[1];
        // Word can expand a bookmark across the entire converted row when the
        // old separator was two spaces. Anchor just the parenthesized field.
        dynamic cell=row.Cell(1,3).Range;
        doc.Bookmarks.Add(key,doc.Range(cell.Start,cell.End-1));
        FormatRow(row,image,doc.Bookmarks[key].Range);
    }
    internal void References(bool cite,string testName=null){
        try{
            dynamic doc=word.ActiveDocument;
            dynamic r=word.Selection.Range.Duplicate;
            if(r.StoryType!=1)throw new Exception("Use the main body of the document.");
            var names=new System.Collections.Generic.List<string>();
            foreach(dynamic b in doc.Bookmarks){
                string n=b.Name;
                if(n.StartsWith(Tag))names.Add(n.Substring(Tag.Length));
            }
            if(cite && names.Count==0)throw new Exception("Select a formula and click Number Equation first.");
            string suggested="";
            string previous=null;
            if(!cite){
                if(r.InlineShapes.Count!=1)throw new Exception("Select the equation image.");
                dynamic pic=r.InlineShapes[1];
                r=pic.Range.Duplicate;
                string alt=pic.AlternativeText ?? "";
                if(alt.StartsWith(Prefix)){
                    string code=System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(alt.Substring(Prefix.Length).Split(new[]{' '},3)[2]));
                    suggested=System.Text.RegularExpressions.Regex.Match(code,@"\\label\{([^}]+)\}").Groups[1].Value;
                }
                string existing=NumberKey(doc,pic);
                if(existing!=null)previous=existing.Substring(Tag.Length);
            }else if(r.Start!=r.End)throw new Exception("Place the cursor where you want to insert the reference.");
            string label=previous??testName;
            if(label==null){
                using(var f=new Form {Text=cite?"Cross-reference":"Number Equation",ClientSize=new Size(420,146),
                    StartPosition=FormStartPosition.CenterScreen,FormBorderStyle=FormBorderStyle.FixedDialog,
                    Font=new Font("Segoe UI",10),MaximizeBox=false,MinimizeBox=false}){
                    f.Controls.Add(new Label{Text=cite?"Choose an equation":"Equation ID (e.g. eq:energy)",Bounds=new Rectangle(16,14,390,25)});
                    var box=new ComboBox{Bounds=new Rectangle(16,45,388,30)};
                    if(cite){
                        box.DropDownStyle=ComboBoxStyle.DropDownList;
                        foreach(string name in names)box.Items.Add(name.Replace('_',' ')+"   "+doc.Bookmarks[Tag+name].Range.Text);
                        box.SelectedIndex=0;
                    }else box.Text=suggested.Replace('_',' ');
                    var ok=new Button{Text="Insert",Bounds=new Rectangle(300,94,104,34),DialogResult=DialogResult.OK};
                    var cancel=new Button{Text="Cancel",Bounds=new Rectangle(184,94,104,34),DialogResult=DialogResult.Cancel};
                    f.Controls.AddRange(new Control[]{box,ok,cancel});f.AcceptButton=ok;f.CancelButton=cancel;
                    if(f.ShowDialog()!=DialogResult.OK)return;
                    label=cite?names[box.SelectedIndex]:box.Text;
                }
            }
            string key=Tag+System.Text.RegularExpressions.Regex.Replace(label.Trim(),@"[:\- ]","_");
            if(!System.Text.RegularExpressions.Regex.IsMatch(key,@"^IgEq_[a-zA-Z0-9_]{1,35}$"))
                throw new Exception("Use 1 to 35 characters without accents, such as eq:energy.");
            if(!cite && previous==null && doc.Bookmarks.Exists(key))throw new Exception("This ID is already in use. Choose another name.");
            word.UndoRecord.StartCustomRecord("Iguana LaTeX");
            try{
                if(cite){
                    dynamic reference=doc.Fields.Add(r,-1,@"REF "+key+@" \h \* CHARFORMAT",false);
                    reference.Code.Font.Underline=0;
                    reference.Update();
                    reference.Result.Font.Underline=0;
                    int end=reference.Result.End+1;
                    doc.Range(end,end).Select();
                }else LayoutNumber(doc,r.InlineShapes[1],key);
            }finally{word.UndoRecord.EndCustomRecord();}
        }catch(Exception ex){if(testName!=null)throw;MessageBox.Show(ex.Message,"Iguana LaTeX");}
    }
    bool busy;
    internal void Run(int mode,Action<string> testEditor=null){
        if(busy)return;
        busy=true;
        string dir=Path.Combine(Path.GetTempPath(),"Iguana-"+Guid.NewGuid().ToString("N"));
        try{
            if(word.Documents.Count==0)throw new Exception("Open a document first.");
            dynamic range=word.Selection.Range.Duplicate;
            string input;
            float ratio=1;
            bool quick=false;
            string font=null;
            if(mode!=0){
                string msg="Select an inline Iguana formula.";
                if(range.InlineShapes.Count!=1)throw new Exception(msg);
                dynamic old=range.InlineShapes[1];
                string alt=old.AlternativeText;
                if(alt==null || !alt.StartsWith(Prefix))throw new Exception(msg);
                string[] data=alt.Substring(Prefix.Length).Split(new[]{' '},3);
                input=data[0]+"\n"+System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(data[2]));
                if(mode==2){Clipboard.SetText(input.Substring(input.IndexOf('\n')+1));return;}
                int logicalWidth=int.Parse(data[1]);
                quick=logicalWidth>0;
                string title=old.Title??"";
                if(title.StartsWith("LaTeX - ",StringComparison.Ordinal))font=title.Substring(8);
                ratio=(float)old.Width*6/Math.Abs(logicalWidth);
                range=old.Range.Duplicate;
            } else {
                string selected=range.Text ?? "";
                if(range.InlineShapes.Count>0 || selected.IndexOfAny(new[]{'\a','\f'})>=0)
                    throw new Exception("Select only LaTeX source code.");
                if(selected.EndsWith("\r")){range.End--;selected=selected.TrimEnd('\r');}
                selected=selected.Replace("\r","\r\n").Replace("\v","\r\n");
                input="0\n"+(selected.Length==0?@"E=mc^2":selected);
            }
            Directory.CreateDirectory(dir);
            if(font!=null)File.WriteAllText(Path.Combine(dir,"font"),font);
            if(quick)File.WriteAllText(Path.Combine(dir,"quick"),"");
            File.WriteAllText(Path.Combine(dir,"input"),input);
            string exe=Path.Combine(Path.GetDirectoryName(typeof(Connect).Assembly.Location),"Editor.exe");
            if(testEditor!=null)testEditor(dir);
            else using(var p=Process.Start(new ProcessStartInfo(exe,"\""+dir+"\""){UseShellExecute=false})){
                p.WaitForExit();
                if(p.ExitCode==1)return;
                if(p.ExitCode!=0) throw new Exception("Could not render the formula.");
            }
            string output=File.ReadAllText(Path.Combine(dir,"result"));
            int split=output.IndexOf('\n');
            string png=Path.Combine(dir,"formula.png");
            int pixels;
            using(var img=Image.FromFile(png))pixels=img.Width;
            bool tex=File.ReadAllText(Path.Combine(dir,"engine"))=="tex";
            if(tex)pixels*=2;
            font=File.ReadAllText(Path.Combine(dir,"font")).Trim();
            string metadata=Prefix+output.Substring(0,split)+" "+(tex?-pixels:pixels)+" "+
                Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes(output.Substring(split+1)));
            dynamic undo=word.UndoRecord;
            undo.StartCustomRecord("Iguana LaTeX");
            try{
                dynamic original=range.Duplicate;
                bool replace=original.End>original.Start;
                range.Collapse(0);
                dynamic shape=range.InlineShapes.AddPicture(png,false,true,range);
                shape.AlternativeText=metadata;
                shape.Title=tex?"LaTeX - "+font:"LaTeX";
                shape.LockAspectRatio=-1;
                dynamic page=range.Sections[1].PageSetup;
                float available=page.PageWidth-page.LeftMargin-page.RightMargin;
                shape.Width=Math.Min(Math.Max(36f,available-36f),pixels*ratio/6f);
                if(replace){
                    original.End=shape.Range.Start;
                    original.Delete();
                }
                string key=mode==1?NumberKey(word.ActiveDocument,shape):null;
                if(key!=null)LayoutNumber(word.ActiveDocument,shape,key);
                else shape.Range.Select();
            }finally{undo.EndCustomRecord();}
        } catch(Exception ex){if(testEditor!=null)throw;MessageBox.Show(ex.Message,"Iguana LaTeX",MessageBoxButtons.OK,MessageBoxIcon.Information);}
        finally{
            busy=false;
            try{if(Directory.Exists(dir)) Directory.Delete(dir,true);}catch(IOException){}
        }
    }
}

