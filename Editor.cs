using System;
using System.IO;
using System.Drawing;
using System.Windows.Forms;
using System.Windows.Media.Imaging;
using WpfMath.Rendering;
using WpfMath.Parsers;

[assembly:System.Reflection.AssemblyFileVersion("2.6.0.0")]
class Editor : Form {
    readonly ComboBox mathFont=new ComboBox{DropDownStyle=ComboBoxStyle.DropDownList,AccessibleName="Math font"};
    readonly ToolTip hint=new ToolTip();
    Button setDefault;
    bool refreshPending;
    static readonly string preference=Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"IguanaWord","math-font.txt");
    static string ReadFont(string path){
        try{
            if(File.Exists(path)){
                string name=File.ReadAllText(path).Trim();
                if(Array.IndexOf(Latex.Fonts,name)>=0)return name;
            }
        }catch(IOException){}catch(UnauthorizedAccessException){}
        return Latex.DefaultFont;
    }
    string ChosenFont{get{return quick.Checked?Latex.DefaultFont:(string)mathFont.SelectedItem;}}
    void SaveDefault(){
        try{
            Directory.CreateDirectory(Path.GetDirectoryName(preference));
            File.WriteAllText(preference,ChosenFont);
            status.ForeColor=ForeColor;
            status.Text="Default for new equations: "+ChosenFont+". Existing equations keep their own font.";
        }catch(Exception ex){MessageBox.Show(this,ex.Message,Text,MessageBoxButtons.OK,MessageBoxIcon.Warning);}
    }
    TextBox source = new TextBox {Multiline=true, ScrollBars=ScrollBars.Vertical, Font=new Font("Consolas",13)};
    NumericUpDown points = new NumericUpDown {Minimum=6,Maximum=96,Value=14};
    PictureBox preview = new PictureBox {BackColor=Color.White,SizeMode=PictureBoxSizeMode.Zoom};
    Label status = new Label();
    Button save = new Button();
    Button compile;
    CheckBox quick=new CheckBox {Text="Quick mode"};
    bool working;
    int version;
    byte[] png;
    string folder;
    void Place(Control c,int x,int y,int w,int h) {
        c.SetBounds(x,y,w,h); Controls.Add(c);
    }
    Button ActionButton(string label,int x,int y,int w) {
        Button b=new Button {Text=label,FlatStyle=FlatStyle.Flat,BackColor=Color.White};
        Place(b,x,y,w,34); return b;
    }
    Editor(string path) {
        folder=path;
        Text="Iguana LaTeX for Word 2.6";
        Font=new Font("Segoe UI",10);
        BackColor=Color.FromArgb(242,246,247);
        ForeColor=Color.FromArgb(22,54,60);
        ClientSize=new System.Drawing.Size(684,674); FormBorderStyle=FormBorderStyle.FixedDialog;
        AutoScaleMode=AutoScaleMode.Dpi; AutoScaleDimensions=new SizeF(96,96);
        StartPosition=FormStartPosition.CenterScreen; MaximizeBox=false;
        Place(new Label {Text="Font",Font=new Font(Font,FontStyle.Bold)},22,22,45,26);
        mathFont.Items.AddRange(Latex.Fonts);
        Place(mathFont,70,19,225,30);
        setDefault=ActionButton("Set as default",305,15,145);
        setDefault.Click+=delegate{SaveDefault();};
        hint.SetToolTip(setDefault,"Use this math font for new equations in both COM and VBA.");
        hint.SetToolTip(mathFont,"Change the math font and preview the result in full LaTeX mode.");
        Place(new Label {Text="Size (pt)"},495,22,78,26);
        source.AccessibleName="LaTeX code";
        Place(points,575,19,85,29);
        string[] labels={"Fraction","Root","Power","Subscript","Integral","Sum"};
        string[] snippets={@"\frac{#}{b}",@"\sqrt{#}",@"^{#}",@"_{#}",@"\int_{0}^{1} #\,dx",@"\sum_{i=1}^{n} #"};
        for(int i=0;i<labels.Length;i++){
            string template=snippets[i];
            ActionButton(labels[i],22+108*i,56,98).Click+=delegate {
                string arg=source.SelectedText.Length==0?"x":source.SelectedText;
                int start=source.SelectionStart+template.IndexOf('#');
                source.SelectedText=template.Replace("#",arg);
                source.Focus(); source.Select(start,arg.Length);
            };
        }
        Place(source,22,100,638,212);
        Place(new Label {Text="Preview",Font=new Font(Font,FontStyle.Bold)},22,335,100,25);
        Place(preview,22,372,638,185);
        Place(status,22,565,638,52);
        CancelButton=ActionButton("Cancel",384,624,112);
        CancelButton.DialogResult=DialogResult.Cancel;
        save=ActionButton("Insert",506,624,154);
        save.BackColor=Color.FromArgb(0,104,92); save.ForeColor=Color.White;
        compile=ActionButton("Generate Preview",506,327,154);
        Place(quick,338,331,156,28);
        source.AcceptsReturn=true;source.AcceptsTab=true;source.MaxLength=65535;
        ActionButton("Circuit Example",22,624,182).Click+=delegate{
            if(source.Text.Trim().Length>0 && source.Text!="E=mc^2" && MessageBox.Show("Replace your current code with the circuit example?",Text,MessageBoxButtons.YesNo)!=DialogResult.Yes)return;
            source.Text=Latex.Circuit.Replace("\r\n","\n").Replace("\n","\r\n"); quick.Checked=false;
        };
        compile.Click+=async delegate {await Generate();};
        save.Click+=async delegate {
            if(png==null)await Generate();
            if(png==null || IsDisposed)return;
            WriteOutput();
            DialogResult=DialogResult.OK;
        };
        KeyPreview=true;
        KeyDown+=(s,e)=>{if(e.Control && e.KeyCode==Keys.Enter){e.SuppressKeyPress=true;save.PerformClick();}};
        string input=File.ReadAllText(Path.Combine(folder,"input"));
        int split=input.IndexOf('\n');
        int pt=int.Parse(input.Substring(0,split));
        if(pt>0){points.Value=pt; save.Text="Update";}
        source.Text=input.Substring(split+1);
        quick.Checked=File.Exists(Path.Combine(folder,"quick"));
        string fontFile=Path.Combine(folder,"font");
        mathFont.SelectedItem=ReadFont(pt>0 || File.Exists(fontFile)?fontFile:preference);
        EventHandler changed=delegate {
            version++; png=null;
            if(preview.Image!=null){preview.Image.Dispose();preview.Image=null;}
            status.ForeColor=ForeColor;
            setDefault.Enabled=mathFont.Enabled=!quick.Checked;
            status.Text=quick.Checked?"Quick mode uses a fixed font. Clear Quick mode to choose a math font.":
                "Paste your LaTeX code and click "+save.Text+" or press Ctrl + Enter.";
        };
        source.TextChanged+=changed; points.ValueChanged+=changed;quick.CheckedChanged+=changed;
        mathFont.SelectedIndexChanged+=async delegate {
            changed(null,null);
            if(quick.Checked || String.IsNullOrWhiteSpace(source.Text) || !Visible)return;
            if(working){refreshPending=true;return;}
            await Generate();
        };
        source.TextChanged+=delegate{refreshPending=false;};
        quick.CheckedChanged+=delegate{refreshPending=false;};
        changed(null,null);
        Shown+=delegate {source.Focus(); source.SelectAll();};
        FormClosing+=(s,e)=>{if(working)e.Cancel=true;};
    }
    void WriteOutput(){
        File.WriteAllBytes(Path.Combine(folder,"formula.png"),png);
        File.WriteAllText(Path.Combine(folder,"result"),points.Value+"\n"+source.Text);
        File.WriteAllText(Path.Combine(folder,"engine"),quick.Checked?"quick":"tex");
        File.WriteAllText(Path.Combine(folder,"font"),ChosenFont);
    }
    public static byte[] Raster(string tex,int pt) {
        tex=tex.Trim();
        foreach(string pair in new[]{"$$|$$","$|$",@"\[|\]",@"\(|\)"}) {
            var ends=pair.Split('|');
            if(tex.Length>=2*ends[0].Length && tex.StartsWith(ends[0]) && tex.EndsWith(ends[1])){
                tex=tex.Substring(ends[0].Length,tex.Length-2*ends[0].Length).Trim(); break;
            }
        }
        if(tex.Length==0 || tex.Length>4096) throw new Exception("Enter a formula of up to 4,096 characters.");
        double size=pt*6;
        var f=WpfTeXFormulaParser.Instance.Parse(tex);
        var env=WpfTeXEnvironment.Create(scale:size,foreground:System.Windows.Media.Brushes.Black);
        var bounds=f.RenderToGeometry(env,size).Bounds;
        if(bounds.IsEmpty || bounds.Width>16000 || bounds.Height>8000 || bounds.Width*bounds.Height>24000000)
            throw new Exception("Reduce the size or split the formula.");
        var bmp=f.RenderToBitmap(env,size,2,2);
        var encoder=new PngBitmapEncoder();
        encoder.Frames.Add(BitmapFrame.Create(bmp));
        using(var stream=new MemoryStream()){encoder.Save(stream);return stream.ToArray();}
    }
    async System.Threading.Tasks.Task Generate(){
        if(working)return;
        working=true;save.Enabled=compile.Enabled=false;
        int initial=version;
        string code=source.Text;
        string face=ChosenFont;
        int pt=(int)points.Value;
        status.ForeColor=ForeColor;
        status.Text="Compiling… New packages may need to be downloaded.";
        try{
            byte[] bytes=quick.Checked?Raster(code,pt):await System.Threading.Tasks.Task.Run(()=>Latex.Compile(folder,code,pt,face));
            if(initial!=version)return;
            if(preview.Image!=null)preview.Image.Dispose();
            using(var stream=new MemoryStream(bytes))
            using(var image=Image.FromStream(stream)) preview.Image=new Bitmap(image);
            png=bytes;
            status.Text=(quick.Checked?"Quick mode (fixed font)":face)+"   ·   Press Ctrl + Enter to confirm";
        }catch(Exception ex){
            if(initial==version){
                png=null;status.ForeColor=Color.Firebrick;
                status.Text="Preview failed. Check the source, font availability and LaTeX packages.";
                MessageBox.Show(this,ex.Message,"Compilation error",MessageBoxButtons.OK,MessageBoxIcon.Warning);
            }
        }finally{
            working=false;save.Enabled=compile.Enabled=true;
            if(refreshPending){
                refreshPending=false;
                BeginInvoke(new Action(()=>compile.PerformClick()));
            }
        }
    }
    [STAThread] static int Main(string[] args){
        if(args.Length==0)return 1;
        Application.EnableVisualStyles();
        using(var editor=new Editor(args[0])){
            if(args.Length==2 && args[1]=="--test"){
                try{
                    editor.png=editor.quick.Checked?Raster(editor.source.Text,(int)editor.points.Value):Latex.Compile(args[0],editor.source.Text,(int)editor.points.Value,editor.ChosenFont);
                    editor.WriteOutput();return 0;
                }catch(Exception e){File.WriteAllText(Path.Combine(args[0],"error"),e.ToString());return 2;}
            }
            return editor.ShowDialog()==DialogResult.OK?0:1;
        }
    }
}

