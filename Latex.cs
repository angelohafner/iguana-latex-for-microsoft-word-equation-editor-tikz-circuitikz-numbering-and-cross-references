using System;
using System.IO;
using System.Drawing;
using System.Drawing.Imaging;
using System.Text;
using System.Text.RegularExpressions;
using System.Diagnostics;
using System.Runtime.InteropServices;

static class Latex {
    public const string Circuit=@"\begin{circuitikz}
  \draw (0,0) to[battery,l=$V$] (0,3)
    to[R,l=$R$] (4,3)
    to[C,l=$C$] (4,0) -- (0,0);
\end{circuitikz}";
    static string Tool(string name){
        string config=Path.Combine(AppDomain.CurrentDomain.BaseDirectory,"tools.txt");
        if(File.Exists(config))foreach(string file in File.ReadAllLines(config))
            if(Path.GetFileName(file)==name && File.Exists(file))return file;
        foreach(string dir in Environment.GetEnvironmentVariable("PATH").Split(';')){
            if(!Path.IsPathRooted(dir))continue;
            string file=Path.Combine(dir,name);
            if(File.Exists(file))return file;
        }
        throw new Exception("Could not find "+name+". Check the paths in tools.txt and reinstall.");
    }
    static string Run(string dir,string name,string args){
        var info=new ProcessStartInfo(Tool(name),args){WorkingDirectory=dir,UseShellExecute=false,
            CreateNoWindow=true,RedirectStandardError=true,RedirectStandardOutput=true,
            StandardErrorEncoding=Encoding.UTF8,StandardOutputEncoding=Encoding.UTF8};
        using(var proc=Process.Start(info)){
            var errors=proc.StandardError.ReadToEndAsync();
            var output=proc.StandardOutput.ReadToEndAsync();
            if(!proc.WaitForExit(240000)){
                proc.Kill();proc.WaitForExit();
                throw new Exception("Compilation timed out. Check your internet connection and try again.");
            }
            string log=errors.Result+"\n"+output.Result;
            if(proc.ExitCode!=0){
                int pos=log.IndexOf("error:");
                throw new Exception(log.Substring(pos<0?Math.Max(0,log.Length-1500):pos).Trim());
            }
            return log;
        }
    }
    public const string DefaultFont="Computer Modern";
    public static readonly string[] Fonts={
        DefaultFont,"Cambria Math","TeX Gyre Termes Math","TeX Gyre Pagella Math","STIX Two Math","Fira Math"
    };
    // Only these trusted constants are ever inserted into a compilation unit.
    // Font metadata from Word and the per-user preference are never LaTeX input.
    static string FontSetup(string name,string preamble){
        string face;
        switch(name){
            case DefaultFont:return "";
            case "Cambria Math":face="Cambria Math";break;
            case "TeX Gyre Termes Math":face="texgyretermes-math.otf";break;
            case "TeX Gyre Pagella Math":face="texgyrepagella-math.otf";break;
            case "STIX Two Math":face="STIXTwoMath-Regular.otf";break;
            case "Fira Math":face="FiraMath-Regular.otf";break;
            default:throw new ArgumentException("Choose a math font from the list.");
        }
        string packages=Regex.IsMatch(preamble,@"(?m)^[ \t]*\\(?:usepackage|RequirePackage)\s*(?:\[[^\]]*\]\s*)?\{[^}]*\bunicode-math\b")?"":"\\usepackage{unicode-math}\n";
        return packages+"\\setmathfont{"+face+"}\n";
    }
    public static string Document(string code,int pt,string font=DefaultFont){
        string body=code.Trim();
        if(body.Length==0)throw new Exception("Enter LaTeX code.");
        if(Regex.IsMatch(body,@"(?m)^\s*\\documentclass\b")){
            var begin=Regex.Match(body,@"(?m)^(?:[^%\r\n]|\\%)*?(?<start>\\begin\{document\})");
            if(!begin.Success)throw new Exception("Add a document environment to the LaTeX source.");
            var start=begin.Groups["start"];
            string head=body.Substring(0,start.Index);
            return head+"\n"+FontSetup(font,head)+start.Value+@"\pagestyle{empty}"+body.Substring(start.Index+start.Length);
        }
        string preamble="";
        var header=Regex.Match(body,@"\A(?:[ \t]*(?:%[^\r\n]*|\\(?:usepackage|RequirePackage|usetikzlibrary|usepgfplotslibrary|pgfplotsset|definecolor|newcommand|renewcommand|tikzset|ctikzset|setmathfont|setmainfont)\b[^\r\n]*)?(?:\r\n|\n|\r))+");
        if(header.Success){preamble=header.Value;body=body.Substring(header.Length).Trim();}
        if(body.StartsWith(@"\begin{document}"))
            body=Regex.Replace(body,@"^\\begin\{document\}|\\end\{document\}\s*$","").Trim();
        if(body.Length==0)throw new Exception("Add content after the preamble.");
        bool plot=body.Contains(@"\begin{axis}") || body.Contains(@"\addplot");
        bool circuit=body.Contains("circuitikz") || body.Contains("to[");
        bool tikz=circuit || plot || Regex.IsMatch(body,@"\\(tikz|draw|node|path|fill|usetikzlibrary|begin\{tikzpicture\})");
        if(tikz && !body.Contains(@"\begin{") && !body.StartsWith(@"\tikz"))
            body="\\begin{tikzpicture}\n"+body+"\n\\end{tikzpicture}";
        if(plot && !body.Contains(@"\begin{tikzpicture}"))
            body="\\begin{tikzpicture}\n"+body+"\n\\end{tikzpicture}";
        if(!tikz && !Regex.IsMatch(body,@"^(?:\$|\\\[|\\\(|\\begin\{(?:align|equation|gather|multline|tabular|figure|table|center|itemize|enumerate|displaymath))"))
            body="$\\displaystyle "+body+"\n$";
        string packages="";
        foreach(string pkg in new[]{"amsmath","amssymb","xcolor",circuit?"circuitikz":tikz?"tikz":"",plot?"pgfplots":""})
            if(pkg!="" && (font==DefaultFont || pkg!="amssymb") && !Regex.IsMatch(preamble,@"\\(?:usepackage|RequirePackage)(?:\[[^\]]*\])?\{[^}]*\b"+pkg+@"\b"))
                packages+="\\usepackage{"+pkg+"}\n";
        return "\\documentclass{article}\n"+packages+preamble+FontSetup(font,preamble)+
            "\\pagestyle{empty}\\setlength{\\textwidth}{40cm}\\setlength{\\paperwidth}{46cm}\\setlength{\\paperheight}{50cm}\\setlength{\\textheight}{44cm}\n"+
            "\\begin{document}\n\\fontsize{"+pt+"}{"+(pt+3)+"}\\selectfont\n"+body+"\n\\end{document}";
    }
    public static byte[] Compile(string folder,string code,int pt,string font=DefaultFont){
        string dir=Directory.CreateDirectory(Path.Combine(folder,Guid.NewGuid().ToString("N"))).FullName;
        try{
            File.WriteAllText(Path.Combine(dir,"main.tex"),Document(code,pt,font));
            Run(dir,"tectonic.exe","--untrusted --color never main.tex");
            string details=Run(dir,"pdfinfo.exe","main.pdf");
            if(!Regex.IsMatch(details,@"(?m)^Pages:\s+1\s*$"))throw new Exception("Insert one page at a time.");
            var size=Regex.Match(details,@"Page size:\s+([\d.]+) x ([\d.]+)");
            if(!size.Success)throw new Exception("Could not determine the page size.");
            double max=Math.Max(double.Parse(size.Groups[1].Value,System.Globalization.CultureInfo.InvariantCulture),
                double.Parse(size.Groups[2].Value,System.Globalization.CultureInfo.InvariantCulture));
            if(max>1600)throw new Exception("The page is too large. Reduce the figure size.");
            Run(dir,"pdftoppm.exe","-singlefile -r 216 -png main.pdf out");
            using(var src=new Bitmap(Path.Combine(dir,"out.png"))){
                int w=src.Width,h=src.Height,x0=w,y0=h,x1=0,y1=0;
                var data=src.LockBits(new Rectangle(0,0,w,h),ImageLockMode.ReadOnly,PixelFormat.Format32bppArgb);
                int[] row=new int[w];
                for(int y=0;y<h;y++){
                    Marshal.Copy(IntPtr.Add(data.Scan0,y*data.Stride),row,0,w);
                    for(int x=0;x<w;x++)if(row[x]!=-1){
                        x0=Math.Min(x0,x);y0=Math.Min(y0,y);x1=Math.Max(x1,x);y1=y;
                    }
                }
                src.UnlockBits(data);
                if(x0==w)throw new Exception("The page is blank.");
                var box=Rectangle.FromLTRB(Math.Max(0,x0-3),Math.Max(0,y0-3),Math.Min(w,x1+4),Math.Min(h,y1+4));
                using(var cropped=src.Clone(box,PixelFormat.Format32bppArgb))
                using(var stream=new MemoryStream()){
                    cropped.Save(stream,ImageFormat.Png);return stream.ToArray();
                }
            }
        }finally{try{Directory.Delete(dir,true);}catch(IOException){}}
    }
}

