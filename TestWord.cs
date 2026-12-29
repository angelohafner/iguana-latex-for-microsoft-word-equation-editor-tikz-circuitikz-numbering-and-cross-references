using System;
using System.Diagnostics;
using System.IO;
class TestWord {
    static void CheckLayout(dynamic doc,string key,int index){
        doc.Repaginate();
        dynamic pic=doc.InlineShapes[index];
        dynamic page=pic.Range.Sections[1].PageSetup;
        dynamic number=doc.Bookmarks["IgEq_"+key].Range;
        if(doc.Range(pic.Range.Start-1,number.End).Font.Underline!=0)throw new Exception("Underline");
        dynamic start=pic.Range.Duplicate;
        start.Collapse(1);
        float center=start.Information[5]+pic.Width/2f;
        float right=doc.Range(number.End,number.End).Information[5];
        float edge=page.PageWidth-page.RightMargin;
        float expected=page.LeftMargin+(page.PageWidth-page.LeftMargin-page.RightMargin)/2f;
        Console.WriteLine("Right {0}/{1}, center {2}/{3}, line {4}/{5}",right,edge,center,expected,number.Information[10],start.Information[10]);
        if(Math.Abs(right-edge)>2 || Math.Abs(center-expected)>2 || number.Information[10]!=start.Information[10])
            throw new Exception("Layout");
    }
    [STAThread] static int Main(){
        dynamic w=Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application"));
        try{
            w.DisplayAlerts=0;
            dynamic doc=w.Documents.Add();
            if(!w.COMAddIns.Item("IguanaWord.Connect").Connect)throw new Exception("COM");
            Console.WriteLine("Connected");
            var plugin=new Connect();
            Array custom=null;
            plugin.OnConnection((object)w,0,null,ref custom);
            string formula=File.ReadAllText("demo.tex");
            string file=Path.GetFullPath("Teste-"+Guid.NewGuid().ToString("N")+".docx");
            for(int i=0;i<2;i++){
                plugin.Run(i,dir=>{
                    var input=Path.Combine(dir,"input");
                    string prior=File.ReadAllText(input);
                    Console.WriteLine(prior);
                    if(i==1 && prior!="14\n"+formula)throw new Exception("Source");
                    string tex="14\n"+(i==0?formula:@"\int_0^1 x^2\,dx");
                    File.WriteAllText(input,tex);
                    using(var p=Process.Start("bin\\Editor.exe","\""+dir+"\" --test")){
                        p.WaitForExit();if(p.ExitCode!=0)throw new Exception(File.ReadAllText(Path.Combine(dir,"error")));
                    }
                    if(File.ReadAllText(Path.Combine(dir,"result"))!=tex)throw new Exception("Source mismatch");
                });
                Console.WriteLine(doc.InlineShapes.Count);
                if(doc.InlineShapes.Count!=1)throw new Exception("Count");
                if(i==0){
                    doc.InlineShapes[1].Range.Font.Underline=1;
                    plugin.References(false,"eq:teste");
                    CheckLayout(doc,"eq_teste",1);
                    doc.Range(doc.Content.End-1,doc.Content.End-1).InsertAfter("\rVer ");
                    doc.Range(doc.Content.End-1,doc.Content.End-1).Select();
                    w.Selection.Font.Underline=1;
                    plugin.References(true,"eq:teste");
                    Console.WriteLine(doc.Content.Text);
                    doc.SaveAs2(file,16,AddToRecentFiles:false);
                    Console.WriteLine("Saved");
                    doc.Close(0);
                    doc=w.Documents.Open(file,AddToRecentFiles:false);
                    doc.InlineShapes[1].Range.Select();
                }
            }
            CheckLayout(doc,"eq_teste",1);
            doc.Range(0,0).InsertBefore("\r");
            doc.Range(0,0).Select();
            plugin.Run(0,dir=>{
                File.WriteAllText(Path.Combine(dir,"input"),"14\nE=mc^2");
                using(var p=Process.Start("bin\\Editor.exe","\""+dir+"\" --test")){
                    p.WaitForExit();if(p.ExitCode!=0)throw new Exception("Editor");
                }
            });
            plugin.References(false,"eq:energia");
            doc.Fields.Update();doc.Fields.Update();
            string content=doc.Content.Text;
            Console.WriteLine(content);
            if(!content.Contains("Ver (2)") || !content.Contains("(1)"))throw new Exception("Reference");
            if(doc.Fields[3].Result.Font.Underline!=0)throw new Exception("Underlined reference");
            CheckLayout(doc,"eq_energia",1);
            CheckLayout(doc,"eq_teste",2);
            doc.InlineShapes[2].Range.Select();
            doc.Range(doc.InlineShapes[2].Range.Start-1,doc.Bookmarks["IgEq_eq_teste"].Range.End).Font.Underline=1;
            plugin.References(false,"eq:teste");
            CheckLayout(doc,"eq_teste",2);
            if(doc.Fields.Count!=3)throw new Exception("Duplicate");
            int last=doc.Content.End-1;
            doc.Range(last,last).InsertAfter("\rAntes Depois");
            dynamic legacy=doc.InlineShapes.AddPicture(Path.GetFullPath("Circuito.png"),false,true,doc.Range(last+7,last+7));
            int pos=legacy.Range.End;
            doc.Range(pos,pos).InsertAfter("  ( )");
            dynamic seq=doc.Fields.Add(doc.Range(pos+3,pos+4),-1,@"SEQ IguanaEq \* ARABIC",false);
            seq.Update();
            doc.Bookmarks.Add("IgEq_antiga",doc.Range(pos+2,seq.Result.End+2));
            legacy.Range.Select();
            plugin.References(false,"antiga");
            CheckLayout(doc,"antiga",3);
            Console.WriteLine(doc.Content.Text);
            if(!doc.Content.Text.Contains("Antes ") || !doc.Content.Text.Contains("Depois") || doc.Fields.Count!=4)throw new Exception("Legacy");
            last=doc.Content.End-1;
            doc.Range(last,last).InsertAfter("\r\u200B( )\t");
            dynamic leftPic=doc.InlineShapes.AddPicture(Path.GetFullPath("Circuito.png"),false,true,doc.Range(last+6,last+6));
            seq=doc.Fields.Add(doc.Range(last+3,last+4),-1,@"SEQ IguanaEq \* ARABIC",false);
            seq.Update();
            doc.Bookmarks.Add("IgEq_esquerda",doc.Range(last+2,seq.Result.End+2));
            leftPic.Range.Select();
            plugin.References(false,"esquerda");
            CheckLayout(doc,"esquerda",4);
            if(doc.Fields.Count!=5)throw new Exception("Left migration");
            doc.Close(0);
            File.Delete(file);
            Console.WriteLine("OK"); return 0;
        }catch(Exception e){Console.WriteLine(e);return 1;}
        finally{w.Quit(0);}
    }
}
