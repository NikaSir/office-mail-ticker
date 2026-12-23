using System;
using System.IO;
using System.Linq;
using OutlookMailTicker;

internal static class ConversationExportTests
{
    private static void Check(bool ok,string message){if(!ok)throw new Exception(message);}
    internal static void Run(){
        string folder=Path.Combine(Path.GetTempPath(),"OfficeToolsExport-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(folder);
        try{
            var date=new DateTime(2026,12,23);
            var records=new[]{
                new ExportRecord("AA","BB",1,"..\\a.pdf",3,"","=formula",date),
                new ExportRecord("AA","BB",2,"a.pdf",3,"","Тема",date),
                new ExportRecord("AA","BB",3,"a.pdf",3,"","Тема",date),
                new ExportRecord("AA","BB",4,"b.pdf",3,new string('a',64),"Тема",date),
                new ExportRecord("AA","BB",0,"",0,"","Тема",date)
            };
            var request=new ExportRequest(folder,true,false,records);
            using(var stream=new MemoryStream()){
                ExportWire.WriteRequest(stream,request);stream.Position=0;
                var decoded=ExportWire.ReadRequest(stream);
                Check(decoded.Records.Length==5&&decoded.Records[3].Index==4&&decoded.Records[0].Name==records[0].Name,"Export wire roundtrip");
            }
            var result=ConversationExport.Execute(request,(record,path)=>File.WriteAllBytes(path,new byte[]{1,2,(byte)(record.Index==2?1:record.Index==3?3:1)}));
            Check(result.Saved==3&&result.Duplicates==1&&result.Failed==1,"Dedup by actual bytes; different revisions and MSG retained; changed hash rejected");
            Check(Directory.GetFiles(result.Folder,"*.pdf").Length==2&&Directory.GetFiles(result.Folder,"*.msg").Length==1,"No overwrite or escaping target");
            Check(!Directory.Exists(Path.Combine(result.Folder,"_pending"))&&!File.Exists(Path.Combine(result.Folder,"НЕ_ЗАВЕРШЕНО.txt")),"Completed marker");
            Check(File.ReadAllText(Path.Combine(result.Folder,"Реестр.csv")).Contains("'=formula"),"CSV formula escaped");
            Check(Directory.GetFiles(folder).Length==0,"All files confined to new export folder");
            bool rejected=false;try{ExportWire.Validate(new ExportRequest(folder,true,false,new[]{records[0],records[0]}));}catch(InvalidDataException){rejected=true;}
            Check(rejected,"Repeated attachment ordinal rejected");
            rejected=false;try{ConversationExport.ValidateFolder(@"\\server\share");}catch(IOException){rejected=true;}
            Check(rejected,"UNC rejected");
            var second=ConversationExport.Execute(new ExportRequest(folder,false,false,new[]{records[0],records[1]}),(record,path)=>File.WriteAllBytes(path,new byte[]{1,2,3}));
            Check(second.Saved==2&&second.Duplicates==0&&second.Folder!=result.Folder,"Dedup off and new folder");
        }finally{Directory.Delete(folder,true);}
        Console.WriteLine("PASS explicit local export wire, duplicate content, file names, manifest and failure paths");
    }
}
