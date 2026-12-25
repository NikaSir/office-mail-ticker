using System;
using System.IO;
using System.Linq;
using System.IO.Compression;
using System.Xml;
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
            var mixed=new[]{new ExportRecord("AA","BB",0,"",0,"","Тема & <тест>",date,"Анна","Входящее"),records[0],records[1],records[2],records[3]};
            var archive=new ExportRequest(folder,true,false,mixed,true);
            using(var ms=new MemoryStream()){ExportWire.WriteRequest(ms,archive);ms.Position=0;var decoded=ExportWire.ReadRequest(ms);Check(decoded.Archive&&decoded.Records[0].Sender=="Анна","Archive protocol v2");}
            var packed=ConversationExport.Execute(archive,(record,path)=>File.WriteAllBytes(path,new byte[]{1,2,(byte)(record.Index==3?3:1)}));
            Check(packed.Folder.EndsWith("Переписка_НЕПОЛНАЯ.zip")&&packed.Failed==1&&packed.Duplicates==1,"Incomplete archive labelled");
            using(var fs=File.OpenRead(packed.Folder))using(var zip=new ZipArchive(fs,ZipArchiveMode.Read)){
                Check(zip.Entries.Count==8&&zip.Entries.Count(e=>e.FullName.StartsWith("Письма/"))==1&&zip.Entries.Count(e=>e.FullName.StartsWith("Вложения/"))==2,"ZIP contents");
                foreach(var name in new[]{"Хронология.docx","Реестр.xlsx"}){
                    using(var ms=new MemoryStream()){using(var entry=zip.GetEntry(name).Open())entry.CopyTo(ms);ms.Position=0;using(var doc=new ZipArchive(ms,ZipArchiveMode.Read)){
                        foreach(var e in doc.Entries)using(var data=e.Open()){var xml=new XmlDocument();xml.Load(data);}
                        Check(doc.GetEntry("[Content_Types].xml")!=null,"OOXML package");
                    }}
                }
                using(var reader=new StreamReader(zip.GetEntry("Реестр.csv").Open()))Check(reader.ReadToEnd().Contains("Вложения/"),"Archive registry paths");
            }
            Check(Directory.GetFiles(Path.GetDirectoryName(packed.Folder)).Length==1,"Only final verified ZIP remains");
        }finally{Directory.Delete(folder,true);}
        Console.WriteLine("PASS explicit local export wire, duplicate content, file names, manifest and failure paths");
    }
}
