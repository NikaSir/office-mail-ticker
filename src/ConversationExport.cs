using System;
using System.IO;
using System.Text;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;

namespace OutlookMailTicker
{
    internal static class ConversationExport
    {
        internal const long FileLimit=100L*1024*1024, TotalLimit=1024L*1024*1024;
        internal static void Run(int host)
        {
            if(!Console.IsInputRedirected||!Console.IsOutputRedirected||host<=0)return;
            object app=null,session=null;
            try{
                var request=ExportWire.ReadRequest(Console.OpenStandardInput());
                app=OutlookPaneWorker.GetOutlookApplication(host);
                session=((dynamic)app).GetNamespace("MAPI");
                var result=Execute(request,(record,path)=>OutlookReader.SaveExportItem(session,record,path));
                ExportWire.WriteResult(Console.OpenStandardOutput(),result);
            }catch(Exception){Environment.ExitCode=1;}
            finally{OutlookReader.Release(session);OutlookReader.Release(app);}
        }
        internal static ExportResult Execute(ExportRequest request,Action<ExportRecord,string> save)
        {
            ExportWire.Validate(request);
            string parent=ValidateFolder(request.Folder);
            string destination=Path.Combine(parent,"OfficeTools_"+DateTime.Now.ToString("yyyyMMdd_HHmmss",CultureInfo.InvariantCulture)+"_"+Guid.NewGuid().ToString("N").Substring(0,8));
            // Keep path length safely below classic Windows COM limits.
            if(destination.Length>155)throw new IOException("Destination path too long.");
            if(Directory.Exists(destination)||File.Exists(destination))throw new IOException("Destination collision.");
            Directory.CreateDirectory(destination);ValidateFolder(destination);
            string stage=Path.Combine(destination,"_pending");
            Directory.CreateDirectory(stage);
            string report=Path.Combine(destination,"Реестр.csv");
            string status=Path.Combine(destination,"НЕ_ЗАВЕРШЕНО.txt");
            using(var mark=new FileStream(status,FileMode.CreateNew,FileAccess.Write))
            using(var w=new StreamWriter(mark,new UTF8Encoding(true)))w.WriteLine("Выгрузка не завершена. Проверьте реестр; не используйте содержимое _pending.");
            int saved=0,duplicates=0,failed=0,number=0;
            long total=0;
            var known=new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
            var archiveRows=new List<ArchiveRow>();
            using(var stream=new FileStream(report,FileMode.CreateNew,FileAccess.Write,FileShare.Read))
            using(var csv=new StreamWriter(stream,new UTF8Encoding(true))){
                csv.WriteLine(request.Archive?String.Join(";",ConversationArchive.Headers):"Номер;Тип;Исходное имя;Дата письма;Тема;Результат;Файл;SHA-256;Размер, байт");csv.Flush();
                foreach(var record in request.Records){
                    number++;
                    string original=record.Index==0?record.Subject+".msg":record.Name;
                    string file=number.ToString("D4",CultureInfo.InvariantCulture)+"_"+SafeName(original,record.Index==0);
                    string temp=Path.Combine(stage,file), target=Path.Combine(destination,file);
                    string outcome="",path="",digest="";long size=0;
                    try{
                        ValidateFolder(destination);ValidateFolder(stage);
                        if(record.Size>FileLimit||total>=TotalLimit)throw new IOException("Size limit.");
                        if(File.Exists(temp)||File.Exists(target)||Directory.Exists(temp)||Directory.Exists(target))throw new IOException("Name collision.");
                        save(record,temp);
                        if(!File.Exists(temp)||(File.GetAttributes(temp)&FileAttributes.ReparsePoint)!=0)throw new IOException("Missing or unsafe output.");
                        size=new FileInfo(temp).Length;
                        if(size>FileLimit||size>TotalLimit-total)throw new IOException("Size limit.");
                        using(var f=new FileStream(temp,FileMode.Open,FileAccess.Read,FileShare.Read))
                        using(var sha=SHA256.Create())digest=BitConverter.ToString(sha.ComputeHash(f)).Replace("-","").ToLowerInvariant();
                        if(record.Index>0&&record.Hash.Length==64&&!String.Equals(record.Hash,digest,StringComparison.OrdinalIgnoreCase))throw new IOException("Attachment content changed.");
                        if(record.Index>0&&request.Deduplicate&&known.TryGetValue(digest,out path)){
                            File.Delete(temp);duplicates++;outcome="Дубликат";
                        }else{
                            File.Move(temp,target);path=request.Archive?(record.Index==0?"Письма/":"Вложения/")+file:file;total+=size;saved++;outcome="Сохранён";
                            if(record.Index>0&&request.Deduplicate)known[digest]=file;
                        }
                    }catch(Exception ex){
                        if(!(ex is IOException||ex is UnauthorizedAccessException||ex is ArgumentException||ex is COMException||ex is RuntimeBinderException||ex is InvalidOperationException||ex is InvalidCastException||ex is OverflowException||ex is NotSupportedException))throw;
                        failed++;outcome="Ошибка (0x"+unchecked((uint)ex.HResult).ToString("X8")+")";path="";
                        try{if(File.Exists(temp))File.Delete(temp);}catch(IOException){}catch(UnauthorizedAccessException){}
                    }
                    if(request.Archive){var row=new ArchiveRow(record,number,original,outcome,path,digest,size);archiveRows.Add(row);csv.WriteLine(String.Join(";",System.Linq.Enumerable.Select(row.Cells(),Cell)));}
                    else csv.WriteLine(String.Join(";",new[]{number.ToString(CultureInfo.InvariantCulture),Cell(record.Index==0?"MSG":"Вложение"),Cell(original),Cell(record.Date.ToString("yyyy-MM-dd HH:mm:ss",CultureInfo.InvariantCulture)),Cell(record.Subject),Cell(outcome),Cell(path),Cell(digest),size.ToString(CultureInfo.InvariantCulture)}));csv.Flush();
                }
            }
            // Only remove an empty staging directory; never recursively delete user data.
            Directory.Delete(stage,false);
            string finish=Path.Combine(destination,"Результат.txt");
            using(var stream=new FileStream(finish,FileMode.CreateNew,FileAccess.Write))
            using(var w=new StreamWriter(stream,new UTF8Encoding(true))){
                w.WriteLine("Сохранено: "+saved+"; дубликаты: "+duplicates+"; ошибки: "+failed);
                w.WriteLine(failed>0?"Ошибки при сохранении; результат неполный.":request.Partial?"Исходная переписка/реестр неполные; выгружены только доступные записи.":"Выгрузка запрошенных записей завершена.");
            }
            string resultPath=request.Archive?ConversationArchive.Create(destination,archiveRows,request.Partial,failed):destination;
            File.Delete(status);
            return new ExportResult(resultPath,saved,duplicates,failed);
        }
        internal static string ValidateFolder(string path)
        {
            if(String.IsNullOrEmpty(path)||path.Length<3||!Char.IsLetter(path[0])||path[1]!=':'||path[2]!='\\')throw new IOException("Local drive required.");
            string full=Path.GetFullPath(path);
            if(!String.Equals(full.TrimEnd('\\'),path.TrimEnd('\\'),StringComparison.OrdinalIgnoreCase))throw new IOException("Noncanonical folder.");
            var drive=new DriveInfo(Path.GetPathRoot(full));
            if(drive.DriveType!=DriveType.Fixed&&drive.DriveType!=DriveType.Removable)throw new IOException("Local disk required.");
            for(DirectoryInfo dir=new DirectoryInfo(full);dir!=null;dir=dir.Parent){
                if(!dir.Exists||(dir.Attributes&FileAttributes.ReparsePoint)!=0)throw new IOException("Unsafe or missing folder.");
            }
            return full;
        }
        internal static string SafeName(string name,bool message)
        {
            var b=new StringBuilder();foreach(char c in name??"")b.Append(c<32||Array.IndexOf(Path.GetInvalidFileNameChars(),c)>=0?'_':c);
            string value=b.ToString().Trim().TrimEnd('.',' ');
            if(value.Length==0)value=message?"Письмо.msg":"Вложение";
            string ext=message?".msg":Path.GetExtension(value);
            if(ext.Length>16)ext="";
            string stem=message&&value.EndsWith(".msg",StringComparison.OrdinalIgnoreCase)?value.Substring(0,value.Length-4):
                !message&&ext.Length>0?value.Substring(0,value.Length-ext.Length):value;
            if(stem.Length>65)stem=stem.Substring(0,65);
            if(stem.TrimEnd('.',' ').Length==0)stem="Файл";
            return stem.TrimEnd('.',' ')+ext;
        }
        internal static string Cell(string value)
        {
            value=(value??"").Replace("\r"," ").Replace("\n"," ");
            string trimmed=value.TrimStart();
            if(trimmed.Length>0&&"=+-@".IndexOf(trimmed[0])>=0)value="'"+value;
            return "\""+value.Replace("\"","\"\"")+"\"";
        }
    }

    internal sealed partial class OutlookReader
    {
        internal static void SaveExportItem(object session,ExportRecord record,string destination)
        {
            object item=null,attachments=null,attachment=null,accessor=null;
            try{
                item=ResolveOutlookItem(session,record.EntryId,record.StoreId);
                if(item==null||!CompareOutlookIds(session,record.EntryId,ReadItemEntryId(item))||
                    !CompareOutlookIds(session,record.StoreId,ReadItemStoreId(item)))throw new IOException("Source unavailable.");
                if(record.Index==0){
                    long size=Convert.ToInt64(((dynamic)item).Size);
                    if(size<0||size>ConversationExport.FileLimit)throw new IOException("Message too large.");
                    // olMSGUnicode (9). SaveAs writes a copy, never calls Save/Move/Delete/Send.
                    ((dynamic)item).SaveAs(destination,9);
                    return;
                }
                attachments=((dynamic)item).Attachments;
                if(record.Index>(int)((dynamic)attachments).Count)throw new IOException("Attachment changed.");
                attachment=((dynamic)attachments)[record.Index];
                string name=(string)((dynamic)attachment).FileName;
                long length=Convert.ToInt64(((dynamic)attachment).Size);
                if(!String.Equals(name,record.Name,StringComparison.Ordinal)||length!=record.Size||length<0||length>ConversationExport.FileLimit)
                    throw new IOException("Attachment changed.");
                accessor=((dynamic)attachment).PropertyAccessor;
                object hidden=ReadAttachmentProperty(accessor,"0x7FFE000B");
                string cid=ReadAttachmentProperty(accessor,"0x3712001F") as string;
                if((hidden is bool&&(bool)hidden)||(!String.IsNullOrWhiteSpace(cid)&&IsInlineImage(name,cid,ReadAttachmentHtml(item))))throw new IOException("Inline attachment.");
                // Export ordinary by-value files only; OLE/link/embedded items are not silently dereferenced.
                if((int)((dynamic)attachment).Type!=1)throw new IOException("Unsupported attachment type.");
                ((dynamic)attachment).SaveAsFile(destination);
            }finally{Release(accessor);Release(attachment);Release(attachments);Release(item);}
        }
    }
}
