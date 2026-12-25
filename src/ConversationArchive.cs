using System;
using System.IO;
using System.IO.Compression;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace OutlookMailTicker
{
    internal sealed class ArchiveRow
    {
        internal readonly ExportRecord Record;
        internal readonly int Number;
        internal readonly string Original, Outcome, Path, Hash;
        internal readonly long Size;
        internal ArchiveRow(ExportRecord record,int number,string original,string outcome,string path,string hash,long size)
        {Record=record;Number=number;Original=original;Outcome=outcome;Path=path;Hash=hash;Size=size;}
        internal string[] Cells()
        {return new[]{Number.ToString(CultureInfo.InvariantCulture),Record.Index==0?"MSG":"Вложение",Original,Record.Date.ToString("yyyy-MM-dd HH:mm:ss",CultureInfo.InvariantCulture),Record.Sender,Record.Direction,Record.Subject,Outcome,Path,Hash,Size.ToString(CultureInfo.InvariantCulture)};}
    }

    // Only the files explicitly produced by this invocation are packaged. No recursive folder scan.
    internal static class ConversationArchive
    {
        private const string W="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private const string S="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string R="http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string Rel="http://schemas.openxmlformats.org/package/2006/relationships";
        private const string Ct="http://schemas.openxmlformats.org/package/2006/content-types";
        internal static readonly string[] Headers={"Номер","Тип","Исходное имя","Дата письма","Отправитель","Направление","Тема","Результат","Файл в архиве","SHA-256","Размер, байт"};

        internal static string Create(string folder,List<ArchiveRow> rows, bool partial, int failed)
        {
            ConversationExport.ValidateFolder(folder);
            bool incomplete=partial||failed>0;
            string doc=Path.Combine(folder,"Хронология.docx"), excel=Path.Combine(folder,"Реестр.xlsx"), manifest=Path.Combine(folder,"SHA256SUMS.txt");
            WriteDoc(doc,rows,incomplete); WriteSheet(excel,rows);
            var files=new SortedDictionary<string,string>(StringComparer.Ordinal);
            foreach(var row in rows.Where(r=>r.Outcome=="Сохранён"))
            {
                string name=Path.GetFileName(row.Path);
                string source=Path.Combine(folder,name);
                if(!File.Exists(source)||Hash(source)!=row.Hash)throw new IOException("Export file integrity mismatch.");
                files.Add(row.Path,source);
            }
            foreach(string name in new[]{"Хронология.docx","Реестр.xlsx","Реестр.csv","Результат.txt"})files.Add(name,Path.Combine(folder,name));
            var digests=new Dictionary<string,string>(StringComparer.Ordinal);
            using(var f=new FileStream(manifest,FileMode.CreateNew,FileAccess.Write))
            using(var writer=new StreamWriter(f,new UTF8Encoding(false)))
                foreach(var pair in files){string hash=Hash(pair.Value);digests.Add(pair.Key,hash);writer.WriteLine(hash+"  "+pair.Key);}
            files.Add("SHA256SUMS.txt",manifest);digests.Add("SHA256SUMS.txt",Hash(manifest));
            string final=Path.Combine(folder,incomplete?"Переписка_НЕПОЛНАЯ.zip":"Переписка.zip"), staging=final+".partial";
            using(var stream=new FileStream(staging,FileMode.CreateNew,FileAccess.ReadWrite))
            using(var zip=new ZipArchive(stream,ZipArchiveMode.Create))
                foreach(var pair in files)
                {
                    if((File.GetAttributes(pair.Value)&FileAttributes.ReparsePoint)!=0)throw new IOException("Unsafe source.");
                    var entry=zip.CreateEntry(pair.Key,CompressionLevel.Optimal);
                    using(var input=File.OpenRead(pair.Value))using(var output=entry.Open())input.CopyTo(output);
                }
            using(var stream=File.OpenRead(staging))
            using(var zip=new ZipArchive(stream,ZipArchiveMode.Read))
            {
                if(zip.Entries.Count!=files.Count)throw new IOException("ZIP entry count mismatch.");
                foreach(var e in zip.Entries)
                    using(var input=e.Open())using(var sha=SHA256.Create())
                        if(!digests.ContainsKey(e.FullName)||Hex(sha.ComputeHash(input))!=digests[e.FullName])throw new IOException("ZIP integrity mismatch.");
            }
            File.Move(staging,final);
            // Keep the unpacked export until the verified ZIP exists; remove only known generated files.
            foreach(var pair in files)
                try{if(Hash(pair.Value)==digests[pair.Key])File.Delete(pair.Value);}catch(IOException){}catch(UnauthorizedAccessException){}
            return final;
        }

        private static string Hex(byte[] bytes){return BitConverter.ToString(bytes).Replace("-","").ToLowerInvariant();}
        private static string Hash(string path)
        {
            if((File.GetAttributes(path)&FileAttributes.ReparsePoint)!=0)throw new IOException("Unsafe source.");
            using(var f=File.OpenRead(path))using(var sha=SHA256.Create())return Hex(sha.ComputeHash(f));
        }
        private static string Clean(string value)
        {
            var b=new StringBuilder();value=value??"";
            for(int i=0;i<value.Length;i++)
                if(Char.IsHighSurrogate(value[i])&&i+1<value.Length&&Char.IsLowSurrogate(value[i+1])){b.Append(value[i]);b.Append(value[++i]);}
                else if(XmlConvert.IsXmlChar(value[i]))b.Append(value[i]);else b.Append(' ');
            return b.ToString();
        }
        private static void Xml(ZipArchive zip,string name,Action<XmlWriter> write)
        {
            using(var output=zip.CreateEntry(name,CompressionLevel.Optimal).Open())
            using(var x=XmlWriter.Create(output,new XmlWriterSettings{Encoding=new UTF8Encoding(false),Indent=false}))
            {x.WriteStartDocument();write(x);x.WriteEndDocument();}
        }
        private static void E(XmlWriter x,string ns,string name,params string[] attrs)
        {x.WriteStartElement(name,ns);for(int i=0;i<attrs.Length;i+=2)x.WriteAttributeString(attrs[i],attrs[i+1]);x.WriteEndElement();}
        private static void Types(ZipArchive z,params string[] pairs)
        {Xml(z,"[Content_Types].xml",x=>{x.WriteStartElement("Types",Ct);E(x,Ct,"Default","Extension","rels","ContentType","application/vnd.openxmlformats-package.relationships+xml");E(x,Ct,"Default","Extension","xml","ContentType","application/xml");for(int i=0;i<pairs.Length;i+=2)E(x,Ct,"Override","PartName",pairs[i],"ContentType",pairs[i+1]);x.WriteEndElement();});}
        private static void Relationships(ZipArchive z,string name,string type,string target)
        {Xml(z,name,x=>{x.WriteStartElement("Relationships",Rel);E(x,Rel,"Relationship","Id","rId1","Type",R+"/"+type,"Target",target);x.WriteEndElement();});}
        private static void Paragraph(XmlWriter x,string text,bool bold)
        {
            x.WriteStartElement("w","p",W);x.WriteStartElement("w","r",W);
            if(bold){x.WriteStartElement("w","rPr",W);x.WriteStartElement("w","b",W);x.WriteEndElement();x.WriteEndElement();}
            x.WriteStartElement("w","t",W);x.WriteAttributeString("xml","space","http://www.w3.org/XML/1998/namespace","preserve");x.WriteString(Clean(text));x.WriteEndElement();x.WriteEndElement();x.WriteEndElement();
        }
        private static void WriteDoc(string path,List<ArchiveRow> rows,bool partial)
        {
            using(var f=new FileStream(path,FileMode.CreateNew,FileAccess.ReadWrite))
            using(var z=new ZipArchive(f,ZipArchiveMode.Create))
            {
                Types(z,"/word/document.xml","application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml");
                Relationships(z,"_rels/.rels","officeDocument","word/document.xml");
                Xml(z,"word/document.xml",x=>{
                    x.WriteStartElement("w","document",W);x.WriteStartElement("w","body",W);
                    Paragraph(x,"Хронология переписки",true);
                    Paragraph(x,partial?"НЕПОЛНЫЙ АРХИВ — проверьте реестр и ошибки.":"Архив выбранного дерева переписки.",true);
                    Paragraph(x,"Хронология по метаданным Outlook, без пересказа содержания; оригиналы писем — MSG. Дата и время как в дереве.",false);
                    foreach(var row in rows.Where(r=>r.Record.Index==0).OrderBy(r=>r.Record.Date).ThenBy(r=>r.Number))
                    {
                        Paragraph(x,row.Record.Date.ToString("dd.MM.yyyy HH:mm:ss",CultureInfo.InvariantCulture)+"  |  "+row.Record.Sender+"  |  "+row.Record.Direction,true);
                        Paragraph(x,row.Record.Subject,false);
                        Paragraph(x,row.Outcome+(row.Path.Length>0?" — "+row.Path:""),false);
                        foreach(var att in rows.Where(r=>r.Record.Index>0&&String.Equals(r.Record.EntryId,row.Record.EntryId,StringComparison.OrdinalIgnoreCase)&&String.Equals(r.Record.StoreId,row.Record.StoreId,StringComparison.OrdinalIgnoreCase)))
                            Paragraph(x,"Вложение: "+att.Original+" — "+att.Outcome+(att.Path.Length>0?" — "+att.Path:""),false);
                    }
                    x.WriteEndElement();x.WriteEndElement();
                });
            }
        }
        private static void SheetRow(XmlWriter x,int n,string[] cells)
        {
            x.WriteStartElement("row",S);x.WriteAttributeString("r",n.ToString(CultureInfo.InvariantCulture));
            for(int i=0;i<cells.Length;i++)
            {
                x.WriteStartElement("c",S);x.WriteAttributeString("r",((char)('A'+i)).ToString()+n.ToString(CultureInfo.InvariantCulture));x.WriteAttributeString("t","inlineStr");
                x.WriteStartElement("is",S);x.WriteStartElement("t",S);
                x.WriteAttributeString("xml","space","http://www.w3.org/XML/1998/namespace","preserve");
                x.WriteString(Clean(cells[i]));x.WriteEndElement();x.WriteEndElement();x.WriteEndElement();
            }
            x.WriteEndElement();
        }
        private static void WriteSheet(string path,List<ArchiveRow> rows)
        {
            using(var f=new FileStream(path,FileMode.CreateNew,FileAccess.ReadWrite))
            using(var z=new ZipArchive(f,ZipArchiveMode.Create))
            {
                Types(z,"/xl/workbook.xml","application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml","/xl/worksheets/sheet1.xml","application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");
                Relationships(z,"_rels/.rels","officeDocument","xl/workbook.xml");
                Relationships(z,"xl/_rels/workbook.xml.rels","worksheet","worksheets/sheet1.xml");
                Xml(z,"xl/workbook.xml",x=>{
                    x.WriteStartElement("workbook",S);x.WriteStartElement("sheets",S);x.WriteStartElement("sheet",S);x.WriteAttributeString("name","Реестр");x.WriteAttributeString("sheetId","1");x.WriteAttributeString("r","id",R,"rId1");x.WriteEndElement();x.WriteEndElement();x.WriteEndElement();
                });
                Xml(z,"xl/worksheets/sheet1.xml",x=>{
                    x.WriteStartElement("worksheet",S);
                    x.WriteStartElement("sheetViews",S);x.WriteStartElement("sheetView",S);x.WriteAttributeString("workbookViewId","0");E(x,S,"pane","ySplit","1","topLeftCell","A2","activePane","bottomLeft","state","frozen");x.WriteEndElement();x.WriteEndElement();
                    x.WriteStartElement("cols",S);int[] widths={9,13,44,22,32,18,55,26,65,68,17};for(int i=0;i<widths.Length;i++)E(x,S,"col","min",(i+1).ToString(),"max",(i+1).ToString(),"width",widths[i].ToString(),"customWidth","1");x.WriteEndElement();
                    x.WriteStartElement("sheetData",S);SheetRow(x,1,Headers);int n=1;foreach(var row in rows)SheetRow(x,++n,row.Cells());x.WriteEndElement();
                    E(x,S,"autoFilter","ref","A1:K"+n.ToString(CultureInfo.InvariantCulture));x.WriteEndElement();
                });
            }
        }
    }
}
