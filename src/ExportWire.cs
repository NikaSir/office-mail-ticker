using System;
using System.IO;
using System.Text;
using System.Collections.Generic;

namespace OutlookMailTicker
{
    // One-shot private stdin/stdout protocol. No message bodies or paths in command arguments.
    internal sealed class ExportRecord
    {
        internal readonly string EntryId, StoreId, Name, Hash, Subject, Sender, Direction;
        internal readonly int Index; // zero denotes MSG; one-based Outlook Attachment index otherwise
        internal readonly long Size;
        internal readonly DateTime Date;
        internal ExportRecord(string entry,string store,int index,string name,long size,string hash,string subject,DateTime date,string sender="",string direction="")
        {Sender=sender??"";Direction=direction??"";EntryId=entry;StoreId=store;Index=index;Name=name??"";Size=size;Hash=hash??"";Subject=subject??"";Date=date;}
    }
    internal sealed class ExportRequest
    {
        internal const string Switch="--office-tools-export";
        internal const int MaximumRecords=1024, MaximumMessages=200;
        internal readonly string Folder;
        internal readonly bool Deduplicate, Partial, Archive;
        internal readonly ExportRecord[] Records;
        internal ExportRequest(string folder,bool dedup,bool partial,ExportRecord[] records,bool archive=false)
        {Archive=archive;Folder=folder;Deduplicate=dedup;Partial=partial;Records=records;}
    }
    internal sealed class ExportResult
    {
        internal readonly string Folder;
        internal readonly int Saved,Duplicates,Failed;
        internal ExportResult(string folder,int saved,int duplicates,int failed){Folder=folder;Saved=saved;Duplicates=duplicates;Failed=failed;}
    }
    internal static class ExportWire
    {
        private const int MaxFrame=16*1024*1024;
        private static readonly Encoding Utf8=new UTF8Encoding(false,true);
        internal static void Validate(ExportRequest request)
        {
            if(request==null||String.IsNullOrWhiteSpace(request.Folder)||request.Folder.Length>2048||request.Records==null||
                request.Records.Length==0||request.Records.Length>ExportRequest.MaximumRecords)throw new InvalidDataException("Invalid export request.");
            int messages=0;
            var keys=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach(var r in request.Records){
                if(r==null||!OutlookPaneProtocol.IsValidId(r.EntryId)||!OutlookPaneProtocol.IsValidId(r.StoreId)||r.Index<0||
                    r.Index>OutlookPaneProtocol.MaximumAttachments||r.Size<0||r.Name.Length>4096||r.Subject.Length>4096||r.Sender.Length>4096||r.Direction.Length>64||
                    (r.Hash.Length!=0&&(r.Hash.Length!=64||!OutlookPaneProtocol.IsValidId(r.Hash)))||
                    (r.Index>0&&String.IsNullOrEmpty(r.Name))||!keys.Add(r.StoreId+":"+r.EntryId+":"+r.Index))
                    throw new InvalidDataException("Invalid or repeated export item.");
                if(r.Index==0&&++messages>ExportRequest.MaximumMessages)throw new InvalidDataException("Too many messages.");
            }
            if(request.Archive&&messages==0)throw new InvalidDataException("Archive requires messages.");
        }
        internal static void WriteRequest(Stream stream,ExportRequest r)
        {
            Validate(r);
            WriteFrame(stream,0x51,w=>{
                w.Write(r.Folder);w.Write(r.Deduplicate);w.Write(r.Partial);if(r.Archive)w.Write(true);w.Write(r.Records.Length);
                foreach(var a in r.Records){w.Write(a.EntryId);w.Write(a.StoreId);w.Write(a.Index);w.Write(a.Name);w.Write(a.Size);w.Write(a.Hash);w.Write(a.Subject);w.Write(a.Date.ToBinary());if(r.Archive){w.Write(a.Sender);w.Write(a.Direction);}}
            },r.Archive?(byte)2:(byte)1);
        }
        internal static ExportRequest ReadRequest(Stream stream)
        {
            var r=ReadFrame(stream,0x51,(b,version)=>{
                string folder=b.ReadString();bool dedup=b.ReadBoolean(),partial=b.ReadBoolean();bool archive=version==2&&b.ReadBoolean();int n=b.ReadInt32();
                if(n<=0||n>ExportRequest.MaximumRecords)throw new InvalidDataException("Invalid export count.");
                var rows=new ExportRecord[n];
                for(int i=0;i<n;i++)rows[i]=new ExportRecord(b.ReadString(),b.ReadString(),b.ReadInt32(),b.ReadString(),b.ReadInt64(),b.ReadString(),b.ReadString(),DateTime.FromBinary(b.ReadInt64()),version==2?b.ReadString():"",version==2?b.ReadString():"");
                return new ExportRequest(folder,dedup,partial,rows,archive);
            });
            Validate(r);return r;
        }
        internal static void WriteResult(Stream stream,ExportResult r)
        {WriteFrame(stream,0x52,w=>{w.Write(r.Folder);w.Write(r.Saved);w.Write(r.Duplicates);w.Write(r.Failed);});}
        internal static ExportResult ReadResult(Stream stream)
        {return ReadFrame(stream,0x52,(b,version)=>new ExportResult(b.ReadString(),b.ReadInt32(),b.ReadInt32(),b.ReadInt32()));}
        private static void WriteFrame(Stream stream,byte type,Action<BinaryWriter> body,byte version=1)
        {
            using(var data=new MemoryStream())using(var w=new BinaryWriter(data,Utf8,true)){
                body(w);w.Flush();if(data.Length>MaxFrame)throw new InvalidDataException("Export frame too large.");
                using(var output=new BinaryWriter(stream,Utf8,true)){output.Write(type);output.Write(version);output.Write((int)data.Length);data.WriteTo(stream);output.Flush();}
            }
        }
        private static T ReadFrame<T>(Stream stream,byte type,Func<BinaryReader,byte,T> body)
        {
            using(var input=new BinaryReader(stream,Utf8,true)){
                byte first=input.ReadByte();
                if(first==0xef){if(input.ReadByte()!=0xbb||input.ReadByte()!=0xbf)throw new InvalidDataException();first=input.ReadByte();}
                byte version=input.ReadByte();if(first!=type||(version!=1&&(type!=0x51||version!=2)))throw new InvalidDataException("Invalid export frame.");
                int size=input.ReadInt32();if(size<=0||size>MaxFrame)throw new InvalidDataException();
                byte[] bytes=input.ReadBytes(size);if(bytes.Length!=size)throw new EndOfStreamException();
                using(var data=new MemoryStream(bytes,false))using(var reader=new BinaryReader(data,Utf8)){
                    T result=body(reader,version);if(data.Position!=data.Length)throw new InvalidDataException();return result;
                }
            }
        }
    }
}
