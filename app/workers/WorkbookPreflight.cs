using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.IO.Packaging;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;

// Read package metadata using Windows structured storage and OPC. Neither API
// loads Office, follows relationships or evaluates document content.
public static class WorkbookPreflight
{
    const int ExpandedLimit = 256 * 1024 * 1024;
    static readonly StringComparer IgnoreCase = StringComparer.OrdinalIgnoreCase;
    static readonly Regex ActivePart = new Regex(
        @"macro|vba|activeX|oleObject|embedded|externalLink|connection|queryTable|customUI|webExtension|javascript|attachedToolbars|volatileDependencies|dialogsheet|model\+data",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    static readonly Regex ActiveFormula = new Regex(
        @"(?:^|[^A-Z0-9_])(?:_xlfn\.)?(?:RTD|WEBSERVICE|CALL|REGISTER(?:\.ID)?|EXEC|RUN|SQL\.REQUEST|DDE|IMAGE|PY)\s*\(",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    public static void Check(string file)
    {
        string extension=Path.GetExtension(file);
        bool xlsx=IgnoreCase.Equals(extension,".xlsx");
        if (!xlsx && !IgnoreCase.Equals(extension,".xls")) throw new InvalidDataException("Choose an XLS or XLSX register.");
        byte[] signature=xlsx ? new byte[] {0x50,0x4b,3,4} : new byte[] {0xd0,0xcf,0x11,0xe0,0xa1,0xb1,0x1a,0xe1};
        using (var input=File.OpenRead(file)) {
            foreach (byte expected in signature)
                if (input.ReadByte()!=expected) throw new InvalidDataException("File contents do not match "+extension+". Save the original as a genuine "+extension+" workbook.");
        }
        if (xlsx) CheckPackage(file);
        else CheckBinary(file);
    }

    static void Reject(string reason)
    {
        throw new InvalidDataException(reason + " Use a copy of the register with macros, external data and embedded objects removed.");
    }

    static void CheckPackage(string file)
    {
        using (var stream = File.OpenRead(file))
        using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
        {
            long total = 0;
            var entries = new HashSet<string>(IgnoreCase);
            if (zip.Entries.Count > 8192) throw new InvalidDataException("Workbook has too many package parts.");
            foreach (var entry in zip.Entries)
            {
                total = checked(total + entry.Length);
                if (total > ExpandedLimit) throw new InvalidDataException("Workbook is too large when expanded.");
                if (!entries.Add(entry.FullName)) throw new InvalidDataException("Workbook has duplicate package parts.");
            }
        }
        using (var package = Package.Open(file, FileMode.Open, FileAccess.Read))
        {
            bool workbook = false;
            foreach (var rel in package.GetRelationships())
            {
                CheckRelationship(rel);
                if (!rel.RelationshipType.EndsWith("/officeDocument",StringComparison.Ordinal)) continue;
                var part = package.GetPart(PackUriHelper.ResolvePartUri(rel.SourceUri,rel.TargetUri));
                if (workbook || !IgnoreCase.Equals(part.ContentType,"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"))
                    Reject("The file is not a standard XLSX workbook.");
                workbook = true;
            }
            if (!workbook) throw new InvalidDataException("No XLSX workbook part was found.");
            foreach (var part in package.GetParts())
            {
                // Relationships are checked through their owning parts.
                if (PackUriHelper.IsRelationshipPartUri(part.Uri)) continue;
                string name = Uri.UnescapeDataString(part.Uri.OriginalString);
                if (ActivePart.IsMatch(part.ContentType) || ActivePart.IsMatch(name) ||
                    name.IndexOf("/embeddings/",StringComparison.OrdinalIgnoreCase) >= 0)
                    Reject("The workbook contains active content or external data.");
                foreach (var rel in part.GetRelationships()) CheckRelationship(rel);
                if (part.ContentType.EndsWith("+xml",StringComparison.OrdinalIgnoreCase) || part.ContentType=="application/xml")
                    CheckXml(part);
            }
        }
    }

    static void CheckRelationship(PackageRelationship rel)
    {
        if (ActivePart.IsMatch(rel.RelationshipType)) Reject("The workbook has an active or external-data relationship.");
        if (rel.TargetMode != TargetMode.External) return;
        // A normal clickable web or email hyperlink is user-initiated.
        Uri target = rel.TargetUri;
        if (rel.RelationshipType.EndsWith("/hyperlink",StringComparison.Ordinal) && target.IsAbsoluteUri &&
            (target.Scheme=="https" || target.Scheme=="http" || target.Scheme=="mailto")) return;
        Reject("The workbook references external content.");
    }

    static void CheckXml(PackagePart part)
    {
        var settings = new XmlReaderSettings { XmlResolver=null, DtdProcessing=DtdProcessing.Prohibit, MaxCharactersInDocument=ExpandedLimit };
        using (var stream = part.GetStream(FileMode.Open,FileAccess.Read))
        using (var reader = XmlReader.Create(stream,settings))
        {
            while (!reader.EOF)
            {
                if (reader.NodeType == XmlNodeType.Element)
                {
                    string tag = reader.LocalName;
                    if (tag=="oleObject" || tag=="ddeLink" || tag=="externalReference" || tag=="control" || tag=="webExtension" ||
                        tag=="DataMashup")
                        Reject("The workbook contains a control, object or external link.");
                    if (tag=="definedName")
                    {
                        string name = reader.GetAttribute("name") ?? "";
                        if (Regex.IsMatch(name,@"^(?:_xlnm\.)?Auto_(?:Open|Close|Activate|Deactivate)$",RegexOptions.IgnoreCase) ||
                            IsTrue(reader.GetAttribute("xlm")) || IsTrue(reader.GetAttribute("vbProcedure")) || IsTrue(reader.GetAttribute("function")))
                            Reject("The workbook contains a macro definition.");
                    }
                    if (tag=="f" || tag=="formula" || tag=="formula1" || tag=="formula2" || tag=="definedName")
                    {
                        string formula = reader.ReadElementContentAsString();
                        // Functions printed as text in an ordinary cell formula are passive.
                        formula = Regex.Replace(formula,"\"(?:\"\"|[^\"])*\""," ",RegexOptions.CultureInvariant);
                        if (ActiveFormula.IsMatch(formula) || Regex.IsMatch(formula,@"\|[^!]*!"))
                            Reject("The workbook contains a formula that can request external content.");
                        continue;
                    }
                }
                reader.Read();
            }
        }
    }

    static bool IsTrue(string value) { return value=="1" || IgnoreCase.Equals(value,"true"); }

    // objidl.h IStorage and IEnumSTATSTG. Unused slots preserve the COM vtable.
    [ComImport, Guid("0000000B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface Storage
    {
        void CreateStream();
        void OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr reserved, uint mode, uint flags, out IStream stream);
        void CreateStorage();
        void OpenStorage([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr priority, uint mode, IntPtr excluded, uint reserved, out Storage storage);
        void CopyTo(); void MoveElementTo(); void Commit(); void Revert();
        void EnumElements(int a, IntPtr b, int c, out EnumStats result);
    }
    [ComImport, Guid("0000000D-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface EnumStats
    {
        [PreserveSig] int Next(int count, out System.Runtime.InteropServices.ComTypes.STATSTG stat, out int fetched);
    }
    [DllImport("ole32.dll",CharSet=CharSet.Unicode,PreserveSig=false)]
    static extern void StgOpenStorage(string file, IntPtr priority, uint flags, IntPtr exclude, uint reserved, out Storage storage);

    static void CheckBinary(string file)
    {
        Storage storage;
        StgOpenStorage(file,IntPtr.Zero,0x20,IntPtr.Zero,0,out storage);
        try
        {
            string book = null;
            long size = 0;
            EnumStats entries;
            storage.EnumElements(0,IntPtr.Zero,0,out entries);
            try
            {
                System.Runtime.InteropServices.ComTypes.STATSTG stat;
                int fetched, hr;
                while ((hr=entries.Next(1,out stat,out fetched)) == 0 && fetched==1)
                {
                    string name=stat.pwcsName;
                    if (stat.type==2 && (IgnoreCase.Equals(name,"Workbook") || IgnoreCase.Equals(name,"Book")))
                    {
                        if (book!=null) throw new InvalidDataException("Ambiguous XLS workbook streams.");
                        book=name; size=stat.cbSize;
                    }
                    else if (stat.type==1 && IgnoreCase.Equals(name,"MsoDataStore")) CheckMetadataStorage(storage,name,0);
                    else if (stat.type!=2 || !(name=="\u0005SummaryInformation" || name=="\u0005DocumentSummaryInformation" ||
                        name=="\u0001CompObj" || name=="\u0001Ole"))
                        Reject("The XLS contains a protected, embedded or unsupported storage component.");
                }
                if (hr<0) Marshal.ThrowExceptionForHR(hr);
            }
            finally { Marshal.ReleaseComObject(entries); }
            if (book==null || size<8 || size>ExpandedLimit) throw new InvalidDataException("No supported XLS workbook stream was found.");
            CheckRecords(ReadStorageStream(storage,book,(int)size));
        }
        finally { Marshal.ReleaseComObject(storage); }
    }

    static byte[] ReadStorageStream(Storage storage,string name,int size)
    {
        IStream input;
        storage.OpenStream(name,IntPtr.Zero,0x10,0,out input);
        try {
            var bytes=new byte[size];
            var count=Marshal.AllocCoTaskMem(4);
            try {
                input.Read(bytes,size,count);
                if (Marshal.ReadInt32(count)!=size) throw new InvalidDataException("Incomplete XLS storage stream.");
            } finally { Marshal.FreeCoTaskMem(count); }
            return bytes;
        } finally { Marshal.ReleaseComObject(input); }
    }

    // Office attaches SharePoint content-type metadata to otherwise passive
    // project registers. Only accept the documented, inert XML item kinds here.
    static void CheckMetadataStorage(Storage parent,string name,int depth)
    {
        Storage storage;
        parent.OpenStorage(name,IntPtr.Zero,0x10,IntPtr.Zero,0,out storage);
        try {
            EnumStats entries;
            storage.EnumElements(0,IntPtr.Zero,0,out entries);
            try {
                System.Runtime.InteropServices.ComTypes.STATSTG stat;
                int fetched, hr;
                while ((hr=entries.Next(1,out stat,out fetched))==0 && fetched==1) {
                    if (depth==0 && stat.type==1) {
                        CheckMetadataStorage(storage,stat.pwcsName,1);
                        continue;
                    }
                    if (depth!=1 || stat.type!=2 || (stat.pwcsName!="Item" && stat.pwcsName!="Properties") || stat.cbSize>4*1024*1024)
                        Reject("The XLS contains an unsupported custom data store.");
                    using (var xml=new MemoryStream(ReadStorageStream(storage,stat.pwcsName,(int)stat.cbSize)))
                    using (var reader=XmlReader.Create(xml,new XmlReaderSettings { XmlResolver=null,DtdProcessing=DtdProcessing.Prohibit })) {
                        reader.MoveToContent();
                        bool metadata=(reader.LocalName=="datastoreItem" && reader.NamespaceURI=="http://schemas.openxmlformats.org/officeDocument/2006/customXml") ||
                            (reader.LocalName=="FormTemplates" && reader.NamespaceURI=="http://schemas.microsoft.com/sharepoint/v3/contenttype/forms") ||
                            (reader.LocalName=="contentTypeSchema" && reader.NamespaceURI=="http://schemas.microsoft.com/office/2006/metadata/contentType");
                        if (!metadata) Reject("The XLS contains external or unsupported custom data.");
                        while (reader.Read()) {}
                    }
                }
                if (hr<0) Marshal.ThrowExceptionForHR(hr);
            } finally { Marshal.ReleaseComObject(entries); }
        } finally { Marshal.ReleaseComObject(storage); }
    }

    // MS-XLS BIFF5/8 record boundaries, including all worksheet substreams.
    static void CheckRecords(byte[] bytes)
    {
        if (BitConverter.ToUInt16(bytes,0)!=0x0809 || BitConverter.ToUInt16(bytes,6)!=0x0005)
            throw new InvalidDataException("The file is not an Excel 5/95 or Excel 97-2003 workbook.");
        bool sawSheet=false;
        for (int pos=0; pos<bytes.Length;)
        {
            if (pos+4>bytes.Length) {
                for (;pos<bytes.Length;pos++) if (bytes[pos]!=0) throw new InvalidDataException("Truncated XLS record.");
                break;
            }
            int type=BitConverter.ToUInt16(bytes,pos), len=BitConverter.ToUInt16(bytes,pos+2), data=pos+4;
            if (data+len>bytes.Length) throw new InvalidDataException("Invalid XLS record length.");
            switch (type)
            {
                case 0x0809: // BOF: globals, worksheet, chart are passive substream types.
                    if (len<4) throw new InvalidDataException("Invalid XLS BOF.");
                    int sub=BitConverter.ToUInt16(bytes,data+2);
                    if (sub!=0x0005 && sub!=0x0010 && sub!=0x0020) Reject("The XLS contains a macro or unsupported sheet.");
                    break;
                case 0x0085: // BoundSheet8 sheet type.
                    if (len<7 || (bytes[data+5]!=0 && bytes[data+5]!=2)) Reject("The XLS contains a macro sheet.");
                    sawSheet=true;
                    break;
                case 0x0018: // Lbl flags fProc, fFunc and fVB; built-in Auto_* names.
                    if (len<14) throw new InvalidDataException("Invalid XLS defined name.");
                    int flags=BitConverter.ToUInt16(bytes,data);
                    if ((flags&0x000e)!=0) Reject("The XLS contains a macro definition.");
                    bool unicodeHeader=BitConverter.ToUInt16(bytes,4)>=0x0600;
                    int nameAt=data+(unicodeHeader ? 15 : 14);
                    bool wide=unicodeHeader && len>=15 && (bytes[data+14]&1)!=0;
                    int chars=bytes[data+3], count=chars*(wide ? 2 : 1);
                    if (nameAt+count>data+len) throw new InvalidDataException("Invalid XLS defined name.");
                    if ((flags&0x0020)!=0 && chars==1) {
                        int id=bytes[nameAt];
                        if (id==1 || id==2 || id==10 || id==11) Reject("The XLS contains an automatic macro name.");
                    } else {
                        string name=(wide ? Encoding.Unicode : Encoding.ASCII).GetString(bytes,nameAt,count);
                        if (Regex.IsMatch(name,@"^(?:_xlnm\.)?Auto_(?:Open|Close|Activate|Deactivate)$",RegexOptions.IgnoreCase))
                            Reject("The XLS contains an automatic macro name.");
                    }
                    break;
                case 0x01ae: // Internal self reference is safe; other SUPBOOK kinds link or invoke add-ins.
                    if (len!=4 || BitConverter.ToUInt16(bytes,data+2)!=0x0401) Reject("The XLS references an external workbook or add-in.");
                    break;
                case 0x0017: // BIFF5 internal sheet or the current/local document.
                    if (BitConverter.ToUInt16(bytes,4)<0x0600 && (len<2 || (bytes[data+1]!=3 && !(len==2 && (bytes[data+1]==2 || bytes[data+1]==4)))))
                        Reject("The XLS references an external workbook.");
                    break;
                case 0x002f: case 0x00d3: // FilePass or ObProj.
                    Reject("The XLS is encrypted or contains a macro project.");
                    break;
                case 0x0023: case 0x0801: case 0x0802: case 0x0803: case 0x0805:
                case 0x0806: case 0x0807: case 0x0808: case 0x080a: case 0x0813: case 0x0876:
                case 0x00dc: case 0x01ad: case 0x01b5: case 0x0050: case 0x0051: case 0x0052:
                    Reject("The XLS contains an external data connection, query or linked name.");
                    break;
            }
            pos=data+len;
        }
        if (!sawSheet) throw new InvalidDataException("The XLS workbook has no sheets.");
    }
}
