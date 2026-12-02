// より早く処理するためのバージョン。さっきの方が処理は遅いけど確実。数万行規模ならさっきので十分
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

public static class FastExcelXmlToCsvConverter
{
    private static readonly char[] CsvSpecialChars = new[] { ',', '"', '\r', '\n' };
    private static readonly char[] InvalidFileChars = Path.GetInvalidFileNameChars();

    private sealed class SheetInfo
    {
        public string Name;
        public string EntryPath;
    }

    public static void ConvertAllSheets(string xlsxPath, string outputDirectory)
    {
        Directory.CreateDirectory(outputDirectory);

        using (var fs = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, 65536))
        using (var archive = new ZipArchive(fs, ZipArchiveMode.Read))
        {
            var sharedStrings = LoadSharedStringsFast(archive);
            var sheets = GetSheetEntries(archive);

            foreach (var sheet in sheets)
            {
                var sheetEntry = archive.GetEntry(sheet.EntryPath);
                if (sheetEntry == null) continue;

                var safeFileName = SanitizeFileName(sheet.Name) + ".csv";
                var csvPath = Path.Combine(outputDirectory, safeFileName);

                ExportSheetToCsvFast(sheetEntry, sharedStrings, csvPath);
            }
        }
    }

    private static List<string> LoadSharedStringsFast(ZipArchive archive)
    {
        var entry = archive.GetEntry("xl/sharedStrings.xml");
        if (entry == null) return new List<string>(0);

        var nameTable = new NameTable();
        object atomSst = nameTable.Add("sst");
        object atomSi  = nameTable.Add("si");
        object atomRPh = nameTable.Add("rPh");
        object atomT   = nameTable.Add("t");

        var settings = new XmlReaderSettings
        {
            NameTable = nameTable,
            IgnoreWhitespace = false,
            IgnoreComments = true,
            IgnoreProcessingInstructions = true
        };

        List<string> list = null;
        var sb = new StringBuilder(256);

        using (var stream = entry.Open())
        using (var reader = XmlReader.Create(stream, settings))
        {
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element) continue;

                object localName = reader.LocalName;

                if (list == null && object.ReferenceEquals(localName, atomSst))
                {
                    int uniqueCount;
                    string countAttr = reader.GetAttribute("uniqueCount");
                    list = (!string.IsNullOrEmpty(countAttr) && int.TryParse(countAttr, out uniqueCount) && uniqueCount > 0)
                        ? new List<string>(uniqueCount)
                        : new List<string>(1024);
                }
                else if (object.ReferenceEquals(localName, atomSi))
                {
                    if (list == null) list = new List<string>(1024);

                    if (reader.IsEmptyElement)
                    {
                        list.Add(string.Empty);
                        continue;
                    }

                    sb.Clear();
                    int siDepth = reader.Depth;

                    // ReadSubtree() を使わず、Depth が <si> に戻るまで1本のReaderで走査
                    while (reader.Read() && reader.Depth > siDepth)
                    {
                        if (reader.NodeType == XmlNodeType.Element)
                        {
                            object innerName = reader.LocalName;
                            if (object.ReferenceEquals(innerName, atomRPh))
                            {
                                reader.Skip();
                                // Skip() 後は次のノードに位置しているため、そのまま判定へ
                                if (reader.Depth <= siDepth) break;
                                if (reader.NodeType == XmlNodeType.Element && object.ReferenceEquals(reader.LocalName, atomT))
                                {
                                    sb.Append(reader.ReadElementContentAsString());
                                }
                            }
                            else if (object.ReferenceEquals(innerName, atomT))
                            {
                                sb.Append(reader.ReadElementContentAsString());
                            }
                        }
                    }

                    list.Add(sb.ToString());
                }
            }
        }

        return list ?? new List<string>(0);
    }

    private static List<SheetInfo> GetSheetEntries(ZipArchive archive)
    {
        var result = new List<SheetInfo>();
        var relsEntry = archive.GetEntry("xl/_rels/workbook.xml.rels");
        var wbEntry = archive.GetEntry("xl/workbook.xml");
        if (relsEntry == null || wbEntry == null) return result;

        var relMap = new Dictionary<string, string>(StringComparer.Ordinal);
        using (var relStream = relsEntry.Open())
        using (var reader = XmlReader.Create(relStream))
        {
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "Relationship")
                {
                    var id = reader.GetAttribute("Id");
                    var target = reader.GetAttribute("Target");
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target))
                    {
                        var normalized = target.Replace('\\', '/').TrimStart('/');
                        if (!normalized.StartsWith("xl/", StringComparison.OrdinalIgnoreCase))
                        {
                            normalized = "xl/" + normalized;
                        }
                        relMap[id] = normalized;
                    }
                }
            }
        }

        using (var wbStream = wbEntry.Open())
        using (var reader = XmlReader.Create(wbStream))
        {
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "sheet")
                {
                    var name = reader.GetAttribute("name");
                    string rId = null;

                    if (reader.MoveToFirstAttribute())
                    {
                        do
                        {
                            if (reader.LocalName == "id")
                            {
                                rId = reader.Value;
                                break;
                            }
                        } while (reader.MoveToNextAttribute());
                        reader.MoveToElement();
                    }

                    string path;
                    if (!string.IsNullOrEmpty(name) && rId != null && relMap.TryGetValue(rId, out path))
                    {
                        result.Add(new SheetInfo { Name = name, EntryPath = path });
                    }
                }
            }
        }

        return result;
    }

    private static void ExportSheetToCsvFast(ZipArchiveEntry sheetEntry, List<string> sharedStrings, string csvPath)
    {
        var encoding = new UTF8Encoding(false);

        // NameTable で要素名をアトム化し、参照比較で高速判定する
        var nameTable = new NameTable();
        object atomRow = nameTable.Add("row");
        object atomC   = nameTable.Add("c");
        object atomV   = nameTable.Add("v");
        object atomT   = nameTable.Add("t");
        object atomF   = nameTable.Add("f");

        var settings = new XmlReaderSettings
        {
            NameTable = nameTable,
            IgnoreWhitespace = true,
            IgnoreComments = true,
            IgnoreProcessingInstructions = true
        };

        // StringBuilder を全行で1本だけ使い回し、GC負荷を最小限に抑える
        var lineBuffer = new StringBuilder(4096);

        // StreamWriter のバッファを 64KB に拡大してディスク I/O を最適化
        using (var stream = sheetEntry.Open())
        using (var reader = XmlReader.Create(stream, settings))
        using (var writer = new StreamWriter(csvPath, false, encoding, 65536))
        {
            while (reader.Read())
            {
                if (reader.NodeType != XmlNodeType.Element || !object.ReferenceEquals(reader.LocalName, atomRow))
                {
                    continue;
                }

                if (reader.IsEmptyElement)
                {
                    writer.WriteLine();
                    continue;
                }

                lineBuffer.Clear();
                int nextColIndex = 0;
                int rowDepth = reader.Depth;

                // 1本の XmlReader のまま行の終端まで走査
                while (reader.Read() && reader.Depth > rowDepth)
                {
                    if (reader.NodeType != XmlNodeType.Element || !object.ReferenceEquals(reader.LocalName, atomC))
                    {
                        continue;
                    }

                    int colIndex = GetColumnIndex(reader.GetAttribute("r"));
                    string cellType = reader.GetAttribute("t");
                    string rawValue = string.Empty;

                    if (!reader.IsEmptyElement)
                    {
                        int cellDepth = reader.Depth;
                        while (reader.Read() && reader.Depth > cellDepth)
                        {
                            if (reader.NodeType == XmlNodeType.Element)
                            {
                                object cellInner = reader.LocalName;
                                if (object.ReferenceEquals(cellInner, atomV) || object.ReferenceEquals(cellInner, atomT))
                                {
                                    rawValue = reader.ReadElementContentAsString();
                                }
                                else if (object.ReferenceEquals(cellInner, atomF))
                                {
                                    // 数式本体はスキップして走査コストを省く
                                    reader.Skip();
                                }
                            }
                        }
                    }

                    string resolved = ResolveCellValue(cellType, rawValue, sharedStrings);

                    if (colIndex >= nextColIndex)
                    {
                        // 省略された空白セル分のカンマを直接補完
                        int gap = colIndex - nextColIndex;
                        if (gap > 0)
                        {
                            lineBuffer.Append(',', gap);
                        }
                        AppendCsvField(lineBuffer, resolved);
                        nextColIndex = colIndex + 1;
                    }
                }

                writer.WriteLine(lineBuffer.ToString());
            }
        }
    }

    private static string ResolveCellValue(string cellType, string rawValue, List<string> sharedStrings)
    {
        if (string.IsNullOrEmpty(rawValue)) return string.Empty;

        int index;
        if (cellType == "s" && int.TryParse(rawValue, out index))
        {
            return (index >= 0 && index < sharedStrings.Count) ? sharedStrings[index] : string.Empty;
        }

        return rawValue;
    }

    private static void AppendCsvField(StringBuilder sb, string value)
    {
        if (string.IsNullOrEmpty(value)) return;

        if (value.IndexOfAny(CsvSpecialChars) >= 0)
        {
            sb.Append('"');
            // 文字列置換による新規 string 生成を避け、1文字ずつエスケープ追記
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (c == '"') sb.Append("\"\"");
                else sb.Append(c);
            }
            sb.Append('"');
        }
        else
        {
            sb.Append(value);
        }
    }

    private static int GetColumnIndex(string cellReference)
    {
        if (string.IsNullOrEmpty(cellReference)) return -1;

        int index = 0;
        for (int i = 0; i < cellReference.Length; i++)
        {
            char ch = cellReference[i];
            if (ch >= 'A' && ch <= 'Z')
            {
                index = index * 26 + (ch - 'A' + 1);
            }
            else if (ch >= 'a' && ch <= 'z')
            {
                index = index * 26 + (ch - 'a' + 1);
            }
            else
            {
                break;
            }
        }
        return index - 1;
    }

    private static string SanitizeFileName(string name)
    {
        var sb = new StringBuilder(name.Length);
        for (int i = 0; i < name.Length; i++)
        {
            char c = name[i];
            sb.Append(Array.IndexOf(InvalidFileChars, c) >= 0 ? '_' : c);
        }
        return sb.ToString();
    }
}
