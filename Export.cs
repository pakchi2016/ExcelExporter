using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml;

public static class ExcelXmlToCsvConverter
{
    private sealed class SheetInfo
    {
        public string Name;
        public string EntryPath;
    }

    /// <summary>
    /// Excelファイル(.xlsx)内の全シートを、シート名ごとのCSVファイルとして出力します。（C# 5.0対応）
    /// </summary>
    public static void ConvertAllSheets(string xlsxPath, string outputDirectory)
    {
        Directory.CreateDirectory(outputDirectory);

        // Excelで開いたままでも読み取れるよう FileShare.ReadWrite で開く
        using (var fs = new FileStream(xlsxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
        using (var archive = new ZipArchive(fs, ZipArchiveMode.Read))
        {
            // 1. 共有文字列テーブル (sharedStrings.xml) を読み込む
            var sharedStrings = LoadSharedStrings(archive);

            // 2. ブック構成から「シート名」と「XMLパス」の対応を取得する
            var sheets = GetSheetEntries(archive);

            // 3. 各シートのXMLと共有文字列を突合してCSVに書き出す
            foreach (var sheet in sheets)
            {
                var sheetEntry = archive.GetEntry(sheet.EntryPath);
                if (sheetEntry == null) continue;

                var safeFileName = SanitizeFileName(sheet.Name) + ".csv";
                var csvPath = Path.Combine(outputDirectory, safeFileName);

                ExportSheetToCsv(sheetEntry, sharedStrings, csvPath);
            }
        }
    }

    private static List<string> LoadSharedStrings(ZipArchive archive)
    {
        var list = new List<string>();
        var entry = archive.GetEntry("xl/sharedStrings.xml");
        if (entry == null) return list;

        using (var stream = entry.Open())
        using (var reader = XmlReader.Create(stream, new XmlReaderSettings { IgnoreWhitespace = false }))
        {
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "si")
                {
                    if (reader.IsEmptyElement)
                    {
                        list.Add(string.Empty);
                        continue;
                    }

                    var sb = new StringBuilder();
                    using (var sub = reader.ReadSubtree())
                    {
                        sub.Read(); // <si> 自身を読み飛ばす

                        while (!sub.EOF)
                        {
                            if (sub.NodeType == XmlNodeType.Element)
                            {
                                // ふりがな (<rPh>) は本文に混ざらないようスキップする
                                if (sub.LocalName == "rPh")
                                {
                                    sub.Skip();
                                    continue;
                                }
                                // 書式分割された <t> をすべて連結する
                                if (sub.LocalName == "t")
                                {
                                    sb.Append(sub.ReadElementContentAsString());
                                    continue;
                                }
                            }
                            sub.Read();
                        }
                    }

                    list.Add(sb.ToString());
                }
            }
        }

        return list;
    }

    private static List<SheetInfo> GetSheetEntries(ZipArchive archive)
    {
        var result = new List<SheetInfo>();
        var relsEntry = archive.GetEntry("xl/_rels/workbook.xml.rels");
        var wbEntry = archive.GetEntry("xl/workbook.xml");
        if (relsEntry == null || wbEntry == null) return result;

        // リレーションID (rId1 等) -> XMLパスの辞書を作成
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

        // シート名とリレーションIDを紐付ける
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

    private static void ExportSheetToCsv(ZipArchiveEntry sheetEntry, List<string> sharedStrings, string csvPath)
    {
        var encoding = new UTF8Encoding(false);

        using (var stream = sheetEntry.Open())
        using (var reader = XmlReader.Create(stream))
        using (var writer = new StreamWriter(csvPath, false, encoding))
        {
            while (reader.Read())
            {
                if (reader.NodeType == XmlNodeType.Element && reader.LocalName == "row")
                {
                    if (reader.IsEmptyElement)
                    {
                        writer.WriteLine();
                        continue;
                    }

                    var rowCells = new Dictionary<int, string>();
                    int maxColIndex = -1;

                    using (var rowSub = reader.ReadSubtree())
                    {
                        rowSub.Read(); // <row> 自身を読み飛ばす

                        while (!rowSub.EOF)
                        {
                            if (rowSub.NodeType == XmlNodeType.Element && rowSub.LocalName == "c")
                            {
                                var cellRef = rowSub.GetAttribute("r");
                                var cellType = rowSub.GetAttribute("t");
                                int colIndex = GetColumnIndex(cellRef);

                                string rawValue = string.Empty;

                                if (!rowSub.IsEmptyElement)
                                {
                                    using (var cellSub = rowSub.ReadSubtree())
                                    {
                                        cellSub.Read(); // <c> 自身を読み飛ばす

                                        while (!cellSub.EOF)
                                        {
                                            if (cellSub.NodeType == XmlNodeType.Element)
                                            {
                                                if (cellSub.LocalName == "v" || cellSub.LocalName == "t")
                                                {
                                                    rawValue = cellSub.ReadElementContentAsString();
                                                    continue;
                                                }
                                            }
                                            cellSub.Read();
                                        }
                                    }
                                }

                                string resolvedValue = ResolveCellValue(cellType, rawValue, sharedStrings);
                                if (colIndex >= 0)
                                {
                                    rowCells[colIndex] = resolvedValue;
                                    if (colIndex > maxColIndex) maxColIndex = colIndex;
                                }

                                continue;
                            }
                            rowSub.Read();
                        }
                    }

                    if (maxColIndex >= 0)
                    {
                        var fields = new string[maxColIndex + 1];
                        for (int i = 0; i <= maxColIndex; i++)
                        {
                            string val;
                            fields[i] = rowCells.TryGetValue(i, out val) ? EscapeCsvField(val) : string.Empty;
                        }
                        writer.WriteLine(string.Join(",", fields));
                    }
                    else
                    {
                        writer.WriteLine();
                    }
                }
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

    private static int GetColumnIndex(string cellReference)
    {
        if (string.IsNullOrEmpty(cellReference)) return -1;

        int index = 0;
        foreach (char ch in cellReference)
        {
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

    private static string EscapeCsvField(string value)
    {
        if (value.IndexOfAny(new[] { ',', '"', '\r', '\n' }) >= 0)
        {
            return "\"" + value.Replace("\"", "\"\"") + "\"";
        }
        return value;
    }

    private static string SanitizeFileName(string name)
    {
        var invalidChars = Path.GetInvalidFileNameChars();
        var sb = new StringBuilder(name.Length);
        foreach (char c in name)
        {
            sb.Append(Array.IndexOf(invalidChars, c) >= 0 ? '_' : c);
        }
        return sb.ToString();
    }
}
