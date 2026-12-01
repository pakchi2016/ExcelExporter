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
         
