# 1. C#コードをコンパイルしてメモリに読み込む
Add-Type -Path "C:\Scripts\ExcelXmlToCsvConverter.cs" -ReferencedAssemblies @(
    "System.Xml",
    "System.IO.Compression",
    "System.IO.Compression.FileSystem"
)

# 2. メソッドを呼び出してCSV出力（フルパス指定が安全）
$excelPath = "C:\Data\sample.xlsx"
$outDir    = "C:\Data\output"

[ExcelXmlToCsvConverter]::ConvertAllSheets($excelPath, $outDir)
