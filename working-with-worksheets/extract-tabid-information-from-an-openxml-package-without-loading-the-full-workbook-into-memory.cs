using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Xml.Linq;

class Program
{
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <excel-file.xlsx>");
            return;
        }

        string filePath = args[0];
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File not found: {filePath}");
            return;
        }

        try
        {
            var tabIds = ExtractTabIds(filePath);
            Console.WriteLine($"TabId information for '{Path.GetFileName(filePath)}':");
            foreach (var kvp in tabIds)
            {
                Console.WriteLine($"Sheet Name: {kvp.Key}, TabId: {kvp.Value}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error extracting TabId: {ex.Message}");
        }
    }

    /// <summary>
    /// Extracts the TabId attribute for each worksheet from the OpenXML package
    /// without loading the workbook into memory via Aspose.Cells.
    /// </summary>
    /// <param name="excelPath">Path to the .xlsx file.</param>
    /// <returns>Dictionary where key is sheet name and value is TabId (0 if not present).</returns>
    static Dictionary<string, int> ExtractTabIds(string excelPath)
    {
        const string workbookEntryPath = "xl/workbook.xml";
        using (FileStream fs = new FileStream(excelPath, FileMode.Open, FileAccess.Read, FileShare.Read))
        using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read, leaveOpen: false))
        {
            ZipArchiveEntry workbookEntry = zip.GetEntry(workbookEntryPath);
            if (workbookEntry == null)
                throw new InvalidOperationException("The package does not contain a workbook.xml part.");

            using (Stream entryStream = workbookEntry.Open())
            {
                XDocument doc = XDocument.Load(entryStream);
                XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

                var result = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                XElement sheetsElement = doc.Root.Element(ns + "sheets");
                if (sheetsElement == null)
                    throw new InvalidOperationException("Invalid workbook.xml: missing <sheets> element.");

                foreach (XElement sheet in sheetsElement.Elements(ns + "sheet"))
                {
                    string name = sheet.Attribute("name")?.Value;
                    string tabIdStr = sheet.Attribute("tabId")?.Value;

                    if (string.IsNullOrEmpty(name))
                        continue; // Skip malformed entries

                    int tabId = 0;
                    if (!string.IsNullOrEmpty(tabIdStr) && int.TryParse(tabIdStr, out int parsed))
                        tabId = parsed;

                    result[name] = tabId;
                }

                return result;
            }
        }
    }
}