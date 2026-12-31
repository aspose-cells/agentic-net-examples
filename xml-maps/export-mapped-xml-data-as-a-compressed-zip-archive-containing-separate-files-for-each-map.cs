using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

namespace ExportMappedXmlToZip
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed. The input workbook must exist and contain at least one XML map.
            const string inputWorkbookPath = "input.xlsx";
            const string outputZipPath = "MappedXmlExport.zip";

            // Validate input file existence.
            if (!File.Exists(inputWorkbookPath))
            {
                Console.Error.WriteLine($"Error: Input workbook '{inputWorkbookPath}' not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Access the collection of XML maps defined in the workbook.
                XmlMapCollection xmlMaps = workbook.Worksheets.XmlMaps;

                if (xmlMaps.Count == 0)
                {
                    Console.WriteLine("No XML maps were found in the workbook. Nothing to export.");
                    return;
                }

                // Create (or overwrite) the zip archive that will hold the exported XML files.
                using (FileStream zipFileStream = new FileStream(outputZipPath, FileMode.Create, FileAccess.Write))
                using (ZipArchive zipArchive = new ZipArchive(zipFileStream, ZipArchiveMode.Create, leaveOpen: false))
                {
                    for (int i = 0; i < xmlMaps.Count; i++)
                    {
                        XmlMap map = xmlMaps[i];
                        // Ensure a valid file name for the zip entry.
                        string mapName = string.IsNullOrWhiteSpace(map.Name) ? $"Map_{i}" : map.Name;
                        string entryFileName = $"{mapName}.xml";

                        // Create a new entry in the zip archive.
                        ZipArchiveEntry zipEntry = zipArchive.CreateEntry(entryFileName, CompressionLevel.Optimal);
                        Console.WriteLine($"Exporting XML map '{mapName}' to zip entry '{entryFileName}'.");

                        // Export the XML data directly into the zip entry stream.
                        using (Stream entryStream = zipEntry.Open())
                        {
                            // ExportXml overload that writes to a Stream.
                            workbook.ExportXml(map.Name, entryStream);
                        }
                    }
                }

                Console.WriteLine($"All XML maps have been exported successfully to '{outputZipPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}