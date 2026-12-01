// Title: Extract and optionally decompress embedded OLE objects from an Excel workbook and save them with their original extensions using Aspose.Cells for .NET
// Common Searches: how to extract embedded OLE objects from an Excel file with Aspose.Cells C# | save OLE object data to original file type using Aspose.Cells .NET | decompress compressed OLE object bytes when extracting from workbook in C# | determine file extension of an OleObject based on FileFormatType Aspose.Cells | batch extract OLE objects from all worksheets using Aspose.Cells API
// Tags: extract OLE objects Aspose.Cells | deflate stream handling for OLE extraction C# | OleObject file extension mapping Aspose.Cells | save extracted OLE files with original extension .NET | iterate OleObjectCollection across worksheets Aspose.Cells

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectExtractor
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet's OleObjectCollection, retrieves each OleObject's raw ObjectData, attempts Deflate decompression when needed, determines the appropriate file extension using FileFormatType or ProgID, sanitizes the label for a safe filename, and writes the (decompressed) bytes to a specified output folder.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect arguments.");
                Console.WriteLine("Usage: OleObjectExtractor.exe <inputExcelFilePath> <outputFolderPath>");
                return;
            }

            string inputFile = args[0];
            string outputFolder = args[1];

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Ensure output directory exists
                Directory.CreateDirectory(outputFolder);

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook \"{Path.GetFileName(inputFile)}\" loaded successfully.");

                // Iterate through all worksheets
                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[wsIndex];
                    OleObjectCollection oleObjects = sheet.OleObjects;

                    if (oleObjects.Count == 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains no OLE objects.");
                        continue;
                    }

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" has {oleObjects.Count} OLE object(s).");

                    // Process each OLE object
                    for (int oleIndex = 0; oleIndex < oleObjects.Count; oleIndex++)
                    {
                        OleObject ole = oleObjects[oleIndex];
                        byte[] rawData = ole.ObjectData;

                        if (rawData == null || rawData.Length == 0)
                        {
                            Console.WriteLine($"  OLE #{oleIndex + 1}: No embedded data found, skipping.");
                            continue;
                        }

                        // Attempt to decompress if data appears compressed
                        byte[] dataToSave = rawData;
                        bool decompressed = false;

                        try
                        {
                            using (MemoryStream msIn = new MemoryStream(rawData))
                            using (DeflateStream deflate = new DeflateStream(msIn, CompressionMode.Decompress))
                            using (MemoryStream msOut = new MemoryStream())
                            {
                                deflate.CopyTo(msOut);
                                if (msOut.Length > 0)
                                {
                                    dataToSave = msOut.ToArray();
                                    decompressed = true;
                                }
                            }
                        }
                        catch
                        {
                            // Assume data is not compressed
                            decompressed = false;
                        }

                        // Determine file extension
                        string extension = GetExtensionFromOleObject(ole);
                        string label = string.IsNullOrWhiteSpace(ole.Label) ? $"Ole_{oleIndex + 1}" : ole.Label;

                        // Sanitize label for file system
                        foreach (char c in Path.GetInvalidFileNameChars())
                            label = label.Replace(c, '_');

                        string fileName = $"{sheet.Name}_Ole_{oleIndex + 1}_{label}{extension}";
                        string fullPath = Path.Combine(outputFolder, fileName);

                        try
                        {
                            File.WriteAllBytes(fullPath, dataToSave);
                            Console.WriteLine($"  OLE #{oleIndex + 1}: Saved {(decompressed ? "decompressed " : "")}data to \"{fullPath}\" ({dataToSave.Length} bytes).");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"  OLE #{oleIndex + 1}: Failed to write file. {ex.Message}");
                        }
                    }
                }

                Console.WriteLine("Extraction completed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string GetExtensionFromOleObject(OleObject ole)
        {
            // Prefer explicit FileFormatType if it is not Unknown.
            if (ole.FileFormatType != FileFormatType.Unknown)
            {
                switch (ole.FileFormatType)
                {
                    case FileFormatType.Xlsx:
                    case FileFormatType.Xlsb:
                        return ".xlsx";

                    case FileFormatType.Excel97To2003: // corresponds to older .xls files
                        return ".xls";

                    case FileFormatType.Pptx:
                    case FileFormatType.Ppt:
                        return ".pptx";

                    case FileFormatType.Docx:
                    case FileFormatType.Doc:
                        return ".docx";

                    case FileFormatType.Pdf:
                        return ".pdf";

                    // Add more mappings as needed for supported types.
                    default:
                        return ".bin";
                }
            }

            // Fallback: infer from ProgID (e.g., "Excel.Sheet.8" -> .xls)
            if (!string.IsNullOrEmpty(ole.ProgID))
            {
                string progId = ole.ProgID.ToLowerInvariant();
                if (progId.Contains("excel"))
                    return ".xls";
                if (progId.Contains("word"))
                    return ".doc";
                if (progId.Contains("powerpoint"))
                    return ".ppt";
                if (progId.Contains("pdf"))
                    return ".pdf";
            }

            // Default binary extension.
            return ".bin";
        }
    }
}
