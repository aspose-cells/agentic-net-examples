// Title: Adding robust exception handling for extracting corrupted or unsupported OLE objects using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells how to catch errors when extracting OLE objects from Excel | example of handling corrupted OLE objects during extraction with Aspose.Cells | extract embedded OLE data from workbook with exception handling in .NET | map FileFormatType to file extension when saving OLE objects using Aspose.Cells | safe filename generation for OLE object labels in C# Aspose.Cells extraction
// Tags: Aspose.Cells OLE object extraction error handling | C# extract embedded OLE objects from Excel workbook | FileFormatType to file extension mapping Aspose.Cells | sanitize OLE object label for filesystem Aspose.Cells | handle corrupted or unsupported OLE formats in .NET | logging extraction failures of embedded OLE data

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectExtractionDemo
{
    // The sample loads an Excel workbook with Aspose.Cells, creates an "ExtractedOleObjects" folder, and iterates each worksheet to pull out embedded OLE objects. For every object it builds a filesystem‑safe file name, determines an appropriate file extension from the object's FileFormatType, and writes the binary data to disk. Extraction is wrapped in a try‑catch block that logs specific errors for corrupted or unsupported OLE objects, while empty‑data warnings are also reported. An outer try‑catch handles workbook‑loading failures, and helper methods provide format‑to‑extension mapping and filename sanitization.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: OleObjectExtractionDemo <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded: {Path.GetFileName(workbookPath)}");

                // Create an output directory next to the workbook
                string outputDir = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "ExtractedOleObjects");
                Directory.CreateDirectory(outputDir);
                Console.WriteLine($"Extraction output folder: {outputDir}");

                // Iterate through each worksheet
                for (int wsIndex = 0; wsIndex < workbook.Worksheets.Count; wsIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[wsIndex];
                    string sheetName = sheet.Name;
                    OleObjectCollection oleObjects = sheet.OleObjects;

                    Console.WriteLine($"Worksheet \"{sheetName}\" contains {oleObjects.Count} OLE object(s).");

                    // Process each OLE object in the worksheet
                    for (int oleIndex = 0; oleIndex < oleObjects.Count; oleIndex++)
                    {
                        OleObject ole = oleObjects[oleIndex];
                        string label = ole.Label ?? $"Ole_{oleIndex}";
                        string safeLabel = MakeFileSystemSafe(label);
                        string fileExtension = GetExtensionFromFormat(ole.FileFormatType);
                        string outputFilePath = Path.Combine(outputDir, $"{sheetName}_{safeLabel}{fileExtension}");

                        try
                        {
                            // Retrieve the embedded data
                            byte[] data = ole.ObjectData;

                            if (data == null || data.Length == 0)
                            {
                                Console.WriteLine($"[Warning] OLE object \"{label}\" on sheet \"{sheetName}\" returned empty data.");
                                continue;
                            }

                            // Save the extracted data to a file
                            File.WriteAllBytes(outputFilePath, data);
                            Console.WriteLine($"[Success] Extracted \"{label}\" to \"{outputFilePath}\" ({data.Length} bytes).");
                        }
                        catch (Exception ex)
                        {
                            // Handle extraction errors (corrupted or unsupported formats)
                            Console.WriteLine($"[Error] Failed to extract OLE object \"{label}\" on sheet \"{sheetName}\": {ex.Message}");
                        }
                    }
                }

                Console.WriteLine("OLE object extraction completed.");
            }
            catch (Exception ex)
            {
                // Handle unexpected errors (e.g., workbook loading issues)
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        private static string GetExtensionFromFormat(FileFormatType format)
        {
            // Map a few common formats; extend as needed.
            switch (format)
            {
                case FileFormatType.Xlsx:
                case FileFormatType.Xlsb:
                case FileFormatType.Excel97To2003:
                    return ".xlsx";
                case FileFormatType.Pptx:
                case FileFormatType.Ppt:
                    return ".pptx";
                case FileFormatType.Docx:
                case FileFormatType.Doc:
                    return ".docx";
                case FileFormatType.Pdf:
                    return ".pdf";
                case FileFormatType.Png:
                    return ".png";
                case FileFormatType.Gif:
                    return ".gif";
                default:
                    // Fallback for unknown or unsupported formats
                    return ".bin";
            }
        }

        /// <summary>
        /// Sanitizes a string to be safe for use as a file name.
        /// Removes or replaces characters that are invalid in Windows file systems.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
