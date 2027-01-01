// Title: C# code to retrieve embedded OLE objects from an Excel workbook, rename each file with its worksheet name, and save them to a folder using Aspose.Cells
// Common Searches: how can I pull embedded OLE objects from an Excel file with Aspose.Cells in C# | C# example to save each OLE object to a directory and include the sheet name in the filename | mapping OleObject FileFormatType to the correct file extension when extracting with Aspose.Cells | best practice for sanitizing worksheet and object names for file output in Aspose.Cells OLE extraction | Aspose.Cells extract OLE objects and handle objects with no data gracefully
// Tags: retrieve embedded OLE objects Aspose.Cells | rename extracted files using worksheet name C# | determine file extension from OleObject FileFormatType | sanitize names for file system Aspose.Cells | write OLE object byte array to disk C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectExtractor
{
    // The sample loads an Excel workbook with Aspose.Cells, iterates through each worksheet, and extracts every embedded OLE object. For each object it obtains the raw byte array, creates a safe filename by combining a sanitized worksheet name and OLE object name, maps the object's FileFormatType to an appropriate file extension, and writes the bytes to the specified output folder, creating the folder if it does not exist.
    class Program
    {
        private static string GetExtension(FileFormatType format)
        {
            // Map common OLE file format types to file extensions.
            // Unsupported or unknown formats fall back to ".bin".
            switch (format)
            {
                case FileFormatType.Xlsx:
                case FileFormatType.Xlsb:
                case FileFormatType.Excel97To2003:
                    return ".xlsx";
                case FileFormatType.Doc:
                case FileFormatType.Docx:
                    return ".docx";
                case FileFormatType.Ppt:
                case FileFormatType.Pptx:
                    return ".pptx";
                case FileFormatType.Pdf:
                    return ".pdf";
                case FileFormatType.Jpg:
                    return ".jpg";
                case FileFormatType.Png:
                    return ".png";
                case FileFormatType.Gif:
                    return ".gif";
                case FileFormatType.Bmp:
                    return ".bmp";
                case FileFormatType.Rtf:
                    return ".rtf";
                case FileFormatType.Html:
                    return ".html";
                default:
                    return ".bin";
            }
        }

        /// <param name="workbookPath">Full path to the source Excel file.</param>
        /// <param name="outputFolder">Folder where extracted files will be written.</param>
        private static void ExtractOleObjects(string workbookPath, string outputFolder)
        {
            if (!File.Exists(workbookPath))
                throw new FileNotFoundException($"Input workbook not found: {workbookPath}");

            // Ensure the output directory exists.
            Directory.CreateDirectory(outputFolder);

            Workbook workbook;
            try
            {
                // Load the workbook.
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Iterate through each worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                OleObjectCollection oleObjects = sheet.OleObjects;
                if (oleObjects == null || oleObjects.Count == 0)
                {
                    Console.WriteLine($"No OLE objects found in worksheet \"{sheet.Name}\".");
                    continue;
                }

                Console.WriteLine($"Found {oleObjects.Count} OLE object(s) in worksheet \"{sheet.Name}\".");

                for (int i = 0; i < oleObjects.Count; i++)
                {
                    OleObject ole = oleObjects[i];
                    byte[] data = ole.ObjectData;

                    if (data == null || data.Length == 0)
                    {
                        Console.WriteLine($"  OLE object at index {i} has no data; skipping.");
                        continue;
                    }

                    try
                    {
                        // Determine a safe file name.
                        string baseName = !string.IsNullOrWhiteSpace(ole.Name) ? ole.Name : $"Ole_{i + 1}";
                        string safeWorksheetName = MakeFileSystemSafe(sheet.Name);
                        string safeBaseName = MakeFileSystemSafe(baseName);
                        string extension = GetExtension(ole.FileFormatType);

                        string fileName = $"{safeWorksheetName}_{safeBaseName}{extension}";
                        string fullPath = Path.Combine(outputFolder, fileName);

                        // Write the extracted OLE data to disk.
                        File.WriteAllBytes(fullPath, data);
                        Console.WriteLine($"  Extracted OLE object \"{ole.Name}\" to \"{fullPath}\".");
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"  Failed to extract OLE object at index {i}: {ex.Message}");
                    }
                }
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file system paths with an underscore.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }

        static void Main(string[] args)
        {
            try
            {
                // Expected arguments:
                //   args[0] - path to the input Excel workbook
                //   args[1] - path to the output directory
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: OleObjectExtractor <inputWorkbookPath> <outputDirectory>");
                    return;
                }

                string inputPath = args[0];
                string outputDir = args[1];

                Console.WriteLine($"Starting OLE extraction from \"{inputPath}\" to \"{outputDir}\".");
                ExtractOleObjects(inputPath, outputDir);
                Console.WriteLine("Extraction completed.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors.
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
