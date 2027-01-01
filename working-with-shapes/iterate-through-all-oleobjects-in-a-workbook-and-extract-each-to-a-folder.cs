using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the source Excel workbook (e.g., "C:\Temp\sample.xlsx")
        ///   2. Path to the destination folder where extracted OLE objects will be saved
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: OleObjectExtractor <workbookPath> <outputFolder>");
                    return;
                }

                string workbookPath = args[0];
                string outputFolder = args[1];

                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                    return;
                }

                if (!Directory.Exists(outputFolder))
                {
                    try
                    {
                        Directory.CreateDirectory(outputFolder);
                        Console.WriteLine($"Created output folder: {outputFolder}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error: Unable to create output folder '{outputFolder}'. {ex.Message}");
                        return;
                    }
                }

                // Load the workbook
                Workbook workbook;
                try
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading workbook: {ex.Message}");
                    return;
                }

                int extractedCount = 0;

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    OleObjectCollection oleObjects = sheet.OleObjects;
                    if (oleObjects == null || oleObjects.Count == 0)
                        continue;

                    // Iterate through each OleObject in the worksheet
                    for (int i = 0; i < oleObjects.Count; i++)
                    {
                        OleObject ole = oleObjects[i];
                        if (ole == null)
                            continue;

                        // Determine a base file name for the extracted object
                        string baseName = !string.IsNullOrEmpty(ole.Name) ? ole.Name :
                                          (!string.IsNullOrEmpty(ole.Label) ? ole.Label :
                                          $"OleObject_{sheet.Index}_{i}");

                        // Clean the base name from invalid file characters
                        foreach (char c in Path.GetInvalidFileNameChars())
                            baseName = baseName.Replace(c, '_');

                        // Determine file extension
                        string extension = GetExtensionFromOleObject(ole);
                        string targetFilePath = Path.Combine(outputFolder, $"{baseName}{extension}");

                        bool extracted = false;

                        // Try to extract embedded data first
                        if (ole.ObjectData != null && ole.ObjectData.Length > 0)
                        {
                            try
                            {
                                File.WriteAllBytes(targetFilePath, ole.ObjectData);
                                extracted = true;
                                Console.WriteLine($"Extracted embedded OLE object to: {targetFilePath}");
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Failed to write embedded data for '{baseName}'. {ex.Message}");
                            }
                        }

                        // If no embedded data, attempt to copy the source file (linked object)
                        if (!extracted && !string.IsNullOrEmpty(ole.ObjectSourceFullName))
                        {
                            string sourcePath = ole.ObjectSourceFullName;
                            if (File.Exists(sourcePath))
                            {
                                try
                                {
                                    File.Copy(sourcePath, targetFilePath, overwrite: true);
                                    extracted = true;
                                    Console.WriteLine($"Copied linked OLE source to: {targetFilePath}");
                                }
                                catch (Exception ex)
                                {
                                    Console.WriteLine($"Failed to copy linked source for '{baseName}'. {ex.Message}");
                                }
                            }
                            else
                            {
                                Console.WriteLine($"Linked source file not found: {sourcePath}");
                            }
                        }

                        if (!extracted)
                        {
                            Console.WriteLine($"Unable to extract OLE object '{baseName}'. No data available.");
                        }
                        else
                        {
                            extractedCount++;
                        }
                    }
                }

                Console.WriteLine($"Extraction complete. Total objects extracted: {extractedCount}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Determines a suitable file extension based on the OleObject's properties.
        /// Falls back to generic binary extension if type cannot be resolved.
        /// </summary>
        private static string GetExtensionFromOleObject(OleObject ole)
        {
            // Prefer the explicit file format type if set
            if (ole.FileFormatType != FileFormatType.Unknown)
            {
                switch (ole.FileFormatType)
                {
                    case FileFormatType.Excel97To2003:
                        return ".xls";
                    case FileFormatType.Xlsx:
                        return ".xlsx";
                    case FileFormatType.Doc:
                        return ".doc";
                    case FileFormatType.Docx:
                        return ".docx";
                    case FileFormatType.Pdf:
                        return ".pdf";
                    case FileFormatType.Ppt:
                        return ".ppt";
                    case FileFormatType.Pptx:
                        return ".pptx";
                    default:
                        return ".bin";
                }
            }

            // Fallback: infer from ProgID (e.g., "Excel.Sheet.12" -> .xlsx)
            if (!string.IsNullOrEmpty(ole.ProgID))
            {
                string progId = ole.ProgID.ToLowerInvariant();
                if (progId.Contains("excel"))
                {
                    if (progId.Contains("12") || progId.Contains("xlsx"))
                        return ".xlsx";
                    return ".xls";
                }
                if (progId.Contains("word"))
                {
                    if (progId.Contains("12") || progId.Contains("docx"))
                        return ".docx";
                    return ".doc";
                }
                if (progId.Contains("powerpoint"))
                {
                    if (progId.Contains("12") || progId.Contains("pptx"))
                        return ".pptx";
                    return ".ppt";
                }
                if (progId.Contains("pdf"))
                    return ".pdf";
                if (progId.Contains("image"))
                    return ".img";
            }

            // Default binary file
            return ".bin";
        }
    }
}