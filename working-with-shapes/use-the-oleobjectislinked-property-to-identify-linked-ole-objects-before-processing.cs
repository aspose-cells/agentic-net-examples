// Title: Identify linked OLE objects and export embedded OLE data from Excel workbooks using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to detect linked OLE objects in an Excel workbook | Aspose.Cells export embedded OLE object data to a file using C# | list all OLE objects on each worksheet with Aspose.Cells | retrieve external file path of a linked OLE object in Excel via Aspose.Cells | determine file extension from OLE ProgID when extracting data with Aspose.Cells C#
// Tags: detect linked OLE objects Aspose.Cells | export embedded OLE binary Aspose.Cells | list OLE objects worksheet Aspose.Cells | extract OLE object data C# | get OLE object source path Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectLinkChecker
{
    // The sample loads an Excel workbook with Aspose.Cells, iterates through each worksheet, and examines every OleObject. It uses OleObject.IsLink to flag linked OLE objects and prints their external file paths, while embedded objects have their binary data extracted and saved to appropriately‑named files based on the object's ProgID.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: OleObjectLinkChecker <workbookPath>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");

                // Create an output folder for extracted OLE data
                string outputFolder = Path.Combine(Path.GetDirectoryName(workbookPath) ?? "", "OleObjectExports");
                Directory.CreateDirectory(outputFolder);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"\nWorksheet: {sheet.Name}");

                    OleObjectCollection oleObjects = sheet.OleObjects;
                    if (oleObjects.Count == 0)
                    {
                        Console.WriteLine("  No OLE objects found.");
                        continue;
                    }

                    for (int i = 0; i < oleObjects.Count; i++)
                    {
                        OleObject ole = oleObjects[i];
                        Console.WriteLine($"  OLE Object #{i + 1}");
                        Console.WriteLine($"    Label          : {ole.Label}");
                        Console.WriteLine($"    IsLink         : {ole.IsLink}");
                        Console.WriteLine($"    UpperLeftCell  : ({ole.UpperLeftRow}, {ole.UpperLeftColumn})");
                        Console.WriteLine($"    Size (px)      : {ole.Width} x {ole.Height}");

                        if (ole.IsLink)
                        {
                            // Linked OLE objects reference an external file.
                            // The path is stored in ObjectSourceFullName.
                            Console.WriteLine($"    Linked file    : {ole.ObjectSourceFullName}");
                        }
                        else
                        {
                            // Embedded OLE objects contain binary data.
                            // Export the data to a file for inspection.
                            byte[] data = ole.ObjectData;
                            if (data == null || data.Length == 0)
                            {
                                Console.WriteLine("    Warning: Embedded object has no data.");
                                continue;
                            }

                            // Determine a file extension based on the ProgID if possible.
                            string extension = GetExtensionFromProgID(ole.ProgID);
                            string fileName = $"{Path.GetFileNameWithoutExtension(workbookPath)}_{sheet.Name}_Ole_{i + 1}{extension}";
                            string outPath = Path.Combine(outputFolder, fileName);

                            File.WriteAllBytes(outPath, data);
                            Console.WriteLine($"    Exported data  : {outPath}");
                        }
                    }
                }

                Console.WriteLine($"\nProcessing completed. Exported files are located in: {outputFolder}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Attempts to map a ProgID (e.g., "Excel.Sheet.8") to a common file extension.
        /// This is a best‑effort heuristic; unknown ProgIDs return ".bin".
        /// </summary>
        /// <param name="progId">The ProgID of the OLE object.</param>
        /// <returns>A file extension beginning with a dot.</returns>
        private static string GetExtensionFromProgID(string progId)
        {
            if (string.IsNullOrEmpty(progId))
                return ".bin";

            progId = progId.ToLowerInvariant();

            if (progId.Contains("excel"))
                return ".xlsx";
            if (progId.Contains("word"))
                return ".docx";
            if (progId.Contains("powerpoint"))
                return ".pptx";
            if (progId.Contains("pdf"))
                return ".pdf";
            if (progId.Contains("image"))
                return ".png";

            // Default fallback
            return ".bin";
        }
    }
}
