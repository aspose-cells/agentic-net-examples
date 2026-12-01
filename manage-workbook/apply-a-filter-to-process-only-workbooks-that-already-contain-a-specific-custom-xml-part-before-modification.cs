// Title: C# code to filter Excel workbooks by a specific Custom XML Part ID and add a worksheet using Aspose.Cells
// Common Searches: Aspose.Cells C# filter workbooks that contain a given custom XML part ID | process only .xlsx files with a particular custom XML part using Aspose.Cells | skip Excel files without a specific custom XML part in C# | add a new worksheet and comment after validating custom XML part with Aspose.Cells | batch modify Excel workbooks based on custom XML part presence in .NET
// Tags: filter workbooks by custom XML part ID Aspose.Cells | add worksheet after custom XML validation C# | batch process Excel files with Aspose.Cells custom XML filter | check custom XML part existence .xlsx Aspose.Cells | insert comment in first cell after XML part check C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Markup;

namespace AsposeCellsCustomXmlFilter
{
    // The example scans a directory for .xlsx files, loads each workbook with Aspose.Cells, and checks its CustomXmlParts collection for a predefined part ID. Workbooks lacking the target part are skipped. For matching files, a new worksheet named "ProcessedInfo" with a timestamp is added, a comment is inserted into the first cell of the first sheet, and the modified workbook is saved to an output folder while preserving the original filename.
    class Program
    {
        // Adjust these constants as needed for your environment
        private const string InputFolder = @"C:\InputWorkbooks";      // Folder containing source .xlsx files
        private const string OutputFolder = @"C:\ProcessedWorkbooks"; // Folder where modified files will be saved
        private const string TargetCustomXmlPartId = "12345678-90AB-CDEF-1234-567890ABCDEF"; // The ID of the custom XML part to filter on

        static void Main(string[] args)
        {
            try
            {
                // Ensure input and output directories exist
                if (!Directory.Exists(InputFolder))
                {
                    Console.WriteLine($"Input folder does not exist: \"{InputFolder}\"");
                    return;
                }

                Directory.CreateDirectory(OutputFolder);

                // Get all Excel files in the input folder (non‑recursive)
                string[] workbookFiles = Directory.GetFiles(InputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
                if (workbookFiles.Length == 0)
                {
                    Console.WriteLine($"No .xlsx files found in \"{InputFolder}\".");
                    return;
                }

                foreach (string filePath in workbookFiles)
                {
                    // Guard against missing files (unlikely after GetFiles, but safe)
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found: \"{filePath}\" – skipping.");
                        continue;
                    }

                    try
                    {
                        Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                        // Load the workbook
                        Workbook wb = new Workbook(filePath);

                        // Check if the workbook contains the target custom XML part
                        bool hasTargetPart = false;
                        foreach (CustomXmlPart part in wb.CustomXmlParts)
                        {
                            if (string.Equals(part.ID, TargetCustomXmlPartId, StringComparison.OrdinalIgnoreCase))
                            {
                                hasTargetPart = true;
                                break;
                            }
                        }

                        if (!hasTargetPart)
                        {
                            Console.WriteLine("  Skipped – does not contain the required custom XML part.");
                            continue; // Skip modification for this workbook
                        }

                        // At this point the workbook meets the filter criteria.
                        // Example modification: add a new worksheet with a note about the processing.
                        int newSheetIndex = wb.Worksheets.Add();
                        Worksheet newSheet = wb.Worksheets[newSheetIndex];
                        newSheet.Name = "ProcessedInfo";

                        // Write a simple message and the current timestamp
                        newSheet.Cells["A1"].PutValue("Workbook processed on:");
                        newSheet.Cells["B1"].PutValue(DateTime.Now.ToString("u"));

                        // Add a comment to the first cell of the first worksheet
                        Worksheet firstSheet = wb.Worksheets[0];
                        Cell firstCell = firstSheet.Cells[0, 0];
                        // Ensure a comment collection exists and add a comment
                        int commentIndex = firstSheet.Comments.Add(firstCell.Name);
                        Comment comment = firstSheet.Comments[commentIndex];
                        comment.Note = "Processed because it contains the required custom XML part.";

                        // Save the modified workbook to the output folder, preserving the original file name.
                        string outputPath = Path.Combine(OutputFolder, Path.GetFileName(filePath));
                        wb.Save(outputPath, SaveFormat.Xlsx);

                        Console.WriteLine($"  Modified workbook saved to \"{outputPath}\".");
                    }
                    catch (Exception ex)
                    {
                        // Report processing errors for the current file
                        Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    }
                }

                Console.WriteLine("Processing complete.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors that occur outside per‑file processing
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }
    }
}
