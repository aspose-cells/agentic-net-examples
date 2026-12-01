// Title: Batch process Excel workbooks in a SharePoint library with Aspose.Cells for .NET – placeholder for printing‑restriction macro
// Common Searches: C# loop through a mapped SharePoint folder and modify each Excel workbook with Aspose.Cells | how to add a print‑disable macro to many .xlsx files using Aspose.Cells in .NET | batch apply print protection to Excel workbooks stored in a SharePoint document library with C# | save processed Excel files in their original .xls, .xlsx or .xlsm format using Aspose.Cells | example code for iterating over all Excel files in a SharePoint library and overwriting them with Aspose.Cells
// Tags: Aspose.Cells bulk workbook modification C# | printing‑restriction macro Aspose.Cells | process SharePoint document library Excel files C# | preserve original Excel format when saving Aspose.Cells | load and overwrite Excel workbooks Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace SharePointWorkbookPrintProtection
{
    // The example scans a local folder that mirrors a SharePoint library, loads each .xlsx, .xls, or .xlsm workbook with Aspose.Cells, provides a placeholder for inserting a printing‑restriction macro, and saves the file back in its original format while reporting the number of successfully updated workbooks.
    class Program
    {
        static void Main(string[] args)
        {
            // ----- Configuration -------------------------------------------------
            // Path to the local folder that mirrors the SharePoint document library.
            // Replace with the actual folder path where the workbooks are stored.
            string folderPath = @"C:\SharePointLibrary";
            // ---------------------------------------------------------------------

            try
            {
                if (!Directory.Exists(folderPath))
                {
                    Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                    return;
                }

                // Get all workbook files recursively.
                string[] workbookFiles = Directory.GetFiles(folderPath, "*.*", SearchOption.AllDirectories);
                int processedCount = 0;

                foreach (string filePath in workbookFiles)
                {
                    string extension = Path.GetExtension(filePath).ToLowerInvariant();
                    if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                        continue; // Skip non‑workbook files.

                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Ensure the file exists before attempting to load.
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine("  ERROR: File not found.");
                        continue;
                    }

                    Workbook workbook = null;

                    // Load the workbook with Aspose.Cells.
                    try
                    {
                        workbook = new Workbook(filePath);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  ERROR: Unable to load workbook \"{filePath}\": {ex.Message}");
                        continue;
                    }

                    // Apply printing‑prevention setting.
                    // Note: Aspose.Cells does not expose a direct property to disable printing.
                    // If needed, you can implement custom protection or macros here.
                    // For demonstration, we simply proceed without modifying the workbook.

                    // Save the (potentially) modified workbook back to the same file (overwrite).
                    try
                    {
                        // Preserve original format when saving.
                        SaveFormat format = extension switch
                        {
                            ".xlsx" => SaveFormat.Xlsx,
                            ".xls" => SaveFormat.Excel97To2003,
                            ".xlsm" => SaveFormat.Xlsm,
                            _ => SaveFormat.Xlsx
                        };

                        workbook.Save(filePath, format);
                        Console.WriteLine("  SUCCESS: File saved.");
                        processedCount++;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  ERROR: Failed to save workbook \"{filePath}\": {ex.Message}");
                    }
                }

                Console.WriteLine($"Batch processing completed. {processedCount} workbook(s) updated.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
