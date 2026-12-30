using System;
using System.IO;
using System.Diagnostics;
using System.Collections.Generic;
using Aspose.Cells;

namespace EmptyWorksheetPerformance
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: path to the folder that contains the workbooks to be processed.
        /// If omitted, the program uses a folder named "Workbooks" located next to the executable.
        /// </param>
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Resolve the folder that contains the workbook files.
            // ------------------------------------------------------------
            string baseFolder = AppDomain.CurrentDomain.BaseDirectory;
            string workbooksFolder = args.Length > 0 ? args[0] : Path.Combine(baseFolder, "Workbooks");

            if (!Directory.Exists(workbooksFolder))
            {
                Console.WriteLine($"Error: The folder \"{workbooksFolder}\" does not exist.");
                return;
            }

            // ------------------------------------------------------------
            // 2. Optionally apply a license if a license file is present.
            // ------------------------------------------------------------
            ApplyLicenseIfExists(baseFolder);

            // ------------------------------------------------------------
            // 3. Gather workbook files (common Excel extensions).
            // ------------------------------------------------------------
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm" };
            List<string> workbookFiles = new List<string>();
            foreach (string ext in extensions)
            {
                workbookFiles.AddRange(Directory.GetFiles(workbooksFolder, "*" + ext, SearchOption.TopDirectoryOnly));
            }

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine($"No workbook files found in \"{workbooksFolder}\".");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Count} workbook(s) in \"{workbooksFolder}\".");
            Console.WriteLine();

            // ------------------------------------------------------------
            // 4. Process each workbook and measure the time required to
            //    detect empty worksheets.
            // ------------------------------------------------------------
            long totalElapsedMs = 0;
            int totalEmptyWorksheets = 0;
            int totalWorksheets = 0;

            foreach (string filePath in workbookFiles)
            {
                Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\" ...");

                Stopwatch sw = Stopwatch.StartNew();

                try
                {
                    // Load the workbook. For large files you may enable memory optimization.
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);
                    Workbook workbook = new Workbook(filePath, loadOptions);

                    int emptyCount = 0;
                    int sheetCount = workbook.Worksheets.Count;

                    for (int i = 0; i < sheetCount; i++)
                    {
                        Worksheet ws = workbook.Worksheets[i];
                        // A worksheet is considered empty when both MaxDataRow and MaxDataColumn are -1.
                        // Accessing these properties forces a scan, so we call them only once per sheet.
                        int maxRow = ws.Cells.MaxDataRow;
                        int maxCol = ws.Cells.MaxDataColumn;

                        if (maxRow == -1 && maxCol == -1)
                        {
                            emptyCount++;
                        }
                    }

                    sw.Stop();

                    Console.WriteLine($"  Worksheets: {sheetCount}, Empty: {emptyCount}");
                    Console.WriteLine($"  Time taken: {sw.ElapsedMilliseconds} ms");
                    Console.WriteLine();

                    totalElapsedMs += sw.ElapsedMilliseconds;
                    totalEmptyWorksheets += emptyCount;
                    totalWorksheets += sheetCount;
                }
                catch (Exception ex)
                {
                    sw.Stop();
                    Console.WriteLine($"  Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    Console.WriteLine($"  Elapsed before failure: {sw.ElapsedMilliseconds} ms");
                    Console.WriteLine();
                }
            }

            // ------------------------------------------------------------
            // 5. Summary
            // ------------------------------------------------------------
            Console.WriteLine("=== Performance Summary ===");
            Console.WriteLine($"Total workbooks processed : {workbookFiles.Count}");
            Console.WriteLine($"Total worksheets examined : {totalWorksheets}");
            Console.WriteLine($"Total empty worksheets    : {totalEmptyWorksheets}");
            Console.WriteLine($"Aggregate time taken      : {totalElapsedMs} ms");
            Console.WriteLine($"Average time per workbook : {(workbookFiles.Count > 0 ? totalElapsedMs / (double)workbookFiles.Count : 0):F2} ms");
            Console.WriteLine("=== End of Report ===");
        }

        /// <summary>
        /// Attempts to set an Aspose.Cells license if a license file named "Aspose.Cells.lic"
        /// exists in the same folder as the executable. If the file is missing or invalid,
        /// the method silently continues, allowing the library to operate in evaluation mode.
        /// </summary>
        /// <param name="baseFolder">Folder where the executable resides.</param>
        private static void ApplyLicenseIfExists(string baseFolder)
        {
            string licensePath = Path.Combine(baseFolder, "Aspose.Cells.lic");
            if (File.Exists(licensePath))
            {
                try
                {
                    License license = new License();
                    license.SetLicense(licensePath);
                    Console.WriteLine("Aspose.Cells license applied successfully.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Failed to apply Aspose.Cells license. Reason: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("No Aspose.Cells license file found. Running in evaluation mode.");
            }

            Console.WriteLine();
        }
    }
}