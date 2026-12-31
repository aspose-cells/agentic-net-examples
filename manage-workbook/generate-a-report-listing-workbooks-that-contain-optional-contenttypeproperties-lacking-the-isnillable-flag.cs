using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace ContentTypePropertyReport
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Scans a directory for Excel workbooks and reports those that contain
        /// at least one optional ContentTypeProperty whose IsNillable flag is false
        /// (i.e., the property is not marked as nillable).
        /// </summary>
        /// <param name="args">
        /// Optional command‑line argument: the path to the folder that should be scanned.
        /// If omitted, the current directory is used.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the folder to scan
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.Error.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".ods" };

            // Collect workbooks that meet the criteria
            List<string> workbooksWithNonNillableProperties = new List<string>();

            Console.WriteLine($"Scanning folder: {folderPath}");
            Console.WriteLine();

            foreach (string filePath in Directory.EnumerateFiles(folderPath, "*.*", SearchOption.AllDirectories))
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // Skip non‑Excel files

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Examine ContentTypeProperties collection
                    bool hasNonNillable = false;
                    foreach (ContentTypeProperty prop in workbook.ContentTypeProperties)
                    {
                        // If IsNillable is false (or not set), treat it as lacking the flag
                        if (!prop.IsNillable)
                        {
                            hasNonNillable = true;
                            break;
                        }
                    }

                    if (hasNonNillable)
                    {
                        workbooksWithNonNillableProperties.Add(filePath);
                        Console.WriteLine($"[FOUND] {filePath}");
                    }
                }
                catch (Exception ex)
                {
                    // Log the error but continue processing other files
                    Console.Error.WriteLine($"Failed to process \"{filePath}\": {ex.Message}");
                }
            }

            // Output final report
            Console.WriteLine();
            Console.WriteLine("=== Report ===");
            if (workbooksWithNonNillableProperties.Count == 0)
            {
                Console.WriteLine("No workbooks with non‑nillable optional ContentTypeProperties were found.");
            }
            else
            {
                Console.WriteLine("Workbooks containing optional ContentTypeProperties lacking the IsNillable flag:");
                foreach (string wb in workbooksWithNonNillableProperties)
                {
                    Console.WriteLine($"- {wb}");
                }

                // Optional: write CSV report
                string csvPath = Path.Combine(folderPath, "ContentTypePropertyReport.csv");
                try
                {
                    using (StreamWriter sw = new StreamWriter(csvPath, false))
                    {
                        sw.WriteLine("WorkbookPath");
                        foreach (string wb in workbooksWithNonNillableProperties)
                        {
                            sw.WriteLine($"\"{wb}\"");
                        }
                    }
                    Console.WriteLine();
                    Console.WriteLine($"CSV report written to: {csvPath}");
                }
                catch (Exception csvEx)
                {
                    Console.Error.WriteLine($"Failed to write CSV report: {csvEx.Message}");
                }
            }
        }
    }
}