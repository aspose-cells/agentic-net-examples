using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetBackupDemo
{
    class Program
    {
        /// <summary>
        /// Copies all worksheets whose names start with a specified prefix from a source workbook
        /// into a new workbook and saves it as a backup file.
        /// </summary>
        /// <param name="args">
        /// Expected arguments:
        ///   args[0] - Path to the source Excel file (e.g., "source.xlsx").
        ///   args[1] - Prefix to filter worksheet names (e.g., "Report_").
        ///   args[2] - Path for the backup workbook to be created (e.g., "backup.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: WorksheetBackupDemo <sourceFilePath> <worksheetNamePrefix> <backupFilePath>");
                return;
            }

            string sourceFilePath = args[0];
            string worksheetPrefix = args[1];
            string backupFilePath = args[2];

            // Verify source file exists
            if (!File.Exists(sourceFilePath))
            {
                Console.WriteLine($"Error: Source file not found at '{sourceFilePath}'.");
                return;
            }

            try
            {
                // Load the source workbook
                using (Workbook sourceWorkbook = new Workbook(sourceFilePath))
                {
                    // Create an empty workbook for the backup
                    using (Workbook backupWorkbook = new Workbook())
                    {
                        // Remove the default worksheet that is created by the constructor
                        backupWorkbook.Worksheets.Clear();

                        // Iterate through all worksheets in the source workbook
                        for (int i = 0; i < sourceWorkbook.Worksheets.Count; i++)
                        {
                            Worksheet sourceSheet = sourceWorkbook.Worksheets[i];

                            // Check if the worksheet name starts with the specified prefix (case‑insensitive)
                            if (sourceSheet.Name.StartsWith(worksheetPrefix, StringComparison.OrdinalIgnoreCase))
                            {
                                // Add a new blank worksheet to the backup workbook
                                int newSheetIndex = backupWorkbook.Worksheets.Add();
                                Worksheet backupSheet = backupWorkbook.Worksheets[newSheetIndex];

                                // Preserve the original worksheet name
                                backupSheet.Name = sourceSheet.Name;

                                // Copy the entire content of the source worksheet into the new one
                                // Worksheet.Copy(Worksheet source) copies cells, formatting, charts, etc.
                                backupSheet.Copy(sourceSheet);

                                Console.WriteLine($"Copied worksheet '{sourceSheet.Name}' to backup workbook.");
                            }
                        }

                        // If no worksheets matched the prefix, inform the user
                        if (backupWorkbook.Worksheets.Count == 0)
                        {
                            Console.WriteLine($"No worksheets starting with prefix '{worksheetPrefix}' were found.");
                        }
                        else
                        {
                            // Save the backup workbook
                            backupWorkbook.Save(backupFilePath, SaveFormat.Xlsx);
                            Console.WriteLine($"Backup workbook saved successfully to '{backupFilePath}'.");
                        }
                    } // backupWorkbook disposed here
                } // sourceWorkbook disposed here
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during the backup process: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}