using System;
using System.IO;
using Aspose.Cells;

namespace HideEmptyWorksheets
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder containing the workbooks.
            // If a folder path is supplied as the first argument, use it; otherwise use the current directory.
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Get all Excel files in the folder (including .xls, .xlsx, .xlsm).
            string[] excelFiles = Directory.GetFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly);
            if (excelFiles.Length == 0)
            {
                Console.WriteLine($"No Excel files found in \"{folderPath}\".");
                return;
            }

            foreach (string filePath in excelFiles)
            {
                // Filter by known Excel extensions.
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                {
                    continue;
                }

                Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");

                try
                {
                    // Load the workbook.
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        bool anyChanges = false;

                        // Iterate over all worksheets.
                        for (int i = 0; i < workbook.Worksheets.Count; i++)
                        {
                            Worksheet sheet = workbook.Worksheets[i];

                            // Determine if the worksheet contains any data.
                            // MaxDataRow returns -1 when there is no data.
                            bool hasData = sheet.Cells.MaxDataRow >= 0 && sheet.Cells.MaxDataColumn >= 0;

                            if (!hasData && sheet.IsVisible)
                            {
                                // Hide the empty worksheet.
                                sheet.IsVisible = false;
                                anyChanges = true;
                                Console.WriteLine($"  - Hiding empty worksheet: \"{sheet.Name}\"");
                            }
                        }

                        // Save the workbook only if we made changes.
                        if (anyChanges)
                        {
                            // Overwrite the original file.
                            workbook.Save(filePath, SaveFormat.Xlsx);
                            Console.WriteLine("  -> Workbook saved with hidden empty worksheets.");
                        }
                        else
                        {
                            Console.WriteLine("  -> No empty worksheets found; workbook unchanged.");
                        }
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}