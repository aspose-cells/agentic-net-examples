// Title: Batch set manual calculation mode for all Excel workbooks in a folder with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells set workbook calculation mode to manual for multiple files in a directory | How to disable automatic formula calculation when processing a batch of Excel files using Aspose.Cells | Iterate through a folder of .xlsx files and change calculation mode to manual with Aspose.Cells in .NET | Bulk update formula settings to manual for Excel workbooks using Aspose.Cells C# | Command‑line tool to set manual calculation mode on all Excel files in a folder with Aspose.Cells
// Tags: Aspose.Cells manual calculation mode batch | C# bulk modify Excel workbook settings Aspose.Cells | set formula calculation to manual Aspose.Cells | iterate Excel files directory Aspose.Cells | disable auto calculation Aspose.Cells .NET

using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

// The C# program scans a specified folder for supported Excel files, loads each workbook with Aspose.Cells, sets its FormulaSettings.CalculationMode to Manual, saves the workbook back, and logs any errors while continuing the batch operation.
class Program
{
    static void Main(string[] args)
    {
        // Determine the folder to process
        string folderPath;
        if (args.Length > 0)
        {
            folderPath = args[0];
        }
        else
        {
            Console.Write("Enter the full path to the folder containing Excel files: ");
            folderPath = Console.ReadLine();
        }

        if (string.IsNullOrWhiteSpace(folderPath) || !Directory.Exists(folderPath))
        {
            Console.WriteLine("Error: The specified folder path is invalid or does not exist.");
            return;
        }

        // Supported Excel file extensions
        string[] supportedExtensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv", ".ods" };

        // Get all files with supported extensions in the folder (non‑recursive)
        var excelFiles = Directory.GetFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly)
                                  .Where(f => supportedExtensions.Contains(Path.GetExtension(f), StringComparer.OrdinalIgnoreCase))
                                  .ToArray();

        if (excelFiles.Length == 0)
        {
            Console.WriteLine("No Excel files were found in the specified folder.");
            return;
        }

        Console.WriteLine($"Found {excelFiles.Length} file(s). Beginning batch processing...");

        foreach (var filePath in excelFiles)
        {
            try
            {
                Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                // Load the workbook from the file
                Workbook workbook = new Workbook(filePath);

                // Set calculation mode to Manual
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                // Overwrite the original file with the updated settings
                workbook.Save(filePath);

                Console.WriteLine("Successfully saved with Manual calculation mode.");
            }
            catch (Exception ex)
            {
                // Log the error but continue processing other files
                Console.WriteLine($"Error processing '{Path.GetFileName(filePath)}': {ex.Message}");
            }
        }

        Console.WriteLine("Batch processing completed.");
    }
}
