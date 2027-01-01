// Title: C# example: Load a folder of Excel files, set each workbook to manual calculation mode, and keep them in a List<Workbook> using Aspose.Cells
// Common Searches: how to load all Excel files from a directory and set manual calculation mode with Aspose.Cells in C# | batch processing Excel workbooks with manual formula calculation using Aspose.Cells .NET | store multiple Aspose.Cells Workbook objects in a List after loading them | disable iterative calculation when loading workbooks with Aspose.Cells | save processed workbooks to a different folder after manual calculation in C#
// Tags: load multiple workbooks Aspose.Cells C# | set manual calculation mode Aspose.Cells | batch Excel file processing Aspose.Cells | store Workbook instances in List | save processed workbooks to output folder

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsManualCalculation
{
    // The sample scans a specified directory for supported Excel files (.xlsx, .xls, .xlsm, .csv), loads each file into an Aspose.Cells Workbook, switches the workbook's formula calculation mode to Manual, disables iterative calculation, adds the workbook to a List<Workbook>, optionally triggers manual formula calculation, and finally saves each processed workbook to an output folder with sequential filenames.
    class Program
    {
        static void Main(string[] args)
        {
            // Folder that contains the source workbooks.
            // Adjust this path as needed for your environment.
            string sourceFolder = "Workbooks";

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Source folder \"{sourceFolder}\" does not exist.");
                return;
            }

            // Collect all supported Excel files in the folder.
            string[] supportedFiles = Directory.GetFiles(sourceFolder, "*.*", SearchOption.TopDirectoryOnly);
            List<Workbook> loadedWorkbooks = new List<Workbook>();

            foreach (string filePath in supportedFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();

                // Aspose.Cells supports .xlsx, .xls, .xlsm, .csv, etc.
                if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm" && extension != ".csv")
                {
                    Console.WriteLine($"Skipping unsupported file: {Path.GetFileName(filePath)}");
                    continue;
                }

                try
                {
                    // Load the workbook from file.
                    Workbook wb = new Workbook(filePath);

                    // Set calculation mode to Manual.
                    wb.Settings.FormulaSettings.CalculationMode = CalcModeType.Manual;

                    // (Optional) Ensure iterative calculation is disabled.
                    wb.Settings.FormulaSettings.EnableIterativeCalculation = false;

                    // Store the workbook in the list.
                    loadedWorkbooks.Add(wb);

                    Console.WriteLine($"Loaded \"{Path.GetFileName(filePath)}\" and set to Manual calculation.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error loading \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine($"Total workbooks loaded: {loadedWorkbooks.Count}");

            // Example: manually calculate formulas for each workbook when needed.
            foreach (Workbook wb in loadedWorkbooks)
            {
                try
                {
                    wb.CalculateFormula();
                    Console.WriteLine("Manually calculated formulas for a workbook.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error during manual calculation: {ex.Message}");
                }
            }

            // Save the processed workbooks to an output directory.
            string outputFolder = "ProcessedWorkbooks";
            Directory.CreateDirectory(outputFolder);

            for (int i = 0; i < loadedWorkbooks.Count; i++)
            {
                string outputPath = Path.Combine(outputFolder, $"Workbook_{i + 1}.xlsx");
                try
                {
                    loadedWorkbooks[i].Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Saved processed workbook to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook #{i + 1}: {ex.Message}");
                }
            }
        }
    }
}
