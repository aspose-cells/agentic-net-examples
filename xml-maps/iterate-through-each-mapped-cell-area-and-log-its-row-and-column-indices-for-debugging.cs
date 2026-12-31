using System;
using System.IO;
using Aspose.Cells;

namespace MappedCellAreaLogger
{
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Validate input arguments
            // ------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: MappedCellAreaLogger <excel-file-path>");
                return;
            }

            string excelPath = args[0];

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // Load the workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(excelPath);

                // ------------------------------------------------------------
                // Iterate through each worksheet (you can limit to a specific one)
                // ------------------------------------------------------------
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    Console.WriteLine($"--- Worksheet [{sheetIndex}] \"{sheet.Name}\" ---");

                    try
                    {
                        // ------------------------------------------------------------
                        // Get merged cell areas using the recommended API.
                        // Cells.GetMergedAreas() returns an array of CellArea objects.
                        // ------------------------------------------------------------
                        CellArea[] mergedAreas = sheet.Cells.GetMergedAreas();

                        if (mergedAreas == null || mergedAreas.Length == 0)
                        {
                            Console.WriteLine("No merged (mapped) cell areas found on this sheet.");
                            continue;
                        }

                        for (int i = 0; i < mergedAreas.Length; i++)
                        {
                            CellArea area = mergedAreas[i];

                            // Log the start and end indices (zero‑based)
                            Console.WriteLine(
                                $"Mapped Area {i + 1}: " +
                                $"StartRow={area.StartRow}, StartColumn={area.StartColumn}, " +
                                $"EndRow={area.EndRow}, EndColumn={area.EndColumn}");

                            // Optional: also log each individual cell within the area
                            for (int row = area.StartRow; row <= area.EndRow; row++)
                            {
                                for (int col = area.StartColumn; col <= area.EndColumn; col++)
                                {
                                    Console.WriteLine($"   Cell [{row}, {col}] = \"{sheet.Cells[row, col].StringValue}\"");
                                }
                            }
                        }
                    }
                    catch (Exception sheetEx)
                    {
                        // Report any unexpected errors while processing a specific sheet
                        Console.WriteLine($"Error processing worksheet \"{sheet.Name}\": {sheetEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                // ------------------------------------------------------------
                // Any unexpected exception is reported with full details.
                // ------------------------------------------------------------
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}