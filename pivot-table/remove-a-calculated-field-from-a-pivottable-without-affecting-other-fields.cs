using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace RemoveCalculatedFieldFromPivot
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Path to the source Excel file that contains the PivotTable.
        ///   2. Name of the calculated field to be removed.
        ///   3. Path where the modified workbook will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: RemoveCalculatedFieldFromPivot <source.xlsx> <CalculatedFieldName> <output.xlsx>");
                return;
            }

            string sourcePath = args[0];
            string calcFieldName = args[1];
            string outputPath = args[2];

            // Verify source file existence
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                // Assume the first worksheet contains the pivot table.
                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure the worksheet actually has pivot tables
                if (worksheet.PivotTables.Count == 0)
                {
                    Console.WriteLine("Error: No PivotTables found in the first worksheet.");
                    return;
                }

                // Work with the first pivot table (adjust if needed)
                PivotTable pivot = worksheet.PivotTables[0];

                // Check whether the calculated field exists among data fields
                bool calcFieldExists = false;
                foreach (PivotField field in pivot.DataFields)
                {
                    if (string.Equals(field.Name, calcFieldName, StringComparison.OrdinalIgnoreCase))
                    {
                        calcFieldExists = true;
                        break;
                    }
                }

                if (!calcFieldExists)
                {
                    Console.WriteLine($"Warning: Calculated field \"{calcFieldName}\" was not found in the PivotTable \"{pivot.Name}\".");
                }
                else
                {
                    try
                    {
                        // Remove the calculated field from the Data area
                        pivot.RemoveField(PivotFieldType.Data, calcFieldName);
                        Console.WriteLine($"Calculated field \"{calcFieldName}\" removed successfully.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error while removing calculated field \"{calcFieldName}\": {ex.Message}");
                    }
                }

                // Refresh the pivot cache and recalculate the pivot table
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}