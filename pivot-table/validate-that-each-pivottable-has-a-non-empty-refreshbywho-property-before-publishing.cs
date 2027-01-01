using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableValidation
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects two command‑line arguments:
        /// 1. Path to the source Excel file.
        /// 2. Path where the validated workbook should be saved.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: PivotTableValidation <source.xlsx> <output.xlsx>");
                return;
            }

            string sourcePath = args[0];
            string outputPath = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                bool allValid = true;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Get the collection of pivot tables on the current sheet
                    PivotTableCollection pivots = sheet.PivotTables;

                    // If there are no pivot tables, continue to next sheet
                    if (pivots == null || pivots.Count == 0)
                        continue;

                    // Check each pivot table
                    for (int i = 0; i < pivots.Count; i++)
                    {
                        PivotTable pivot = pivots[i];

                        // The property that stores who refreshed the pivot table
                        // According to the API it is named RefreshedByWho (string)
                        string refreshedBy = pivot.RefreshedByWho;

                        if (string.IsNullOrWhiteSpace(refreshedBy))
                        {
                            allValid = false;
                            Console.WriteLine($"Validation failed: PivotTable \"{pivot.Name}\" in worksheet \"{sheet.Name}\" has an empty RefreshedByWho property.");
                        }
                        else
                        {
                            Console.WriteLine($"PivotTable \"{pivot.Name}\" in worksheet \"{sheet.Name}\" passed validation (RefreshedByWho = \"{refreshedBy}\").");
                        }
                    }
                }

                if (!allValid)
                {
                    Console.WriteLine("One or more PivotTables failed validation. Publishing aborted.");
                    return;
                }

                // All pivot tables are valid – proceed to publish (save) the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"All PivotTables validated successfully. Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}