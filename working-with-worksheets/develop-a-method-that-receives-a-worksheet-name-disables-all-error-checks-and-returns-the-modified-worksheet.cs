using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsErrorCheckDemo
{
    class Program
    {
        /// <summary>
        /// Disables all error checking options for the specified worksheet.
        /// </summary>
        /// <param name="workbook">The workbook containing the worksheet.</param>
        /// <param name="worksheetName">The name of the worksheet to modify.</param>
        /// <returns>The worksheet with all error checks disabled.</returns>
        /// <exception cref="ArgumentException">Thrown when the worksheet name does not exist.</exception>
        static Worksheet DisableAllErrorChecks(Workbook workbook, string worksheetName)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            Worksheet sheet;
            try
            {
                // Access worksheet by name; throws ArgumentException if not found.
                sheet = workbook.Worksheets[worksheetName];
            }
            catch (ArgumentException)
            {
                throw new ArgumentException($"Worksheet \"{worksheetName}\" not found in the workbook.");
            }

            // Clear all error‑check options to disable error checking.
            sheet.ErrorCheckOptions.Clear();

            return sheet;
        }

        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output_modified.xlsx";
            string targetSheetName = "DataSheet";

            Workbook workbook = null;

            try
            {
                // Load an existing workbook if the file exists; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    // Ensure the target sheet exists in the new workbook.
                    workbook.Worksheets[0].Name = targetSheetName;
                    Console.WriteLine("Created a new workbook.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load or create workbook: {ex.Message}");
                return;
            }

            // Ensure the target worksheet exists; create it if necessary.
            Worksheet sheet;
            try
            {
                sheet = workbook.Worksheets[targetSheetName];
            }
            catch (ArgumentException)
            {
                int index = workbook.Worksheets.Add();
                sheet = workbook.Worksheets[index];
                sheet.Name = targetSheetName;
                Console.WriteLine($"Added worksheet \"{targetSheetName}\".");
            }

            // Populate sample data (optional).
            try
            {
                sheet.Cells["A1"].PutValue("NumberStoredAsText");
                sheet.Cells["A2"].PutValue("123"); // Normally raises a warning.
                sheet.Cells["B1"].PutValue("Formula");
                sheet.Cells["B2"].Formula = "=A2+10";
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error populating sample data: {ex.Message}");
            }

            // Disable all error checks on the target worksheet.
            try
            {
                Worksheet modifiedSheet = DisableAllErrorChecks(workbook, targetSheetName);
                Console.WriteLine($"All error checks disabled for worksheet \"{modifiedSheet.Name}\".");
            }
            catch (ArgumentException ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                return;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error while disabling error checks: {ex.Message}");
                return;
            }

            // Save the modified workbook.
            try
            {
                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}