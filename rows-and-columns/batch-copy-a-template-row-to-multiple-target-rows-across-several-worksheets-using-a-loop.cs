using System;
using System.IO;
using Aspose.Cells;

namespace BatchCopyTemplateRow
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook that contains the template row.
            string sourceFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "TemplateWorkbook.xlsx");

            // Path where the result workbook will be saved.
            string outputFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "ResultWorkbook.xlsx");

            // Verify that the source file exists.
            if (!File.Exists(sourceFilePath))
            {
                Console.WriteLine($"Error: Source file not found at '{sourceFilePath}'.");
                return;
            }

            // Ensure the output directory exists.
            try
            {
                string outputDir = Path.GetDirectoryName(outputFilePath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(sourceFilePath);

                // Index of the template row (zero‑based). Change as needed.
                int templateRowIndex = 1; // e.g., second row in each sheet.

                // Target row indices where the template row will be copied (zero‑based).
                int[] targetRowIndices = new int[] { 5, 10, 15 };

                // Iterate over all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {sheet.Name}");

                    // Ensure the template row exists in the current sheet.
                    if (templateRowIndex > sheet.Cells.MaxDataRow)
                    {
                        Console.WriteLine($"  Warning: Template row index {templateRowIndex} exceeds the maximum data row ({sheet.Cells.MaxDataRow}) in sheet '{sheet.Name}'. Skipping this sheet.");
                        continue;
                    }

                    try
                    {
                        // Copy the template row to each target row.
                        foreach (int targetRowIndex in targetRowIndices)
                        {
                            // Skip if the target row is the same as the source row.
                            if (targetRowIndex == templateRowIndex)
                            {
                                Console.WriteLine($"  Skipping copy to row {targetRowIndex} because it is the template row itself.");
                                continue;
                            }

                            // CopyRows requires the source Cells object as the first argument.
                            sheet.Cells.CopyRows(sheet.Cells, templateRowIndex, targetRowIndex, 1);
                            Console.WriteLine($"  Copied template row {templateRowIndex} to target row {targetRowIndex}.");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Error processing sheet '{sheet.Name}': {ex.Message}");
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputFilePath);
                Console.WriteLine($"Workbook saved successfully to '{outputFilePath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}