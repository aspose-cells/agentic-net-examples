using System;
using System.IO;
using Aspose.Cells;

namespace CollapseOutlineDemo
{
    class Program
    {
        /// <summary>
        /// Demonstrates how to collapse (hide) all grouped rows in a worksheet after a refresh.
        /// The example loads an existing Excel file, creates row groups, collapses them,
        /// and then saves the result as a new file.
        /// </summary>
        static void Main(string[] args)
        {
            // Paths to the input and output files.
            // Adjust these paths as needed for your environment.
            string inputFile = Path.Combine(Environment.CurrentDirectory, "InputReport.xlsx");
            string outputFile = Path.Combine(Environment.CurrentDirectory, "CollapsedReport.xlsx");

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file not found at '{inputFile}'.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);

                // Work with the first worksheet (you can change the index or name as required).
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // STEP 1 – OPTIONAL: Create row groups if they do not already exist.
                // In a real‑world scenario the file may already contain groups.
                // Here we create two sample groups for demonstration purposes.
                // ------------------------------------------------------------
                // Group rows 1‑5 (zero‑based indices 0‑4) and hide them.
                sheet.Cells.GroupRows(0, 4, true);
                // Group rows 6‑10 (indices 5‑9) and hide them.
                sheet.Cells.GroupRows(5, 9, true);

                // ------------------------------------------------------------
                // STEP 2 – Ensure the summary row (if any) appears below the detail rows.
                // This mirrors the GridWorksheet.IsSummaryRowBelow property.
                // For the standard Worksheet object the equivalent is the
                // SummaryRowBelow property of the Outline object.
                // ------------------------------------------------------------
                try
                {
                    // Correct property name in Aspose.Cells is SummaryRowBelow.
                    sheet.Outline.SummaryRowBelow = true;
                }
                catch (MissingMethodException)
                {
                    // Property not available in this version – ignore.
                }

                // Save the modified workbook.
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully collapsed outlines and saved to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}