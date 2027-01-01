using System;
using System.IO;
using Aspose.Cells;

namespace NamedRangeSummary
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Create (or replace) a summary worksheet named "Summary"
            Worksheet summarySheet = CreateOrReplaceSummarySheet(workbook);

            // Write header row
            Cells summaryCells = summarySheet.Cells;
            summaryCells["A1"].PutValue("Named Range");
            summaryCells["B1"].PutValue("Address");
            summaryCells["C1"].PutValue("Formula");

            int currentRow = 1; // zero‑based index; row 1 is the second row (first data row)

            // Iterate through all defined names (named ranges) in the workbook
            foreach (Name definedName in workbook.Worksheets.Names)
            {
                // Name of the range
                string rangeName = definedName.Text;

                // RefersTo string (may start with '=')
                string refersTo = definedName.RefersTo ?? string.Empty;
                if (refersTo.StartsWith("="))
                {
                    refersTo = refersTo.Substring(1); // strip leading '='
                }

                // Determine whether the RefersTo is an address or a formula
                string address = string.Empty;
                string formula = string.Empty;

                // Simple heuristic: presence of '(' indicates a formula
                if (refersTo.Contains("("))
                {
                    formula = refersTo;
                }
                else
                {
                    address = refersTo;
                }

                // Populate the summary row
                summaryCells[currentRow, 0].PutValue(rangeName);
                summaryCells[currentRow, 1].PutValue(address);
                summaryCells[currentRow, 2].PutValue(formula);

                currentRow++;
            }

            // Auto‑fit columns for better readability
            summarySheet.AutoFitColumns();

            // Save the modified workbook
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Summary sheet created successfully. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a new worksheet named "Summary". If a worksheet with that name already exists,
        /// it is removed first to avoid duplicate names.
        /// </summary>
        /// <param name="workbook">The workbook to modify.</param>
        /// <returns>The newly created summary worksheet.</returns>
        private static Worksheet CreateOrReplaceSummarySheet(Workbook workbook)
        {
            const string summaryName = "Summary";

            // Find existing summary sheet (if any)
            Worksheet existingSheet = null;
            foreach (Worksheet ws in workbook.Worksheets)
            {
                if (ws.Name.Equals(summaryName, StringComparison.OrdinalIgnoreCase))
                {
                    existingSheet = ws;
                    break;
                }
            }

            // Remove existing summary sheet
            if (existingSheet != null)
            {
                workbook.Worksheets.RemoveAt(existingSheet.Index);
            }

            // Add a new worksheet at the end and rename it
            int newIndex = workbook.Worksheets.Add();
            Worksheet sheet = workbook.Worksheets[newIndex];
            sheet.Name = summaryName;
            return sheet;
        }
    }
}