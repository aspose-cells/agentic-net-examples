// Title: How to ungroup columns while preserving original column widths using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# ungroup columns keep original column width | restore column widths after grouping columns in Excel with Aspose.Cells | C# set column width before grouping and retain after ungrouping using Aspose.Cells | Aspose.Cells .NET example for grouping columns then ungrouping without losing width | maintain column width consistency after ungrouping columns in Aspose.Cells workbook
// Tags: ungroup columns Aspose.Cells .NET | preserve column width Aspose.Cells | column width management Excel Aspose.Cells | group columns restore width C# | Aspose.Cells column width consistency

using System;
using Aspose.Cells;

namespace AsposeCellsUngroupColumnsDemo
{
    // The sample creates a workbook, assigns distinct widths to columns A‑C, groups them, modifies a column width while grouped, then ungroups the columns and restores the original widths before saving the file as an .xlsx workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "UngroupColumnsDemo.xlsx";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();                     // Creates a new empty workbook (default format: Xlsx)
                Worksheet worksheet = workbook.Worksheets[0];          // Access the default worksheet

                // ------------------------------------------------------------
                // 2. Populate some sample data (optional, just for visual reference)
                // ------------------------------------------------------------
                for (int row = 0; row < 10; row++)
                {
                    worksheet.Cells[row, 0].PutValue($"Item {row + 1}");
                    worksheet.Cells[row, 1].PutValue((row + 1) * 10);
                    worksheet.Cells[row, 2].PutValue((row + 1) * 100);
                }

                // ------------------------------------------------------------
                // 3. Set initial column widths for columns A, B, C (indexes 0‑2)
                // ------------------------------------------------------------
                double[] originalWidths = new double[3];
                for (int col = 0; col < 3; col++)
                {
                    // Example: set each column to a distinct width
                    double width = 15 + col * 5;               // 15, 20, 25 points
                    worksheet.Cells.SetColumnWidth(col, width);
                    originalWidths[col] = width;               // Store for later verification
                }

                Console.WriteLine("Initial column widths set:");
                PrintColumnWidths(worksheet, 0, 2);

                // ------------------------------------------------------------
                // 4. Group columns A‑C (indexes 0‑2)
                // ------------------------------------------------------------
                // The third parameter (true/false) indicates whether the group is collapsed.
                worksheet.Cells.GroupColumns(0, 2, false);
                Console.WriteLine("Columns A‑C grouped.");

                // ------------------------------------------------------------
                // 5. Modify a column width while the group exists
                //    (e.g., make column B wider)
                // ------------------------------------------------------------
                worksheet.Cells.SetColumnWidth(1, 40); // Column B becomes 40 points
                Console.WriteLine("Column B width changed to 40 while grouped.");
                PrintColumnWidths(worksheet, 0, 2);

                // ------------------------------------------------------------
                // 6. Ungroup the columns
                // ------------------------------------------------------------
                worksheet.Cells.UngroupColumns(0, 2);
                Console.WriteLine("Columns A‑C ungrouped.");

                // ------------------------------------------------------------
                // 7. Ensure column widths are consistent after ungrouping
                //    Here we restore the original widths captured before grouping.
                // ------------------------------------------------------------
                for (int col = 0; col < 3; col++)
                {
                    worksheet.Cells.SetColumnWidth(col, originalWidths[col]);
                }

                Console.WriteLine("Column widths restored to original values after ungrouping:");
                PrintColumnWidths(worksheet, 0, 2);

                // ------------------------------------------------------------
                // 8. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Any unexpected exception will be reported to the console.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="worksheet">Worksheet containing the columns.</param>
        /// <param name="firstColIndex">Zero‑based index of the first column.</param>
        /// <param name="lastColIndex">Zero‑based index of the last column.</param>
        private static void PrintColumnWidths(Worksheet worksheet, int firstColIndex, int lastColIndex)
        {
            for (int col = firstColIndex; col <= lastColIndex; col++)
            {
                double width = worksheet.Cells.GetColumnWidth(col);
                // Column letters for readability (A = 0, B = 1, etc.)
                string colLetter = ConvertColumnIndexToLetter(col);
                Console.WriteLine($"  Column {colLetter}: {width} points");
            }
        }

        /// <summary>
        /// Converts a zero‑based column index to its Excel column letter representation.
        /// Supports indexes up to 16383 (column XFD).
        /// </summary>
        private static string ConvertColumnIndexToLetter(int index)
        {
            const int letters = 26;
            string result = string.Empty;
            int current = index;

            while (current >= 0)
            {
                int remainder = current % letters;
                result = (char)('A' + remainder) + result;
                current = (current / letters) - 1;
            }

            return result;
        }
    }
}
