using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsRowCopyAndChartUpdate
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Assume the source data is on the first worksheet
                Worksheet srcSheet = workbook.Worksheets[0];
                string srcName = srcSheet.Name;

                // Add a destination worksheet
                Worksheet destSheet = workbook.Worksheets.Add("CopySheet");
                string destName = destSheet.Name;

                // Determine the last used column in the source sheet
                int maxColumn = srcSheet.Cells.MaxColumn;

                // Copy rows 2‑20 (zero‑based indices 1‑19) from source to destination,
                // starting at row 2 in the destination sheet (so the layout matches)
                int sourceStartRow = 1;   // Row 2
                int sourceEndRow   = 19;  // Row 20
                int rowsToCopy     = sourceEndRow - sourceStartRow + 1;
                int destStartRow   = 1;   // Row 2 in destination sheet

                for (int r = 0; r < rowsToCopy; r++)
                {
                    int srcRow = sourceStartRow + r;
                    int destRow = destStartRow + r;

                    for (int c = 0; c <= maxColumn; c++)
                    {
                        // Get source cell
                        Cell srcCell = srcSheet.Cells[srcRow, c];
                        // Get destination cell
                        Cell destCell = destSheet.Cells[destRow, c];

                        // Copy value
                        destCell.PutValue(srcCell.Value);

                        // Copy style (including number format, font, etc.)
                        destCell.SetStyle(srcCell.GetStyle());

                        // Copy formula if present
                        if (!string.IsNullOrEmpty(srcCell.Formula))
                        {
                            // Adjust any relative references that point to the source sheet
                            // For simplicity we copy the formula unchanged; complex adjustments
                            // would require parsing the formula string.
                            destCell.Formula = srcCell.Formula;
                        }
                    }
                }

                // Update chart series to refer to the new location on the destination sheet
                // (Assumes charts are on the source sheet; adjust if they are elsewhere)
                foreach (Chart chart in srcSheet.Charts)
                {
                    foreach (Series series in chart.NSeries)
                    {
                        // Helper to replace sheet name in a formula string
                        series.Name = ReplaceSheetName(series.Name, srcName, destName);
                        series.Values = ReplaceSheetName(series.Values, srcName, destName);
                        series.XValues = ReplaceSheetName(series.XValues, srcName, destName);
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Rows copied and chart sources updated successfully. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces the worksheet name in a chart formula with a new name.
        /// Handles formulas of the form Sheet1!$A$2:$B$20 or 'Sheet 1'!$A$2.
        /// </summary>
        private static string ReplaceSheetName(string formula, string oldSheet, string newSheet)
        {
            if (string.IsNullOrEmpty(formula))
                return formula;

            // Trim possible leading '=' that Aspose may include
            string trimmed = formula.TrimStart('=');

            // If the sheet name contains spaces or special characters it may be quoted with single quotes
            string oldQuoted = $"'{oldSheet}'!";
            string newQuoted = $"'{newSheet}'!";

            // Normal (no quotes) form
            string oldPlain = $"{oldSheet}!";

            if (trimmed.StartsWith(oldQuoted, StringComparison.OrdinalIgnoreCase))
                trimmed = newQuoted + trimmed.Substring(oldQuoted.Length);
            else if (trimmed.StartsWith(oldPlain, StringComparison.OrdinalIgnoreCase))
                trimmed = $"{newSheet}!" + trimmed.Substring(oldPlain.Length);

            // Return with leading '=' to keep it a valid formula string for Aspose
            return "=" + trimmed;
        }
    }
}