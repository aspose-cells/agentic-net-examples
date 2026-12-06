// Title: Measure performance impact of custom GlobalizationSettings on large Aspose.Cells pivot tables in C#
// Common Searches: C# benchmark Aspose.Cells pivot table generation with custom GlobalizationSettings | How to compare default and custom globalization performance in Aspose.Cells | Timing large pivot table creation in Aspose.Cells using custom localization | Measure execution time of Aspose.Cells pivot refresh with overridden GlobalizationSettings | Performance test for Aspose.Cells workbook when applying custom GlobalizationSettings
// Tags: Aspose.Cells pivot table performance benchmark | custom GlobalizationSettings latency measurement | C# large dataset pivot generation timing | Aspose.Cells workbook globalization overhead | benchmarking Aspose.Cells pivot refresh speed

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using Aspose.Cells.Settings;

namespace PivotGlobalizationPerformance
{
    // Custom globalization settings that override a few methods.
    // This class is used to simulate a non‑default globalization scenario.
    // The sample creates a 100,000‑row worksheet, optionally assigns a CustomGlobalizationSettings object to the workbook, builds a pivot table that sums a numeric column, refreshes and calculates the pivot, saves the workbook to a memory stream, and records the elapsed milliseconds for both default and custom globalization scenarios. It then reports the absolute time difference and percentage impact, allowing developers to evaluate the performance cost of custom localization in large Aspose.Cells pivot tables.
    public class CustomGlobalizationSettings : GlobalizationSettings
    {
        public override string GetBooleanValueString(bool bv)
        {
            // Return localized boolean strings (just for demonstration)
            return bv ? "YES" : "NO";
        }

        public override string GetErrorValueString(string err)
        {
            // Replace standard error strings with custom ones
            switch (err)
            {
                case "#DIV/0!": return "#DIV/0! (custom)";
                case "#N/A": return "#N/A (custom)";
                default: return base.GetErrorValueString(err);
            }
        }

        // Additional overrides can be added here if needed.
    }

    class Program
    {
        // Size of the test data set.
        private const int RowCount = 100_000;   // 100k rows
        private const int ColumnCount = 5;      // 5 columns (Category + numeric data)

        static void Main(string[] args)
        {
            try
            {
                Console.WriteLine("Pivot Table Globalization Performance Test");
                Console.WriteLine($"Data size: {RowCount} rows x {ColumnCount} columns");
                Console.WriteLine();

                // Warm‑up run (helps JIT compilation)
                RunTest(useCustomSettings: false, warmup: true);

                // Measure default globalization (no custom settings)
                long defaultMs = RunTest(useCustomSettings: false, warmup: false);
                Console.WriteLine($"Default globalization elapsed: {defaultMs} ms");

                // Measure custom globalization (custom settings applied)
                long customMs = RunTest(useCustomSettings: true, warmup: false);
                Console.WriteLine($"Custom globalization elapsed: {customMs} ms");

                // Simple performance impact report
                double diff = customMs - defaultMs;
                double percent = (diff / defaultMs) * 100.0;
                Console.WriteLine();
                Console.WriteLine($"Impact: {(diff >= 0 ? "+" : "-")}{Math.Abs(diff)} ms ({percent:+0.##;-0.##;0}% )");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <param name="useCustomSettings">If true, a CustomGlobalizationSettings instance is assigned.</param>
        /// <param name="warmup">If true, the result is not returned (used for JIT warm‑up).</param>
        /// <returns>Elapsed milliseconds (0 when warmup is true).</returns>
        private static long RunTest(bool useCustomSettings, bool warmup)
        {
            Stopwatch sw = new Stopwatch();
            sw.Start();

            // 1. Create a new workbook and get the first worksheet.
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // 2. Populate the worksheet with a large data set.
            // Column A: Category (e.g., "Cat0".."Cat9")
            // Column B‑E: Random numeric values.
            Random rnd = new Random(0);
            for (int r = 0; r < RowCount; r++)
            {
                // Category (cyclic 0‑9)
                cells[r, 0].PutValue("Cat" + (r % 10));
                // Numeric columns
                for (int c = 1; c < ColumnCount; c++)
                {
                    cells[r, c].PutValue(rnd.NextDouble() * 1000);
                }
            }

            // 3. Apply custom globalization settings if requested.
            if (useCustomSettings)
            {
                wb.Settings.GlobalizationSettings = new CustomGlobalizationSettings();
            }

            // 4. Define the data range for the pivot table.
            string dataRange = $"A1:{CellIndexToName(RowCount, ColumnCount - 1)}";

            // 5. Add a pivot table.
            int pivotIdx = ws.PivotTables.Add(dataRange, "G1", "PivotTable1");
            PivotTable pivot = ws.PivotTables[pivotIdx];

            // 6. Configure pivot fields:
            //    Row field: Category (column 0)
            //    Data field: Sum of column 1 (numeric)
            pivot.AddFieldToArea(PivotFieldType.Row, 0);
            pivot.AddFieldToArea(PivotFieldType.Data, 1);

            // Set a custom display name for the data field.
            // Use DataFields collection (compatible with newer API versions).
            if (pivot.DataFields.Count > 0)
            {
                pivot.DataFields[0].DisplayName = "Total Amount";
            }

            // 7. Refresh the pivot table to calculate aggregates.
            pivot.RefreshData();
            pivot.CalculateData();

            // 8. (Optional) Save the workbook to a memory stream to force full processing.
            // This ensures that any lazy evaluation is completed before we stop timing.
            using (var ms = new MemoryStream())
            {
                wb.Save(ms, SaveFormat.Xlsx);
            }

            sw.Stop();

            if (warmup)
            {
                // During warm‑up we don't care about the timing.
                return 0;
            }

            return sw.ElapsedMilliseconds;
        }

        private static string CellIndexToName(int rowIndexZeroBased, int columnIndexZeroBased)
        {
            // Convert column index to letters.
            int dividend = columnIndexZeroBased + 1;
            string columnName = string.Empty;
            while (dividend > 0)
            {
                int modulo = (dividend - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                dividend = (dividend - modulo) / 26;
            }

            // Convert row index to 1‑based.
            int rowNumber = rowIndexZeroBased + 1;
            return $"{columnName}{rowNumber}";
        }
    }
}
