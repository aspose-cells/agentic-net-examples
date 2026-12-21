// Title: Link chart data labels to merged cells and verify display using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# chart data labels from a merged cell range | link column chart data labels to merged cells using Aspose.Cells | verify that merged cell values are displayed in chart data labels in .NET | enable ShowCellRange for series data labels in Aspose.Cells chart | example of merging cells and using them as data label source in Aspose.Cells
// Tags: Aspose.Cells chart linked source merged cells | C# column chart data labels ShowCellRange | merged cell label verification Aspose.Cells | Aspose.Cells save workbook as xlsx | chart series data labels from cell range

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook, fills columns A, B, and C with categories, values, and label texts, merges C2:C3, adds a column chart, links the series data labels to the range C2:C4 with ShowCellRange enabled, forces calculation, saves the file as MergedCellDataLabels.xlsx, and prints the merged cell content and data‑label settings to confirm correct display.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Populate sample data for the chart
            // Categories
            cells["A2"].PutValue("Jan");
            cells["A3"].PutValue("Feb");
            cells["A4"].PutValue("Mar");

            // Values
            cells["B2"].PutValue(120);
            cells["B3"].PutValue(150);
            cells["B4"].PutValue(180);

            // Data label source values (some will be merged)
            cells["C2"].PutValue("Low");
            cells["C3"].PutValue("Medium");
            cells["C4"].PutValue("High");

            // 3. Merge cells C2:C3 to test merged‑cell label source
            Aspose.Cells.Range mergeRange = sheet.Cells.CreateRange("C2", "C3");
            mergeRange.Merge();

            // 4. Add a column chart
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 15);
            Chart chart = sheet.Charts[chartIndex];

            // 5. Set the data series for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // 6. Configure data labels to pull values from the (merged) cell range
            Series series = chart.NSeries[0];
            series.DataLabels.ShowValue = false;          // we only want the linked source
            series.DataLabels.ShowCellRange = true;       // enable pulling from cell range
            series.DataLabels.LinkedSource = "C2:C4";     // includes the merged cells

            // 7. Force calculation (not strictly required for this example but good practice)
            workbook.CalculateFormula();

            // 8. Save the workbook so the chart can be inspected manually if needed
            string outFile = "MergedCellDataLabels.xlsx";
            string outDir = Path.GetDirectoryName(Path.GetFullPath(outFile));
            if (!Directory.Exists(outDir))
            {
                Directory.CreateDirectory(outDir);
            }
            workbook.Save(outFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outFile}'.");

            // 9. Verification
            // Verify that the merged cell C2 contains the expected value ("Low")
            string mergedCellValue = cells["C2"].StringValue;
            Console.WriteLine($"Merged cell C2 value (should be 'Low'): '{mergedCellValue}'");

            // Verify that the DataLabels property is correctly set
            Console.WriteLine($"DataLabels.ShowCellRange: {series.DataLabels.ShowCellRange}");
            Console.WriteLine($"DataLabels.LinkedSource: {series.DataLabels.LinkedSource}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
