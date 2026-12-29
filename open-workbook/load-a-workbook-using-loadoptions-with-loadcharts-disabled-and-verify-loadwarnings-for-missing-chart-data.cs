using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Loading;

class Program
{
    static void Main()
    {
        // -----------------------------------------------------------------
        // 1. Create a temporary workbook that contains a chart whose data
        //    source points to a non‑existent sheet (Sheet2). This will cause
        //    a missing‑chart‑data warning when the file is loaded.
        // -----------------------------------------------------------------
        string tempFile = Path.Combine(Directory.GetCurrentDirectory(), "TempChartWorkbook.xlsx");

        try
        {
            // Create a new workbook and add data to the first sheet.
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Sheet1";

            // Populate some data (the data *won't* be used by the chart).
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["A2"].PutValue("A");
            ws.Cells["A3"].PutValue("B");
            ws.Cells["A4"].PutValue("C");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["B3"].PutValue(20);
            ws.Cells["B4"].PutValue(30);

            // Add a chart that references a sheet that does NOT exist (Sheet2).
            int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = ws.Charts[chartIndex];
            // Intentionally point to a non‑existent sheet.
            chart.NSeries.Add("Sheet2!B2:B4", true);
            chart.NSeries.CategoryData = "Sheet2!A2:A4";

            // Save the workbook to disk.
            wb.Save(tempFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook with a chart saved to: {tempFile}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while creating the temporary workbook: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 2. Load the workbook. (LoadOptions with chart loading disabled is
        //    not available in this version of Aspose.Cells, so we load normally.)
        // -----------------------------------------------------------------
        if (!File.Exists(tempFile))
        {
            Console.WriteLine($"Temporary file not found: {tempFile}");
            return;
        }

        Workbook loadedWb;
        try
        {
            // LoadOptions can be used for other filters; chart disabling is omitted.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            loadedWb = new Workbook(tempFile, loadOptions);
            Console.WriteLine("\nWorkbook loaded.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while loading the workbook: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 3. Verify whether any charts were loaded.
        // -----------------------------------------------------------------
        bool anyCharts = false;
        foreach (Worksheet sheet in loadedWb.Worksheets)
        {
            if (sheet.Charts.Count > 0)
            {
                anyCharts = true;
                break;
            }
        }

        Console.WriteLine($"Charts loaded? {(anyCharts ? "Yes" : "No")}");

        // -----------------------------------------------------------------
        // 5. Clean up temporary file (optional).
        // -----------------------------------------------------------------
        try
        {
            if (File.Exists(tempFile))
            {
                File.Delete(tempFile);
                Console.WriteLine($"\nTemporary file '{tempFile}' deleted.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to delete temporary file: {ex.Message}");
        }
    }
}