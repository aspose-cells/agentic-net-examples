using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;   // Required for ChartType enum

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xls";

        try
        {
            // Ensure the input file exists; create a simple workbook with a chart if missing.
            if (!File.Exists(inputPath))
            {
                var wb = new Workbook();
                var ws = wb.Worksheets[0];
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("A");
                ws.Cells["B2"].PutValue(10);
                ws.Cells["A3"].PutValue("B");
                ws.Cells["B3"].PutValue(20);
                ws.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                wb.Save(inputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample input file \"{inputPath}\" created.");
            }

            // Load the workbook (LightCells mode is applied during saving).
            var loadOptions = new LoadOptions(LoadFormat.Xlsx);
            var workbook = new Workbook(inputPath, loadOptions);

            // Remove all chart objects from every worksheet.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                sheet.Charts.Clear();
            }

            // Save the workbook using LightCells (XLS format).
            var saveOptions = new XlsSaveOptions
            {
                LightCellsDataProvider = new SimpleLightCellsDataProvider()
            };

            workbook.Save(outputPath, saveOptions);
            Console.WriteLine($"Workbook loaded, charts excluded, and saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Simple LightCellsDataProvider implementation.
    // Returning 0 for NextRow/NextCell processes all rows and cells.
    private class SimpleLightCellsDataProvider : LightCellsDataProvider
    {
        public bool IsGatherString() => true;

        public int NextRow() => 0;   // Process all rows

        public int NextCell() => 0;  // Process all cells

        public void StartRow(Row row) { /* No custom row logic needed */ }

        public void StartCell(Cell cell) { /* No custom cell logic needed */ }

        public bool StartSheet(int sheetIndex) => true; // Process every sheet
    }
}