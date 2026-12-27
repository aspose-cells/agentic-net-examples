using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotExportExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the source workbook (if you have an existing file, change the path accordingly)
                string sourcePath = "input.xlsx";

                // Load existing workbook or create a new one with sample data
                Workbook workbook;
                if (File.Exists(sourcePath))
                {
                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                }

                // Ensure all formulas are calculated
                workbook.CalculateFormula();

                // Create a sheet that will hold the flat data for the pivot table
                int dataSheetIndex = workbook.Worksheets.Add();
                Worksheet dataSheet = workbook.Worksheets[dataSheetIndex];
                dataSheet.Name = "SummaryData";

                // Write header row
                dataSheet.Cells[0, 0].Value = "Worksheet";
                dataSheet.Cells[0, 1].Value = "CellAddress";
                dataSheet.Cells[0, 2].Value = "Result";

                int dataRow = 1; // start after header

                // Iterate through each worksheet (excluding the data sheet itself)
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (ws.Name == dataSheet.Name) continue; // skip the data sheet

                    Cells cells = ws.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Check if the cell contains a formula
                            if (cell.IsFormula)
                            {
                                // The workbook.CalculateFormula() call already evaluated the formula.
                                object value = cell.Value;

                                // Record only numeric results
                                if (value != null && (value is double || value is int || value is decimal || value is float))
                                {
                                    dataSheet.Cells[dataRow, 0].Value = ws.Name;
                                    dataSheet.Cells[dataRow, 1].Value = cell.Name; // e.g., "B2"
                                    dataSheet.Cells[dataRow, 2].Value = Convert.ToDouble(value);
                                    dataRow++;
                                }
                            }
                        }
                    }
                }

                // Define the source range for the pivot table (including header)
                string sourceRange = $"=SummaryData!A1:C{dataRow - 1}";
                // Destination cell for the pivot table (E3 => row 2, column 4 in zero‑based indices)
                int destRow = 2;
                int destColumn = 4;

                // Add a new worksheet to host the pivot table
                int pivotSheetIndex = workbook.Worksheets.Add();
                Worksheet pivotSheet = workbook.Worksheets[pivotSheetIndex];
                pivotSheet.Name = "PivotReport";

                // Add the pivot table using the modern overload
                PivotTableCollection pivots = pivotSheet.PivotTables;
                var options = new PivotTableCreateOptions { IsXlsClassic = true };
                PivotTable pivot = pivots.Add(sourceRange, destRow, destColumn, options);

                // Configure the pivot fields
                pivot.Name = "FormulasByWorksheet";
                pivot.AddFieldToArea(PivotFieldType.Row, "Worksheet"); // Row field: Worksheet name
                pivot.AddFieldToArea(PivotFieldType.Data, "Result");   // Data field: Result (sum)

                // Optional: set a style for better readability
                pivot.PivotTableStyleType = PivotTableStyleType.PivotTableStyleMedium9;

                // Refresh and calculate the pivot data using the recommended API
                pivot.PivotCache.Refresh();
                pivot.CalculateData();

                // Save the workbook with the pivot table
                string outputPath = "PivotExport.xlsx";
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Pivot table exported successfully to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Failed to save the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a sample workbook with multiple worksheets containing formulas.
        /// This method is used when no input file is provided.
        /// </summary>
        /// <returns>A Workbook instance populated with sample data and formulas.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Worksheet 1
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "SheetA";
            ws1.Cells["A1"].Value = 10;
            ws1.Cells["A2"].Value = 20;
            ws1.Cells["A3"].Formula = "=SUM(A1:A2)"; // 30

            // Worksheet 2
            Worksheet ws2 = wb.Worksheets[wb.Worksheets.Add()];
            ws2.Name = "SheetB";
            ws2.Cells["B1"].Value = 5;
            ws2.Cells["B2"].Value = 15;
            ws2.Cells["B3"].Formula = "=AVERAGE(B1:B2)"; // 10

            // Worksheet 3
            Worksheet ws3 = wb.Worksheets[wb.Worksheets.Add()];
            ws3.Name = "SheetC";
            ws3.Cells["C1"].Value = 7;
            ws3.Cells["C2"].Value = 3;
            ws3.Cells["C3"].Formula = "=C1*C2"; // 21

            // Force calculation of formulas
            wb.CalculateFormula();

            return wb;
        }
    }
}