// Title: Generate an Excel report with running totals using Aspose.Cells smart markers and the {row} placeholder in C#
// Common Searches: C# Aspose.Cells smart marker formula for cumulative sum across rows | How to use {row} placeholder in Aspose.Cells smart marker to calculate running total | Aspose.Cells WorkbookDesigner create running total column with SUM formula | Smart markers dynamic row reference example in Aspose.Cells .NET | Generate Excel file with running total column using Aspose.Cells smart markers
// Tags: smart marker cumulative sum | dynamic row placeholder in SUM formula | WorkbookDesigner smart marker data binding | C# Aspose.Cells generate running total column | Excel running total using smart markers

using System;
using System.Data;
using Aspose.Cells;

namespace SmartMarkerRunningTotalDemo
{
    // The example creates a new workbook, adds header cells, and inserts smart markers where column C contains a formula "=SUM(B$2:B{row})" to compute a running total. A DataTable with Item and Amount columns is bound to the WorkbookDesigner, the smart markers are processed, formulas are calculated, and the workbook is saved as RunningTotalSmartMarker.xlsx. After saving, the program reads each calculated total from the worksheet and prints them to the console.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // 2. Set up the header row.
                Cells cells = sheet.Cells;
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Amount");
                cells["C1"].PutValue("Running Total");

                // 3. Insert smart markers in the second row.
                //    - Column A: simple data field.
                //    - Column B: simple data field.
                //    - Column C: formula that calculates a running total using the current row number.
                //      The placeholder {row} is replaced by Aspose.Cells with the actual row index during processing.
                cells["A2"].PutValue("&=Item");
                cells["B2"].PutValue("&=Amount");
                // The formula starts with an equal sign and uses absolute reference for the start row (B2) and a dynamic end row.
                cells["C2"].PutValue("&=\"=SUM(B$2:B{row})\"");

                // 4. Prepare a DataTable that will be bound to the smart markers.
                DataTable dt = new DataTable("Sales");
                dt.Columns.Add("Item", typeof(string));
                dt.Columns.Add("Amount", typeof(double));

                // Sample data rows.
                dt.Rows.Add("Apple", 120.5);
                dt.Rows.Add("Banana", 85.0);
                dt.Rows.Add("Cherry", 150.75);
                dt.Rows.Add("Date", 60.25);
                dt.Rows.Add("Elderberry", 200.0);

                // 5. Create a WorkbookDesigner, set the data source, and process the smart markers.
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dt);
                designer.Process();

                // 6. Calculate all formulas (including the running total formulas).
                workbook.CalculateFormula();

                // 7. Save the result to a file.
                string outputPath = "RunningTotalSmartMarker.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Running totals:");
                // Display the calculated running totals from the generated file.
                for (int i = 1; i <= dt.Rows.Count; i++)
                {
                    // Rows are 1‑based in the worksheet (header is row 1, data starts at row 2).
                    int excelRow = i + 1;
                    Cell totalCell = cells[$"C{excelRow}"];
                    Console.WriteLine($"Row {i}: {totalCell.Value}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
