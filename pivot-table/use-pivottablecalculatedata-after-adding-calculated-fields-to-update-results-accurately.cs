// Title: Recalculating a PivotTable after adding a calculated field with PivotTable.CalculateData in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# recalculate pivot table after adding a calculated field | How to refresh pivot cache and compute a profit field using Aspose.Cells | Using PivotTable.CalculateData with RefreshData option in .NET | Add a calculated field to an Aspose.Cells pivot table and update results | C# example of PivotTable.CalculateData for profit calculation | Aspose.Cells pivot table data refresh after modifying fields
// Tags: PivotTable.CalculateData with RefreshData | Aspose.Cells add calculated field to pivot table | Refresh pivot cache in Aspose.Cells .NET | Recalculate profit column in Aspose.Cells pivot | C# Aspose.Cells pivot table example

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableCalculateDataDemo
{
    // This C# sample creates a workbook, populates it with product, year, amount, and cost data, and builds a pivot table on the same sheet. After configuring row, column, and data fields, it adds a calculated field named "Profit" (Amount minus Cost). The pivot cache is refreshed and the calculated values are computed by calling PivotTable.CalculateData with RefreshData set to true. The program outputs the profit values from the pivot table's data area and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Year");
                cells["C1"].PutValue("Amount");
                cells["D1"].PutValue("Cost");

                string[] products = { "Apple", "Apple", "Banana", "Banana", "Cherry", "Cherry" };
                int[] years = { 2020, 2021, 2020, 2021, 2020, 2021 };
                double[] amounts = { 120, 150, 80, 95, 200, 210 };
                double[] costs =   { 70,  90, 45, 55, 130, 140 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // data starts at row 2 (A2)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(years[i]);
                    cells[$"C{row}"].PutValue(amounts[i]);
                    cells[$"D{row}"].PutValue(costs[i]);
                }

                // 3. Add a PivotTable based on the data range A1:D7, placed at F5
                // The NewPivotTableOptions class is not available in the current version,
                // so we use the overload that accepts destination cell name and table name (obsolete but functional).
                int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:D7", "F5", "PivotTable1");
                PivotTable pivot = sheet.PivotTables[pivotIndex];

                // 4. Configure the PivotTable fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Amount");
                pivot.AddFieldToArea(PivotFieldType.Data, "Cost");

                // 5. Add a calculated field "Profit" = Amount - Cost
                pivot.AddCalculatedField("Profit", "Amount - Cost");
                pivot.AddFieldToArea(PivotFieldType.Data, "Profit");

                // 6. Refresh the pivot cache and calculate the data
                PivotTableCalculateOption calcOption = new PivotTableCalculateOption
                {
                    RefreshData = true
                };
                pivot.CalculateData(calcOption);

                // 7. Output some results to the console for verification
                CellArea dataArea = pivot.DataBodyRange;
                Console.WriteLine($"Pivot Table Data Body Range: Rows {dataArea.StartRow}-{dataArea.EndRow}, Columns {dataArea.StartColumn}-{dataArea.EndColumn}");
                Console.WriteLine("Sample values from the pivot table (Profit column):");

                int profitCol = dataArea.EndColumn; // profit is the last column in the data area
                for (int r = dataArea.StartRow; r <= dataArea.EndRow; r++)
                {
                    Cell profitCell = cells[r, profitCol];
                    Console.WriteLine($"Row {r - dataArea.StartRow + 1}: {profitCell.Value}");
                }

                // 8. Save the workbook (optional)
                string outputPath = "PivotTableWithCalculatedField.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
