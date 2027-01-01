// Title: Add an average price calculated field (Sales ÷ Quantity) to a PivotTable with Aspose.Cells for .NET (C#)
// Common Searches: how to add a calculated field that divides sales by quantity in an Aspose.Cells PivotTable using C# | Aspose.Cells C# create AvgPrice field in PivotTable from source data | C# example for adding custom formula field to Aspose.Cells PivotTable | calculate average price in PivotTable with Aspose.Cells .NET API | Aspose.Cells AddCalculatedField method example for sales per unit
// Tags: Aspose.Cells AddCalculatedField API | PivotTable custom calculated field C# | unit price calculation Sales Quantity Aspose.Cells | RefreshData CalculateData methods Aspose.Cells | export workbook to XLSX Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace AsposeCellsPivotCalculatedFieldDemo
{
    // The example creates a workbook, populates it with product, quantity, and sales data, builds a PivotTable, adds a calculated field named AvgPrice that computes Sales divided by Quantity, places the field in the data area, refreshes and calculates the pivot, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // -------------------------------------------------
                // Populate sample data: Product, Quantity, Sales
                // -------------------------------------------------
                // Header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Sales");

                // Data rows
                string[] products = { "Apple", "Banana", "Cherry", "Apple", "Banana", "Cherry" };
                int[] quantities = { 10, 20, 15, 12, 18, 22 };
                double[] sales = { 50.0, 80.0, 75.0, 60.0, 90.0, 110.0 };

                for (int i = 0; i < products.Length; i++)
                {
                    int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                    cells[$"A{row}"].PutValue(products[i]);
                    cells[$"B{row}"].PutValue(quantities[i]);
                    cells[$"C{row}"].PutValue(sales[i]);
                }

                // -------------------------------------------------
                // Create a PivotTable based on the data range
                // -------------------------------------------------
                // Define the source range (A1:C7) and the destination (E3)
                string sourceRange = "=Sheet1!A1:C7";
                string destinationCell = "E3";
                string pivotName = "SalesPivot";

                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add(sourceRange, destinationCell, pivotName);
                PivotTable pivot = pivotTables[pivotIndex];

                // Add fields to the PivotTable
                pivot.AddFieldToArea(PivotFieldType.Row, "Product");      // Row field
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");      // Data field 1
                pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");   // Data field 2

                // -------------------------------------------------
                // Add a calculated field: AvgPrice = Sales / Quantity
                // -------------------------------------------------
                // The formula uses the field names exactly as they appear in the source data.
                // Aspose.Cells expects the formula without the leading '=' when adding a calculated field.
                string calcFieldName = "AvgPrice";
                string calcFormula = "Sales/Quantity"; // Equivalent to =Sales/Quantity in Excel UI

                // Add the calculated field to the PivotTable definition
                pivot.AddCalculatedField(calcFieldName, calcFormula);

                // Place the calculated field into the Data area so it appears in the report
                pivot.AddFieldToArea(PivotFieldType.Data, calcFieldName);

                // -------------------------------------------------
                // Refresh and calculate the PivotTable
                // -------------------------------------------------
                pivot.RefreshData();
                pivot.CalculateData();

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                string outputPath = "PivotCalculatedField.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"PivotTable with calculated field saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PivotTable:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
