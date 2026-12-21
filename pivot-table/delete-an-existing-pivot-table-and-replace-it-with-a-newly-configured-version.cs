// Title: Delete existing pivot tables and add a new configured pivot table in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells remove all pivot tables from a worksheet | Aspose.Cells .NET add a new pivot table after deleting old ones | How to replace an existing pivot table in an Excel file with Aspose.Cells | Aspose.Cells refresh and calculate a pivot table programmatically | Sample code for deleting and recreating pivot tables using Aspose.Cells C# | Programmatically set row, column, and data fields of a pivot table with Aspose.Cells
// Tags: delete pivot tables Aspose.Cells C# | add pivot table Aspose.Cells .NET | configure pivot fields Aspose.Cells | refresh calculate pivot Aspose.Cells | replace Excel pivot table programmatically Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableReplaceDemo
{
    // The example loads an Excel workbook, removes any existing pivot tables on the first worksheet, writes sample data, creates a new pivot table named "SalesPivot" at cell E3, assigns row, column, and data fields, renames the data field, refreshes and calculates the pivot, and saves the updated workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Load the workbook (throws if file not found)
            Workbook workbook = new Workbook(inputPath);

            // Assume we work with the first worksheet; change index if required
            Worksheet worksheet = workbook.Worksheets[0];
            Console.WriteLine($"Processing worksheet: {worksheet.Name}");

            // ------------------------------------------------------------
            // 1. Delete existing pivot tables (if any)
            // ------------------------------------------------------------
            PivotTableCollection pivots = worksheet.PivotTables;
            if (pivots.Count > 0)
            {
                // Remove all pivot tables one by one (RemoveAt shifts indices)
                for (int i = pivots.Count - 1; i >= 0; i--)
                {
                    Console.WriteLine($"Removing pivot table '{pivots[i].Name}' at index {i}");
                    pivots.RemoveAt(i);
                }
                Console.WriteLine("All existing pivot tables have been removed.");
            }
            else
            {
                Console.WriteLine("No existing pivot tables found.");
            }

            // ------------------------------------------------------------
            // 2. Add a new pivot table
            // ------------------------------------------------------------
            // Prepare some sample data in the worksheet if the file is empty.
            // This ensures the demo works even with a blank input file.
            // Data range: A1:C6
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Product");
            worksheet.Cells["C1"].PutValue("Sales");

            worksheet.Cells["A2"].PutValue("Fruit");
            worksheet.Cells["B2"].PutValue("Apple");
            worksheet.Cells["C2"].PutValue(120);

            worksheet.Cells["A3"].PutValue("Fruit");
            worksheet.Cells["B3"].PutValue("Banana");
            worksheet.Cells["C3"].PutValue(80);

            worksheet.Cells["A4"].PutValue("Vegetable");
            worksheet.Cells["B4"].PutValue("Carrot");
            worksheet.Cells["C4"].PutValue(60);

            worksheet.Cells["A5"].PutValue("Vegetable");
            worksheet.Cells["B5"].PutValue("Broccoli");
            worksheet.Cells["C5"].PutValue(90);

            worksheet.Cells["A6"].PutValue("Fruit");
            worksheet.Cells["B6"].PutValue("Orange");
            worksheet.Cells["C6"].PutValue(70);

            // Define the source data range (including headers)
            string sourceData = $"='{worksheet.Name}'!A1:C6";

            // Destination cell for the pivot table
            string destinationCell = "E3";

            // Name of the new pivot table
            string pivotName = "SalesPivot";

            // Add the pivot table
            int pivotIndex = pivots.Add(sourceData, destinationCell, pivotName);
            PivotTable pivotTable = pivots[pivotIndex];
            Console.WriteLine($"Added new pivot table '{pivotTable.Name}' at {destinationCell}");

            // ------------------------------------------------------------
            // 3. Configure the pivot table fields
            // ------------------------------------------------------------
            // Row field: Category (column 0)
            pivotTable.AddFieldToArea(PivotFieldType.Row, 0);

            // Column field: Product (column 1)
            pivotTable.AddFieldToArea(PivotFieldType.Column, 1);

            // Data field: Sales (column 2) – default aggregation is Sum
            pivotTable.AddFieldToArea(PivotFieldType.Data, 2);

            // Optional: set a custom name for the data field
            pivotTable.DataFields[0].Name = "Total Sales";

            // Refresh and calculate the pivot table
            pivotTable.RefreshData();
            pivotTable.CalculateData();

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
