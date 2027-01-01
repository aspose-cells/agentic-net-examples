// Title: Remove a specific pivot table by its zero‑based index using Worksheet.PivotTables.RemoveAt in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove pivot table by index | Worksheet.PivotTables.RemoveAt example in .NET | delete pivot table after creation with Aspose.Cells | programmatically remove Excel pivot table using Aspose.Cells | how to obtain pivot table index and delete it in C#
// Tags: remove pivot table Aspose.Cells .NET | Worksheet.PivotTables.RemoveAt usage | delete Excel pivot table by index C# | Aspose.Cells pivot table management | zero‑based pivot table index removal

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

// The sample creates a workbook, adds a pivot table named "SalesPivot" on a data range, configures its fields, and then deletes the pivot table by calling Worksheet.PivotTables.RemoveAt with the zero‑based index returned from the Add method, finally saving the file as PivotTableRemoved.xlsx.
class Program
{
    static void Main(string[] args)
    {
        // Path for the output workbook
        string outputPath = "PivotTableRemoved.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // 2. Populate sample data for the pivot table
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Product");
            sheet.Cells["C1"].PutValue("Quantity");
            sheet.Cells["D1"].PutValue("Price");

            sheet.Cells["A2"].PutValue("Fruit");
            sheet.Cells["B2"].PutValue("Apple");
            sheet.Cells["C2"].PutValue(120);
            sheet.Cells["D2"].PutValue(0.5);

            sheet.Cells["A3"].PutValue("Fruit");
            sheet.Cells["B3"].PutValue("Banana");
            sheet.Cells["C3"].PutValue(150);
            sheet.Cells["D3"].PutValue(0.3);

            sheet.Cells["A4"].PutValue("Vegetable");
            sheet.Cells["B4"].PutValue("Carrot");
            sheet.Cells["C4"].PutValue(200);
            sheet.Cells["D4"].PutValue(0.2);

            sheet.Cells["A5"].PutValue("Vegetable");
            sheet.Cells["B5"].PutValue("Tomato");
            sheet.Cells["C5"].PutValue(180);
            sheet.Cells["D5"].PutValue(0.4);

            // 3. Define the source range for the pivot table (including headers)
            string sourceRange = "A1:D5";

            // 4. Add a pivot table to the worksheet
            string destinationCell = "F2";
            string pivotName = "SalesPivot";

            // Add returns the zero‑based index of the newly created pivot table
            int pivotIndex = sheet.PivotTables.Add(sourceRange, destinationCell, pivotName);
            Console.WriteLine($"Pivot table added at index {pivotIndex}.");

            // 5. Configure the pivot table (add fields) to demonstrate it works
            PivotTable pivot = sheet.PivotTables[pivotIndex];
            pivot.AddFieldToArea(PivotFieldType.Row, 0);      // Row field: Category
            pivot.AddFieldToArea(PivotFieldType.Column, 1);   // Column field: Product
            pivot.AddFieldToArea(PivotFieldType.Data, 2);     // Data field: Quantity (sum)
            pivot.AddFieldToArea(PivotFieldType.Data, 3);     // Data field: Price (average)

            // The default summary type for the second data field is Sum.
            // If a different summary type is required, set it using the Function property.
            // Example (commented out because the enum may vary across versions):
            // pivot.DataFields[1].Function = PivotSummaryType.Average;

            // Refresh the pivot cache and calculate the pivot data
            pivot.PivotCache.Refresh();
            pivot.CalculateData();

            // 6. Delete the pivot table using its zero‑based index
            if (sheet.PivotTables.Count > pivotIndex)
            {
                sheet.PivotTables.RemoveAt(pivotIndex);
                Console.WriteLine($"Pivot table at index {pivotIndex} has been removed.");
            }
            else
            {
                Console.WriteLine($"No pivot table found at index {pivotIndex} to remove.");
            }

            // 7. Save the workbook to verify the pivot table is gone
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
