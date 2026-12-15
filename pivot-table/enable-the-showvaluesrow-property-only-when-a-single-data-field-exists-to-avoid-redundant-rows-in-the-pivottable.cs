// Title: Enable ShowValuesRow only when a single data field exists in an Aspose.Cells PivotTable (C#)
// Common Searches: Aspose.Cells C# enable ShowValuesRow only for pivot tables with one data field | How to hide the extra Values row in an Aspose.Cells pivot table when multiple data fields are used | Conditional ShowValuesRow property based on DataFields count in Aspose.Cells for .NET | C# code to set ShowValuesRow true when pivot table has a single data field in Aspose.Cells | Avoid redundant Values row in Aspose.Cells pivot tables by checking DataFields collection
// Tags: Aspose.Cells pivot ShowValuesRow conditional | C# pivot table single data field configuration | Aspose.Cells hide redundant Values row | pivot table DataFields count check C# | set ShowValuesRow property Aspose.Cells | Aspose.Cells pivot table data field validation

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace ShowValuesRowDemo
{
    // The example creates a workbook, fills it with sample data, and adds a pivot table. It adds Category as a row field, SubCategory as a column field, and Quantity as a data field. Before refreshing the pivot, the code checks the number of data fields; if only one data field is present, ShowValuesRow is set to true to prevent an extra "Values" row, otherwise it remains false. The pivot is refreshed, calculated, and the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output file
            const string outputPath = "PivotTable_ShowValuesRowDemo.xlsx";

            // Create a new workbook
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // Populate sample data for the pivot table
            // ------------------------------------------------------------
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("SubCategory");
            cells["C1"].PutValue("Quantity");
            cells["D1"].PutValue("Price");

            // Data rows
            string[,] data = new string[,]
            {
                { "Fruit", "Apple",  "10", "1.20" },
                { "Fruit", "Banana", "15", "0.80" },
                { "Fruit", "Apple",  "5",  "1.20" },
                { "Vegetable", "Carrot", "20", "0.50" },
                { "Vegetable", "Broccoli", "12", "0.90" },
                { "Fruit", "Banana", "8",  "0.80" },
                { "Vegetable", "Carrot", "7",  "0.50" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                int row = i + 2; // Data starts at row 2 (A2)
                cells[$"A{row}"].PutValue(data[i, 0]);
                cells[$"B{row}"].PutValue(data[i, 1]);
                cells[$"C{row}"].PutValue(int.Parse(data[i, 2]));
                cells[$"D{row}"].PutValue(double.Parse(data[i, 3]));
            }

            // ------------------------------------------------------------
            // Create the pivot table
            // ------------------------------------------------------------
            // Define the source range (including headers)
            string sourceRange = "=Sheet1!A1:D7";

            // Destination top‑left cell for the pivot table
            string destination = "F3";

            // Add the pivot table to the worksheet
            int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "DemoPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // ------------------------------------------------------------
            // Configure the pivot table fields
            // ------------------------------------------------------------
            // Row field: Category
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");

            // Column field: SubCategory
            pivot.AddFieldToArea(PivotFieldType.Column, "SubCategory");

            // Data field 1: Quantity (Sum)
            pivot.AddFieldToArea(PivotFieldType.Data, "Quantity");

            // Uncomment the following line to add a second data field (Price)
            // pivot.AddFieldToArea(PivotFieldType.Data, "Price");

            // ------------------------------------------------------------
            // Enable ShowValuesRow only when a single data field exists
            // ------------------------------------------------------------
            // The DataFields collection contains all fields placed in the Data area.
            int dataFieldCount = pivot.DataFields.Count;

            if (dataFieldCount == 1)
            {
                // Only one data field – enable ShowValuesRow to avoid an extra "Values" row.
                pivot.ShowValuesRow = true;
                Console.WriteLine("ShowValuesRow enabled (single data field).");
            }
            else
            {
                // More than one data field – keep ShowValuesRow disabled to prevent redundant rows.
                pivot.ShowValuesRow = false;
                Console.WriteLine($"ShowValuesRow disabled (data fields count = {dataFieldCount}).");
            }

            // Refresh the pivot table to apply changes
            pivot.RefreshData();
            pivot.CalculateData();

            // ------------------------------------------------------------
            // Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
