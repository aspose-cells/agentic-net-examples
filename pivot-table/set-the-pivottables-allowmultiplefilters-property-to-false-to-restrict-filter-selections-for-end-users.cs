using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data for the pivot table
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Region");
            cells["C1"].PutValue("Sales");

            // Sample rows
            var data = new object[,]
            {
                { "Fruit",     "North", 120 },
                { "Fruit",     "South", 150 },
                { "Vegetable", "North",  80 },
                { "Vegetable", "South",  90 },
                { "Fruit",     "North", 130 },
                { "Vegetable", "South", 110 }
            };

            for (int r = 0; r < data.GetLength(0); r++)
            {
                cells[r + 1, 0].PutValue(data[r, 0]);
                cells[r + 1, 1].PutValue(data[r, 1]);
                cells[r + 1, 2].PutValue(Convert.ToDouble(data[r, 2]));
            }

            // Add a pivot table based on the data range
            int pivotIndex = sheet.PivotTables.Add("=Sheet1!A1:C7", "E3", "SalesPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Region");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Restrict users to a single filter per field
            pivot.AllowMultipleFiltersPerField = false;

            // Refresh and calculate the pivot table data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotAllowMultipleFiltersFalse.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}