// Title: Disable row grand totals in an Aspose.Cells pivot table with C#
// Common Searches: Aspose.Cells C# hide row grand total in pivot table | How to turn off row grand totals when creating a pivot with Aspose.Cells | Remove row grand total from Excel pivot using Aspose.Cells API in .NET | C# code sample for disabling row grand totals in Aspose.Cells pivot | Set RowGrand = false in Aspose.Cells pivot table example
// Tags: Aspose.Cells pivot RowGrand property | disable row grand totals Aspose.Cells | C# hide pivot row totals Excel | Excel pivot table grand total removal Aspose.Cells | programmatic pivot configuration Aspose.Cells .NET | Excel workbook pivot without row totals C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace DisableRowGrandTotals
{
    // The example creates a new workbook, populates it with sample sales data, adds a pivot table on the range A1:D9, places Category and SubCategory in rows, Year in columns, and Amount as data. It then sets the pivot's RowGrand property to false to hide row grand totals, refreshes and calculates the pivot, and saves the workbook as PivotWithoutRowGrandTotals.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data for the pivot table
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("SubCategory");
            cells["C1"].PutValue("Year");
            cells["D1"].PutValue("Amount");

            // Data rows
            string[,] data = new string[,]
            {
                { "Fruit", "Apple",  "2020", "120" },
                { "Fruit", "Banana", "2020", "80"  },
                { "Fruit", "Apple",  "2021", "150" },
                { "Fruit", "Banana", "2021", "90"  },
                { "Vegetable", "Carrot", "2020", "60" },
                { "Vegetable", "Carrot", "2021", "70" },
                { "Vegetable", "Pepper", "2020", "55" },
                { "Vegetable", "Pepper", "2021", "65" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                int row = i + 2; // start from row 2 (A2)
                cells[$"A{row}"].PutValue(data[i, 0]);
                cells[$"B{row}"].PutValue(data[i, 1]);
                cells[$"C{row}"].PutValue(int.Parse(data[i, 2]));
                cells[$"D{row}"].PutValue(double.Parse(data[i, 3]));
            }

            // Add a pivot table based on the data range
            // Data range: A1:D9 (including header)
            // Destination top‑left cell: G3
            PivotTableCollection pivots = sheet.PivotTables;
            int pivotIndex = pivots.Add("=Sheet1!A1:D9", "G3", "SalesPivot");
            PivotTable pivot = pivots[pivotIndex];

            // Configure fields
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Row, "SubCategory");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Disable row grand totals
            // The RowGrand property controls the visibility of row grand totals.
            // Setting it to false removes the grand total row from the report.
            pivot.RowGrand = false;

            // Optional: you can also disable column grand totals if desired
            // pivot.ColumnGrand = false; // (obsolete but still functional)

            // Refresh and calculate the pivot data
            pivot.RefreshData();
            pivot.CalculateData();

            // Save the workbook
            string outputPath = "PivotWithoutRowGrandTotals.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Pivot table created and saved to '{outputPath}'. Row grand totals are disabled.");
        }
    }
}
