// Title: Apply a light‑blue fill and black font to pivot table header cells using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set background color of pivot table row header | format pivot column header font color with Aspose.Cells .NET | apply custom style to pivot field names in generated Excel workbook | change pivot table header cell style to light blue and black text in C# | retrieve and style pivot header cell by display name using Aspose.Cells
// Tags: pivot table header styling Aspose.Cells | set pivot field background color C# | apply custom style to pivot display name | Aspose.Cells format pivot header cell | light blue fill pivot header Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotHeaderFormattingDemo
{
    // The example creates a workbook, adds sample data, builds a pivot table, and then defines a style with a light‑blue fill, solid pattern, and black bold font. It locates each pivot field header cell (row, column, and data) by its display name and applies the style, finally saving the file as PivotHeaderFormatted.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // 1. Populate sample data for the pivot table
            // ------------------------------------------------------------
            // Header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Data rows
            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
            int[] years = { 2020, 2021, 2020, 2021, 2022, 2022 };
            double[] amounts = { 120, 150, 80, 95, 200, 110 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (A2)
                cells[$"A{row}"].PutValue(categories[i]);
                cells[$"B{row}"].PutValue(years[i]);
                cells[$"C{row}"].PutValue(amounts[i]);
            }

            // ------------------------------------------------------------
            // 2. Create a pivot table based on the data range
            // ------------------------------------------------------------
            // Define the source range (including headers)
            string sourceRange = "A1:C7";
            // Destination top‑left cell for the pivot table
            string destination = "E3";

            // Add the pivot table to the worksheet
            int pivotIndex = sheet.PivotTables.Add(sourceRange, destination, "DemoPivot");
            PivotTable pivot = sheet.PivotTables[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Amount");

            // Refresh and calculate the pivot table so that it is fully built
            pivot.RefreshData();
            pivot.CalculateData();

            // ------------------------------------------------------------
            // 3. Apply light blue fill and black font color to the header cell(s)
            // ------------------------------------------------------------
            // The header cells are the cells that display the field names.
            // We can retrieve each header cell by its display name.
            // For demonstration, we will format the Row field header and the Column field header.

            // Create a style with the desired formatting
            Style headerStyle = workbook.CreateStyle();
            headerStyle.ForegroundColor = Color.LightBlue;          // Light blue fill
            headerStyle.Pattern = BackgroundType.Solid;            // Apply the fill
            headerStyle.Font.Color = Color.Black;                  // Black font
            headerStyle.Font.IsBold = true;                        // Optional: make it bold

            // Helper method to format a header cell given its display name
            void FormatHeaderByDisplayName(string displayName)
            {
                Cell headerCell = pivot.GetCellByDisplayName(displayName);
                if (headerCell != null)
                {
                    headerCell.SetStyle(headerStyle);
                }
                else
                {
                    Console.WriteLine($"Header cell with display name \"{displayName}\" not found.");
                }
            }

            // Format Row field header
            string rowHeaderName = pivot.RowFields[0].DisplayName; // "Category"
            FormatHeaderByDisplayName(rowHeaderName);

            // Format Column field header
            string columnHeaderName = pivot.ColumnFields[0].DisplayName; // "Year"
            FormatHeaderByDisplayName(columnHeaderName);

            // Optionally format the Data field header as well
            string dataHeaderName = pivot.DataFields[0].DisplayName; // "Sum of Amount" (default)
            FormatHeaderByDisplayName(dataHeaderName);

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            string outputPath = "PivotHeaderFormatted.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
    }
}
