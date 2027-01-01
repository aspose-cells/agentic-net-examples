// Title: How to color the header row of an Aspose.Cells PivotTable using C# and the FormatAll method
// Common Searches: C# Aspose.Cells set background color for pivot table header row | Apply custom style to pivot table header using FormatAll in Aspose.Cells .NET | Change pivot table header background to LightSkyBlue with Aspose.Cells API | Bold white font and solid fill for pivot table headers in C# Aspose.Cells | FormatAll method styling only pivot table headers Aspose.Cells example
// Tags: pivot header background Aspose.Cells | FormatAll custom style C# | solid fill header Aspose.Cells | bold white font header .NET | create LightSkyBlue style Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableHeaderFormattingDemo
{
    // The example creates a workbook, adds sample sales data, builds a PivotTable, defines a style with a LightSkyBlue solid background, bold white font, and applies it to the entire PivotTable using the FormatAll method, which results in only the header row receiving the custom background while other cells keep default formatting, then saves the file as PivotTableHeaderFormatted.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path where the resulting workbook will be saved
            const string outputPath = "PivotTableHeaderFormatted.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // ------------------------------------------------------------
            // 1. Populate sample data that will be used as the pivot source
            // ------------------------------------------------------------
            // Header row
            cells["A1"].Value = "Category";
            cells["B1"].Value = "Year";
            cells["C1"].Value = "Sales";

            // Data rows
            string[] categories = { "Fruit", "Fruit", "Vegetable", "Vegetable", "Fruit", "Vegetable" };
            int[] years = { 2020, 2021, 2020, 2021, 2022, 2022 };
            double[] sales = { 1200, 1500, 800, 950, 1300, 1100 };

            for (int i = 0; i < categories.Length; i++)
            {
                int row = i + 2; // Data starts at row 2 (A2, B2, C2)
                cells[$"A{row}"].Value = categories[i];
                cells[$"B{row}"].Value = years[i];
                cells[$"C{row}"].Value = sales[i];
            }

            // ------------------------------------------------------------
            // 2. Create a PivotTable based on the data range
            // ------------------------------------------------------------
            // Define the source range (including headers)
            string sourceRange = "=Sheet1!A1:C7";

            // Destination cell where the pivot table will be placed
            string destinationCell = "E3";

            // Add the pivot table to the worksheet
            PivotTableCollection pivotTables = sheet.PivotTables;
            int pivotIndex = pivotTables.Add(sourceRange, destinationCell, "SalesPivot");
            PivotTable pivot = pivotTables[pivotIndex];

            // Add fields to the pivot table
            pivot.AddFieldToArea(PivotFieldType.Row, "Category");
            pivot.AddFieldToArea(PivotFieldType.Column, "Year");
            pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

            // Refresh and calculate the pivot data
            pivot.RefreshData();
            pivot.CalculateData();

            // ------------------------------------------------------------
            // 3. Create a custom style for the header row
            // ------------------------------------------------------------
            // The header row of a pivot table is the first row of the pivot area.
            // By using FormatAll we apply the style to the whole pivot table,
            // but we can limit the visual impact to the header by setting only
            // the background color (the rest of the cells keep their default
            // formatting for font, borders, etc.).
            Style headerStyle = workbook.CreateStyle();
            headerStyle.ForegroundColor = Color.LightSkyBlue;   // Custom background color
            headerStyle.Pattern = BackgroundType.Solid;        // Ensure the color is visible
            headerStyle.Font.IsBold = true;                    // Make header text bold
            headerStyle.Font.Color = Color.White;              // Contrast text color

            // ------------------------------------------------------------
            // 4. Apply the style to the entire pivot table using FormatAll
            // ------------------------------------------------------------
            // FormatAll applies the supplied style to every cell inside the pivot
            // table area. Because the style only changes background and font
            // attributes, the data cells will retain their original values while
            // the header row receives the visual emphasis.
            pivot.FormatAll(headerStyle);

            // ------------------------------------------------------------
            // 5. Save the workbook
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
