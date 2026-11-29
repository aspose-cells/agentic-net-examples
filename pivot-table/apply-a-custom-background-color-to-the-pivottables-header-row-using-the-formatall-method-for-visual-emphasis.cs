// Title: Applying a LightCoral background to a PivotTable header row with FormatAll in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set background color for pivot table header row | Use FormatAll to style an entire pivot table in a .NET Excel workbook | Apply solid fill color to pivot table headers using Aspose.Cells | C# example for coloring pivot table header with Aspose.Cells | Change pivot table header background in Excel via Aspose.Cells API
// Tags: pivot table header background formatting Aspose.Cells | FormatAll method apply style C# | custom solid fill color Excel pivot Aspose | Aspose.Cells workbook style creation C# | style entire pivot table .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using System.Drawing;

namespace PivotTableHeaderFormatting
{
    // The example creates a workbook, fills it with sample data, adds a pivot table, defines a style with a LightCoral solid background, applies the style to the whole pivot table (including the header row) using the FormatAll method, and saves the result as PivotHeaderFormatted.xlsx.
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

                // Populate sample data for the pivot table
                cells["A1"].Value = "Category";
                cells["B1"].Value = "Year";
                cells["C1"].Value = "Sales";

                string[] categories = { "Fruit", "Vegetable", "Beverage" };
                int[] years = { 2020, 2021, 2022 };
                Random rnd = new Random();

                int currentRow = 2; // start from row 2 (index 1)
                foreach (string cat in categories)
                {
                    foreach (int yr in years)
                    {
                        cells[currentRow, 0].Value = cat;
                        cells[currentRow, 1].Value = yr;
                        cells[currentRow, 2].Value = rnd.Next(50, 200);
                        currentRow++;
                    }
                }

                // Add a pivot table based on the data range
                PivotTableCollection pivotTables = sheet.PivotTables;
                int pivotIndex = pivotTables.Add("=Sheet1!A1:C10", "E3", "SalesPivot");
                PivotTable pivot = pivotTables[pivotIndex];

                // Configure the pivot fields
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Year");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh and calculate the pivot data
                pivot.RefreshData();
                pivot.CalculateData();

                // Create a style that sets a custom background color
                Style headerStyle = workbook.CreateStyle();
                headerStyle.ForegroundColor = Color.LightCoral; // custom background color
                headerStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the entire pivot table using FormatAll.
                // The header row will inherit this background color, providing visual emphasis.
                pivot.FormatAll(headerStyle);

                // Save the workbook to disk
                string outputFile = "PivotHeaderFormatted.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
