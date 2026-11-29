// Title: How to add a custom hover tooltip to an Excel PivotTable using Aspose.Cells in C#
// Common Searches: how to set a hover tooltip for a pivot table with Aspose.Cells C# | Aspose.Cells example for assigning AltTextDescription to a PivotTable | C# code to display custom tooltip when hovering over an Excel pivot table | setting pivot table description property in Aspose.Cells .NET | sample program to create a pivot table with tooltip using Aspose.Cells
// Tags: pivot table AltTextDescription Aspose.Cells | custom tooltip Excel pivot table C# | Aspose.Cells set pivot table description | C# create pivot table with hover text | Aspose.Cells workbook save with tooltip

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTooltipDemo
{
    // The example creates a new workbook, fills it with sample sales data, adds a PivotTable, sets a custom hover tooltip by assigning the AltTextDescription property, and saves the file as PivotTooltipDemo.xlsx.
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
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Product");
                cells["C1"].PutValue("Sales");

                cells["A2"].PutValue("Electronics");
                cells["B2"].PutValue("Laptop");
                cells["C2"].PutValue(1200);

                cells["A3"].PutValue("Electronics");
                cells["B3"].PutValue("Phone");
                cells["C3"].PutValue(800);

                cells["A4"].PutValue("Furniture");
                cells["B4"].PutValue("Chair");
                cells["C4"].PutValue(150);

                cells["A5"].PutValue("Furniture");
                cells["B5"].PutValue("Table");
                cells["C5"].PutValue(300);

                // Add a pivot table
                PivotTableCollection pivots = sheet.PivotTables;
                int pivotIndex = pivots.Add("=Sheet1!A1:C5", "E1", "SalesPivot");
                PivotTable pivot = pivots[pivotIndex];

                // Add fields to the pivot table
                pivot.AddFieldToArea(PivotFieldType.Row, "Category");
                pivot.AddFieldToArea(PivotFieldType.Column, "Product");
                pivot.AddFieldToArea(PivotFieldType.Data, "Sales");

                // Refresh and calculate the pivot data
                pivot.RefreshData();   // Obsolete but still functional
                pivot.CalculateData();

                // Set a custom tooltip for the entire pivot table
                // AltTextDescription is displayed as a tooltip in Excel
                pivot.AltTextDescription = "Pivot Table showing sales by category and product.";

                // Save the workbook
                string outputPath = "PivotTooltipDemo.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file in Excel and hover over the pivot table to see the custom tooltip.");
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
