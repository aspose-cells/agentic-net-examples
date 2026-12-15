// Title: Apply a custom style to all cells of a PivotTable using Aspose.Cells for .NET PivotTable.FormatAll
// Common Searches: Aspose.Cells C# example to format an entire pivot table with a single style | How to use PivotTable.FormatAll to set font and background for a pivot table in .NET | Programmatically apply bold Arial font and light gray background to a pivot table with Aspose.Cells | Create a Style object and assign it to a PivotTable in C# using Aspose.Cells | Save a pivot table formatted with a custom style as an XLSX file in Aspose.Cells
// Tags: PivotTable.FormatAll styling Aspose.Cells | custom style for whole pivot table C# | Aspose.Cells create Style object .NET | apply font and background to pivot table | save formatted pivot table as XLSX Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotTableFormatAllDemo
{
    // Demonstrates creating a workbook, adding sample data, building a pivot table, defining a custom Style (Arial 11 bold with light‑gray fill), applying the style to every pivot table cell via PivotTable.FormatAll, and saving the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data for the pivot table
                // Header row
                cells["A1"].Value = "Fruit";
                cells["B1"].Value = "Quantity";

                // Data rows
                cells["A2"].Value = "Apple";
                cells["B2"].Value = 10;

                cells["A3"].Value = "Orange";
                cells["B3"].Value = 5;

                cells["A4"].Value = "Banana";
                cells["B4"].Value = 7;

                cells["A5"].Value = "Apple";
                cells["B5"].Value = 12;

                cells["A6"].Value = "Orange";
                cells["B6"].Value = 8;

                // Create a pivot table based on the data range A1:B6
                PivotTableCollection pivotTables = worksheet.PivotTables;
                int pivotIndex = pivotTables.Add("=Sheet1!A1:B6", "E3", "FruitPivot");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Add fields to the pivot table
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Refresh and calculate data to populate the pivot table
                pivotTable.RefreshData();
                pivotTable.CalculateData();

                // Create a style to apply to the entire pivot table
                Style style = workbook.CreateStyle();
                style.Font.Name = "Arial";
                style.Font.Size = 11;
                style.Font.IsBold = true;
                style.ForegroundColor = Color.LightGray;
                style.Pattern = BackgroundType.Solid;

                // Apply the style to all cells of the pivot table
                pivotTable.FormatAll(style);

                // Save the workbook
                string outputPath = "PivotTableFormatAllDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Pivot table formatted successfully. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating or formatting the pivot table:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
