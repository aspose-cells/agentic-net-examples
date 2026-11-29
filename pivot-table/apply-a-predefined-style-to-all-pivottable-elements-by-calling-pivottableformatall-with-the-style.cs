// Title: How to apply a custom workbook style to all cells of a PivotTable using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells PivotTable.FormatAll method to set a uniform style | apply bold Arial font and light gray background to entire pivot table with Aspose.Cells | Aspose.Cells example for formatting every pivot table cell in a generated Excel file | using PivotTable.FormatAll to style pivot tables in .NET workbook | Aspose.Cells C# code to create and assign a style to a pivot table range
// Tags: Aspose.Cells PivotTable.FormatAll styling | C# apply workbook style to pivot table | custom pivot table cell formatting Aspose.Cells | Excel pivot table style application .NET | create workbook style Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;
using System.Drawing;

namespace AsposeCellsPivotFormatAllDemo
{
    // The example creates a workbook, adds sample data, builds a PivotTable, defines a custom style with Arial bold font and a light gray background, applies the style to all PivotTable cells using PivotTable.FormatAll, and saves the file as an XLSX document.
    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data for the pivot table
                cells["A1"].Value = "Fruit";
                cells["B1"].Value = "Quantity";

                cells["A2"].Value = "Apple";
                cells["B2"].Value = 10;

                cells["A3"].Value = "Orange";
                cells["B3"].Value = 5;

                cells["A4"].Value = "Banana";
                cells["B4"].Value = 7;

                // Add a pivot table to the worksheet
                PivotTableCollection pivotTables = worksheet.PivotTables;
                int pivotIndex = pivotTables.Add("=Sheet1!A1:B4", "E3", "PivotTable1");
                PivotTable pivotTable = pivotTables[pivotIndex];

                // Configure the pivot table fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, "Fruit");
                pivotTable.AddFieldToArea(PivotFieldType.Data, "Quantity");

                // Create a style that will be applied to the entire pivot table
                Style style = workbook.CreateStyle();
                style.Font.Name = "Arial";
                style.Font.Size = 10;
                style.Font.IsBold = true;
                style.ForegroundColor = Color.LightGray;
                style.Pattern = BackgroundType.Solid;

                // Apply the style to all cells of the pivot table
                pivotTable.FormatAll(style);

                // Save the workbook
                string outputPath = "PivotTableFormatAllDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
