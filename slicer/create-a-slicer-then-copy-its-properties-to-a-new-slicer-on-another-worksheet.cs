// Title: Copy slicer formatting and layout to another worksheet with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy slicer properties to a slicer on a different worksheet | duplicate slicer style and position in another sheet using Aspose.Cells for .NET | transfer slicer caption, size, and style between worksheets with Aspose.Cells | create slicer linked to a table and clone its settings in C# | programmatically copy slicer layout using Aspose.Cells
// Tags: slicer property cloning Aspose.Cells C# | slicer layout duplication across worksheets | Aspose.Cells copy slicer style | transfer slicer dimensions .NET | duplicate slicer caption Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Tables;

namespace SlicerCopyDemo
{
    // The example creates a workbook, adds sample data and a table on the first sheet, inserts a slicer linked to the table's first column, configures its caption, column count, style, and pixel dimensions, then creates a second worksheet, adds another slicer linked to the same table, copies all configured properties from the first slicer to the second, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // ------------------------------
                // Worksheet 1 – source data & slicer
                // ------------------------------
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "SourceData";

                // Populate sample data for a table (A1:B6)
                sheet1.Cells["A1"].PutValue("Category");
                sheet1.Cells["B1"].PutValue("Amount");
                sheet1.Cells["A2"].PutValue("Fruit");
                sheet1.Cells["B2"].PutValue(120);
                sheet1.Cells["A3"].PutValue("Vegetable");
                sheet1.Cells["B3"].PutValue(80);
                sheet1.Cells["A4"].PutValue("Fruit");
                sheet1.Cells["B4"].PutValue(150);
                sheet1.Cells["A5"].PutValue("Vegetable");
                sheet1.Cells["B5"].PutValue(60);
                sheet1.Cells["A6"].PutValue("Fruit");
                sheet1.Cells["B6"].PutValue(200);

                // Add a table covering the data range
                int tableIndex = sheet1.ListObjects.Add(0, 0, 5, 1, true);
                ListObject table = sheet1.ListObjects[tableIndex];

                // Add a slicer linked to the first column (Category) of the table
                // Place it at row 1, column 3 (C1)
                int slicerIndex1 = sheet1.Slicers.Add(table, table.ListColumns[0], 1, 3);
                Slicer slicer1 = sheet1.Slicers[slicerIndex1];

                // Configure slicer properties
                slicer1.Caption = "Category Filter";
                slicer1.NumberOfColumns = 2;
                slicer1.StyleType = SlicerStyleType.SlicerStyleDark2;
                slicer1.TopPixel = 30;      // Position from top (pixels)
                slicer1.LeftPixel = 250;    // Position from left (pixels)
                slicer1.WidthPixel = 200;   // Width (pixels)
                slicer1.HeightPixel = 120;  // Height (pixels)

                // ------------------------------
                // Worksheet 2 – destination slicer
                // ------------------------------
                Worksheet sheet2 = workbook.Worksheets.Add("CopyTarget");

                // Add a second slicer on the second worksheet linked to the same table
                int slicerIndex2 = sheet2.Slicers.Add(table, table.ListColumns[0], 1, 3);
                Slicer slicer2 = sheet2.Slicers[slicerIndex2];

                // Copy properties from slicer1 to slicer2
                slicer2.Caption = slicer1.Caption;
                slicer2.NumberOfColumns = slicer1.NumberOfColumns;
                slicer2.StyleType = slicer1.StyleType;
                slicer2.TopPixel = slicer1.TopPixel;
                slicer2.LeftPixel = slicer1.LeftPixel;
                slicer2.WidthPixel = slicer1.WidthPixel;
                slicer2.HeightPixel = slicer1.HeightPixel;

                // Save the workbook
                string outputPath = "SlicerCopyResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Slicer properties have been copied from the first slicer to the second slicer.");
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
