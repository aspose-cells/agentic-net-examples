// Title: Add a slicer to a ListObject table and retrieve its index for further manipulation using Aspose.Cells for .NET (C#)
// Common Searches: how to add a slicer to a ListObject table in Aspose.Cells C# and get its index | retrieve slicer identifier after creating it with Aspose.Cells .NET | change slicer style and dimensions using slicer index in Aspose.Cells C# | example of linking a slicer to a specific table column with Aspose.Cells for .NET | programmatically set number of columns for a slicer in Aspose.Cells workbook
// Tags: create slicer for ListObject Aspose.Cells | get slicer index after creation Aspose.Cells | set slicer style by index Aspose.Cells | adjust slicer column count and size Aspose.Cells | associate slicer with table column Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;
using Aspose.Cells.Tables;

namespace AsposeCellsSlicerDemo
{
    // The sample creates a workbook, defines sample data, converts the range into a ListObject table, adds a slicer linked to the first column, captures the returned slicer index, retrieves the slicer via that index, displays its properties, then modifies its style, column count, width, and height before saving the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Populate sample data that will be used for the slicer
                // Header row
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Amount");

                // Data rows
                worksheet.Cells["A2"].PutValue("Fruit");
                worksheet.Cells["B2"].PutValue(120);
                worksheet.Cells["A3"].PutValue("Vegetable");
                worksheet.Cells["B3"].PutValue(80);
                worksheet.Cells["A4"].PutValue("Fruit");
                worksheet.Cells["B4"].PutValue(150);
                worksheet.Cells["A5"].PutValue("Grain");
                worksheet.Cells["B5"].PutValue(60);
                worksheet.Cells["A6"].PutValue("Vegetable");
                worksheet.Cells["B6"].PutValue(90);

                // 3. Convert the range into a table (ListObject)
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, 5, 1, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // 4. Add a slicer that is linked to the first column of the table
                // Overload: Add(ListObject table, int columnIndex, string upperLeftCell)
                int slicerIndex = worksheet.Slicers.Add(table, 0, "D2");
                // The returned integer is the identifier (index) of the newly created slicer
                Console.WriteLine($"Slicer created with identifier (index): {slicerIndex}");

                // 5. Retrieve the slicer object using the identifier
                Slicer slicer = worksheet.Slicers[slicerIndex];

                // 6. Display some properties of the slicer
                Console.WriteLine($"Slicer Name: {slicer.Name}");
                Console.WriteLine($"Slicer Caption: {slicer.Caption}");
                Console.WriteLine($"Slicer Position (Top, Left): ({slicer.TopPixel}, {slicer.LeftPixel})");

                // 7. Use the identifier in a subsequent API call – for example, change its style
                worksheet.Slicers[slicerIndex].StyleType = SlicerStyleType.SlicerStyleDark2;
                worksheet.Slicers[slicerIndex].NumberOfColumns = 2;
                worksheet.Slicers[slicerIndex].Width = 200;
                worksheet.Slicers[slicerIndex].Height = 120;

                // 8. Save the workbook to verify the slicer appears correctly
                string outputPath = "SlicerDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
