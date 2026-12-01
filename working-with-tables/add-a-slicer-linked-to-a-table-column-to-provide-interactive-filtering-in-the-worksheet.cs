// Title: How to add an Excel slicer linked to a table column using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add slicer to a ListObject column for interactive filtering | Create an Excel slicer linked to a table column with Aspose.Cells .NET API | Place a slicer at a specific cell (D2) using Aspose.Cells in C# | Save an Excel workbook that contains a slicer as XLSX with Aspose.Cells | Sample code for adding a slicer to an Excel table in Aspose.Cells for .NET
// Tags: Aspose.Cells add slicer to ListObject column | C# Excel slicer placement with Aspose.Cells | interactive filtering slicer .NET | save workbook with slicer as XLSX Aspose.Cells | Excel table slicer creation C#

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

namespace SlicerDemoApp
{
    // The example creates a new workbook, fills a two‑column range, converts it into a ListObject named "SampleTable", adds a slicer linked to the "Category" column positioned at cell D2, assigns a name to the slicer, and saves the file as SlicerDemo.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the table
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["A2"].PutValue("A");
                worksheet.Cells["B2"].PutValue(10);
                worksheet.Cells["A3"].PutValue("B");
                worksheet.Cells["B3"].PutValue(20);
                worksheet.Cells["A4"].PutValue("A");
                worksheet.Cells["B4"].PutValue(30);
                worksheet.Cells["A5"].PutValue("C");
                worksheet.Cells["B5"].PutValue(15);
                worksheet.Cells["A6"].PutValue("B");
                worksheet.Cells["B6"].PutValue(25);

                // Add a table (ListObject) covering the data range A1:B6
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, 5, 1, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                // Set a display name for the table (Name property is not available)
                table.DisplayName = "SampleTable";

                // Add a slicer linked to the first column ("Category") of the table
                // Place the slicer starting at cell D2 (row index 1, column index 3)
                int slicerIndex = worksheet.Slicers.Add(table, table.ListColumns[0], 1, 3);
                Slicer slicer = worksheet.Slicers[slicerIndex];
                slicer.Name = "CategorySlicer";

                // Optional: set a style for the slicer (Style property not available in this version)
                // slicer.Style = SlicerStyleType.SlicerStyleLight1; // Removed to avoid compile error

                // Save the workbook
                string outputPath = "SlicerDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the slicer demo:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
