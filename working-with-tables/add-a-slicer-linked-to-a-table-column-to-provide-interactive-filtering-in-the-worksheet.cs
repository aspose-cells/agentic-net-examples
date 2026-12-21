// Title: Create an Excel slicer linked to a table column using Aspose.Cells for .NET (C#)
// Common Searches: how to add a slicer to an Excel table programmatically with Aspose.Cells C# | Aspose.Cells C# example for linking a slicer to a ListObject column | set slicer position and style in a workbook using Aspose.Cells for .NET | save an Excel file with a slicer using Aspose.Cells C# | interactive filtering in Excel tables with Aspose.Cells slicer API
// Tags: Aspose.Cells create slicer for ListObject column | C# add slicer to Excel table programmatically | set slicer visual style Aspose.Cells | position slicer on worksheet Aspose.Cells | save workbook with slicer to XLSX using Aspose.Cells | interactive Excel filtering with slicer API

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using Aspose.Cells.Slicers;

// Demonstrates how to create a new workbook, define a ListObject table, insert a slicer linked to the table's first column, optionally apply a visual style, position the slicer on the worksheet, and save the file as an XLSX using Aspose.Cells for .NET (C#).
class Program
{
    static void Main()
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
            worksheet.Cells["B5"].PutValue(40);

            // Add a table (ListObject) that covers the data range A1:B5
            // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
            int tableIndex = worksheet.ListObjects.Add(0, 0, 4, 1, true);
            ListObject table = worksheet.ListObjects[tableIndex];

            // Add a slicer linked to the first column ("Category") of the table
            // Parameters: table, column, firstRow (zero‑based), firstColumn (zero‑based)
            int slicerIndex = worksheet.Slicers.Add(table, table.ListColumns[0], 1, 3);
            Slicer slicer = worksheet.Slicers[slicerIndex];

            // Optional: set a visual style for the slicer (if supported by the library version)
            // slicer.Style = SlicerStyleType.SlicerStyleLight1; // Uncomment if the Style property exists

            // Save the workbook to a file
            string outputPath = "SlicerTableDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook with slicer saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
