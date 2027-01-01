// Title: Create an Excel table and define a named range for its header row using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create a ListObject and get a reference to only the header row | how to add a named range for an Excel table header using Aspose.Cells in .NET | C# code to generate a named range that points to a table's header row with Aspose.Cells | Aspose.Cells example for defining a named range for table headers in an XLSX workbook
// Tags: Aspose.Cells create ListObject header named range C# | Aspose.Cells define named range for Excel table header | Aspose.Cells C# generate header row reference | Aspose.Cells workbook named range for table header | Aspose.Cells programmatic table header range

using Aspose.Cells;
using Aspose.Cells.Tables;
using System;
using System.IO;

// Demonstrates how to build a new workbook, add a ListObject (Excel table) with a header row, construct a cell reference that covers only that header, create a named range pointing to the header, and save the file as Output.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook wb = new Workbook();

            // Access the first worksheet and give it a friendly name
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Data";

            // Define the size of the table (including the header row)
            int startRow = 0;          // Header row index
            int startColumn = 0;       // First column index
            int totalRows = 5;         // Header + 4 data rows
            int totalColumns = 3;      // Number of columns

            // Populate the worksheet with sample data (header + rows)
            string[,] sampleData = new string[,]
            {
                { "Product", "Quantity", "Price" },   // Header
                { "Apple",   "10",       "0.5" },
                { "Banana",  "20",       "0.3" },
                { "Orange",  "15",       "0.4" },
                { "Grape",   "12",       "0.6" }
            };

            for (int i = 0; i < totalRows; i++)
            {
                for (int j = 0; j < totalColumns; j++)
                {
                    ws.Cells[i, j].PutValue(sampleData[i, j]);
                }
            }

            // Create a table (ListObject) that includes the header row
            int tableIdx = ws.ListObjects.Add(startRow, startColumn, totalRows, totalColumns, true);
            ListObject table = ws.ListObjects[tableIdx];
            table.DisplayName = "ProductsTable";

            // Build a reference that points only to the header row of the table
            string headerStart = CellsHelper.CellIndexToName(startRow, startColumn);
            string headerEnd = CellsHelper.CellIndexToName(startRow, startColumn + totalColumns - 1);
            string headerRef = ws.Name + "!" + headerStart + ":" + headerEnd;

            // Create a named range that refers to the header row
            int nameIdx = wb.Worksheets.Names.Add("HeaderRow");
            Name headerRange = wb.Worksheets.Names[nameIdx];
            headerRange.RefersTo = headerRef;

            // Save the workbook
            string outputPath = "Output.xlsx";
            wb.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
