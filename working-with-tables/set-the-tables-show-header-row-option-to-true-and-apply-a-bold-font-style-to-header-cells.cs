// Title: Enable a table’s header row and apply bold font to the header cells with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set ListObject ShowHeaderRow to true and make header text bold | How to format Excel table header row with bold font using Aspose.Cells .NET | C# code to display table header row and apply bold style in an existing workbook with Aspose.Cells | Apply bold style to Excel table header cells programmatically with Aspose.Cells for .NET | Enable header row visibility for a ListObject and style it in Aspose.Cells C# example
// Tags: Aspose.Cells ListObject ShowHeaderRow true | Aspose.Cells style ListObject header row bold | C# Aspose.Cells format Excel table header | Aspose.Cells create table from used range | Excel table header visibility Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableHeaderDemo
{
    // The example loads or creates an Excel workbook, ensures a ListObject (table) exists, sets its ShowHeaderRow property to true, builds a style with a bold font, applies the style only to the header row using a StyleFlag, and saves the updated file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook or create a new one with sample data
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample data.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];

                    // Populate sample data (including a header row)
                    ws.Cells["A1"].PutValue("ID");
                    ws.Cells["B1"].PutValue("Name");
                    ws.Cells["C1"].PutValue("Score");

                    ws.Cells["A2"].PutValue(1);
                    ws.Cells["B2"].PutValue("Alice");
                    ws.Cells["C2"].PutValue(85);

                    ws.Cells["A3"].PutValue(2);
                    ws.Cells["B3"].PutValue("Bob");
                    ws.Cells["C3"].PutValue(92);
                }

                Worksheet worksheet = workbook.Worksheets[0];

                // Ensure there is at least one table (ListObject) on the worksheet.
                // If none exists, create a table from the used range.
                ListObject table;
                if (worksheet.ListObjects.Count > 0)
                {
                    table = worksheet.ListObjects[0];
                }
                else
                {
                    // Determine the used range to convert into a table
                    int firstRow = worksheet.Cells.MinRow;
                    int firstCol = worksheet.Cells.MinColumn;
                    int lastRow = worksheet.Cells.MaxRow;
                    int lastCol = worksheet.Cells.MaxColumn;

                    // Add a ListObject (table) covering the used range
                    int tableIndex = worksheet.ListObjects.Add(firstRow, firstCol, lastRow, lastCol, true);
                    table = worksheet.ListObjects[tableIndex];
                }

                // 1. Set the table's ShowHeaderRow option to true
                table.ShowHeaderRow = true;
                Console.WriteLine("ShowHeaderRow set to true.");

                // 2. Apply a bold font style to the header cells
                // Build the header row range manually (ListObject may not expose HeaderRowRange in older versions)
                int headerRow = table.StartRow;               // header row start
                int headerCol = table.StartColumn;            // first column of the table
                int columnCount = table.ListColumns.Count;    // number of columns in the table

                Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange(
                    headerRow,          // start row
                    headerCol,          // start column
                    1,                  // one row (the header)
                    columnCount);       // number of columns

                // Create a style with bold font
                Style boldStyle = workbook.CreateStyle();
                boldStyle.Font.IsBold = true;

                // Apply only the font bold attribute
                StyleFlag flag = new StyleFlag { FontBold = true, All = false };
                headerRange.ApplyStyle(boldStyle, flag);
                Console.WriteLine("Bold font style applied to header cells.");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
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
