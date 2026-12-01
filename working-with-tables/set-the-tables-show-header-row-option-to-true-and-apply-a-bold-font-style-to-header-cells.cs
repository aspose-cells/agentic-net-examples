// Title: How to enable a ListObject header row and set bold font on header cells with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set ListObject ShowHeaderRow to true and make header text bold | How to format Excel table header row with bold font using Aspose.Cells .NET | Apply bold style to table header in an Aspose.Cells workbook programmatically | Enable visible header row for a table created with Aspose.Cells ListObject in C# | Aspose.Cells example for styling header row of an Excel table
// Tags: Aspose.Cells ListObject header formatting | C# set ShowHeaderRow true Aspose.Cells | apply bold font to Excel table header Aspose.Cells | create Excel table with visible header Aspose.Cells .NET | style header row range Aspose.Cells C#

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsTableHeaderDemo
{
    // The C# example creates a new workbook, adds a header row and sample data, defines the range as a ListObject table, enables the header row visibility, creates a bold font style, applies it only to the header cells, and saves the file as TableWithBoldHeader.xlsx.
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

                // Populate sample data with a header row
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                object[,] data = {
                    { "Apple",  10, 0.5 },
                    { "Banana", 20, 0.3 },
                    { "Orange", 15, 0.4 },
                    { "Grape",  12, 0.6 }
                };

                for (int i = 0; i < data.GetLength(0); i++)
                {
                    cells[i + 1, 0].PutValue(data[i, 0]);
                    cells[i + 1, 1].PutValue(data[i, 1]);
                    cells[i + 1, 2].PutValue(data[i, 2]);
                }

                // Define the range that will become a table (ListObject)
                int firstRow = 0;      // zero‑based index
                int firstColumn = 0;
                int totalRows = 5;     // header + 4 data rows
                int totalColumns = 3;
                bool hasHeaders = true; // the range already contains a header row

                // Add the table to the worksheet
                int tableIndex = sheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, hasHeaders);
                ListObject table = sheet.ListObjects[tableIndex];

                // Ensure the header row is visible
                table.ShowHeaderRow = true;

                // Create a style with bold font for the header row
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;

                // Define which style elements to apply (only font in this case)
                StyleFlag styleFlag = new StyleFlag
                {
                    FontBold = true,
                    All = false
                };

                // Apply the style to the header row range
                AsposeRange headerRange = sheet.Cells.CreateRange(firstRow, firstColumn, 1, totalColumns);
                headerRange.ApplyStyle(headerStyle, styleFlag);

                // Save the workbook
                string outputPath = "TableWithBoldHeader.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
