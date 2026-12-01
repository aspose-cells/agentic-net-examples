// Title: Create an Excel table and add a named range for its data body (excluding headers) using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range for table data rows only | How to get DataRange of a ListObject without header in Aspose.Cells | Define a named range that references only the data body of an Excel table in .NET | C# Aspose.Cells exclude table header when creating named range | Set named range for Excel table data body using Aspose.Cells API
// Tags: Aspose.Cells ListObject DataRange API | C# create named range for table body | Aspose.Cells create named range without header | Aspose.Cells assign name to table body range | Excel workbook named range using Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Tables; // Required for ListObject
using AsposeRange = Aspose.Cells.Range; // Alias to avoid conflict with System.Range

namespace AsposeCellsTableNamedRangeDemo
{
    // The example creates a new workbook, adds a header row and sample data, inserts an Excel table (ListObject) covering A1:C6, retrieves the table's DataRange (which excludes the header), assigns a name to that data body range, and saves the workbook as TableWithNamedRange.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate header row (row 0)
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Score");

                // Populate some sample data (rows 2 to 6)
                for (int row = 2; row <= 6; row++)
                {
                    int id = row - 1;
                    worksheet.Cells[row, 0].PutValue(id);                     // ID
                    worksheet.Cells[row, 1].PutValue($"Name{id}");            // Name
                    worksheet.Cells[row, 2].PutValue(id * 10);                // Score
                }

                // Add a table that includes headers and data (A1:C6)
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int tableIndex = worksheet.ListObjects.Add(0, 0, 6, 2, true);
                ListObject table = worksheet.ListObjects[tableIndex];
                table.DisplayName = "MyTable"; // Set table name

                // Retrieve the data body range (excludes the header row)
                AsposeRange dataBodyRange = table.DataRange;

                if (dataBodyRange == null || dataBodyRange.RowCount == 0)
                {
                    Console.WriteLine("The table does not contain any data rows. Named range will not be created.");
                }
                else
                {
                    // Create a named range that points only to the data body range
                    dataBodyRange.Name = "MyDataOnly";

                    Console.WriteLine($"Named range '{dataBodyRange.Name}' created for address: {dataBodyRange.Address}");
                }

                // Save the workbook to disk
                string outputPath = "TableWithNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors; do not hide failures
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
