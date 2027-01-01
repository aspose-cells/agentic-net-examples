// Title: How to set and retrieve a comment on an Aspose.Cells ListObject (Excel table) using C#
// Common Searches: C# Aspose.Cells set comment on Excel table ListObject | retrieve comment from ListObject in Aspose.Cells .NET | how to add a description to a ListObject using Aspose.Cells | read ListObject comment programmatically with Aspose.Cells C# example | Aspose.Cells ListObject comment property usage in C#
// Tags: Aspose.Cells add comment to ListObject | Aspose.Cells extract ListObject comment | C# set ListObject display name Aspose.Cells | Excel table metadata handling Aspose.Cells | Aspose.Cells ListObject comment usage example

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

// The example creates a workbook, fills a range with sample data, adds a ListObject (Excel table), assigns a display name, sets a comment via the Comment property, reads the comment back, prints it, and saves the file.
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

            // Populate the worksheet with sample data (5 columns, 10 rows)
            for (int col = 0; col < 5; col++)
            {
                // Header row
                cells[0, col].PutValue(CellsHelper.ColumnIndexToName(col));
            }

            for (int row = 1; row <= 10; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    cells[row, col].PutValue(row * col);
                }
            }

            // Add a ListObject (Excel table) covering the populated range
            ListObjectCollection tables = worksheet.ListObjects;
            // Parameters: startRow, startColumn, endRow, endColumn, hasHeaders
            int tableIdx = tables.Add(0, 0, 10, 4, true);
            ListObject table = tables[tableIdx];

            // Set a display name for easier identification
            table.DisplayName = "SampleTable";

            // Add a comment describing the purpose of the table
            table.Comment = "This table stores sample multiplication data for demonstration purposes.";

            // Retrieve the comment programmatically
            string commentText = table.Comment;
            Console.WriteLine("Table Comment: " + commentText);

            // Save the workbook to disk
            string outputPath = "TableCommentDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
