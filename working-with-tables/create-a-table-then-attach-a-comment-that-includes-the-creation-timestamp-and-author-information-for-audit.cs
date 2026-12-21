// Title: Add an audit comment to an Excel ListObject table and cell using Aspose.Cells for .NET (C#)
// Common Searches: how to set a table comment in Aspose.Cells C# | Aspose.Cells add author and timestamp to ListObject comment | create Excel table with header and audit comment using Aspose.Cells .NET | add visible cell comment with author name in Aspose.Cells C# example | save workbook with table comment as .xlsx using Aspose.Cells
// Tags: Aspose.Cells ListObject comment | Aspose.Cells add table audit metadata | Aspose.Cells cell comment author timestamp | Aspose.Cells create Excel table with headers | Aspose.Cells save workbook as xlsx

using System;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace AsposeCellsTableWithComment
{
    // The sample creates a new workbook, populates cells A1:C4 with sample data, defines a ListObject table covering that range, assigns a table‑level comment containing the current timestamp and user name, adds a visible comment to cell A1 with the same audit information, and saves the file as TableWithAuditComment.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file path
            string outputPath = "TableWithAuditComment.xlsx";

            // Author information for audit
            string author = Environment.UserName; // or any custom author string
            string timestamp = DateTime.Now.ToString("u"); // Universal sortable format

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // 2. Populate sample data that will become the table (ListObject)
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Name");
                worksheet.Cells["C1"].PutValue("Score");

                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("Alice");
                worksheet.Cells["C2"].PutValue(85);

                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Bob");
                worksheet.Cells["C3"].PutValue(92);

                worksheet.Cells["A4"].PutValue(3);
                worksheet.Cells["B4"].PutValue("Charlie");
                worksheet.Cells["C4"].PutValue(78);

                // 3. Create a ListObject (table) that covers the data range
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, hasHeaders
                int firstRow = 0;      // zero‑based index for row 1
                int firstColumn = 0;   // zero‑based index for column A
                int totalRows = 4;     // header + 3 data rows
                int totalColumns = 3;  // columns A‑C
                bool hasHeaders = true;

                int listObjectIndex = worksheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, hasHeaders);
                ListObject table = worksheet.ListObjects[listObjectIndex];

                // 4. Attach an audit comment to the table using ListObject.Comment property
                table.Comment = $"Table created on {timestamp} by {author}";

                // 5. Additionally, add a cell comment to the top‑left cell (A1) for visual audit
                int commentIndex = worksheet.Comments.Add("A1");
                Comment cellComment = worksheet.Comments[commentIndex];
                cellComment.Note = $"Created on {timestamp} by {author}";
                cellComment.Author = author;
                cellComment.IsVisible = true; // make the comment visible by default

                // 6. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Table comment: {table.Comment}");
                Console.WriteLine($"Cell A1 comment: {cellComment.Note} (Author: {cellComment.Author})");
            }
            catch (Exception ex)
            {
                // Report any errors without suppressing them
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
