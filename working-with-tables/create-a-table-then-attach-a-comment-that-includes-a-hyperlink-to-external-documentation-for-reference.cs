using System;
using Aspose.Cells;
using Aspose.Cells.Tables;   // Required for ListObject and TableStyleType

namespace AsposeCellsCommentWithHyperlink
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate some sample data that will be part of the table
                // -----------------------------------------------------------------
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

                // -----------------------------------------------------------------
                // 3. Convert the range A1:C4 into a structured table (ListObject)
                // -----------------------------------------------------------------
                // The range is defined by first row, first column, total rows, total columns
                int firstRow = 0;      // zero‑based index for row 1
                int firstColumn = 0;   // zero‑based index for column A
                int totalRows = 4;     // header + 3 data rows
                int totalColumns = 3;  // columns A‑C

                // Add the table and obtain its index
                int tableIndex = worksheet.ListObjects.Add(firstRow, firstColumn, totalRows, totalColumns, true);
                // Retrieve the ListObject using the index
                ListObject table = worksheet.ListObjects[tableIndex];
                // Assign a name to the table (optional – removed if not supported by the version)
                // table.Name = "SampleTable";

                // Apply a built‑in table style for better visual appearance
                table.TableStyleType = TableStyleType.TableStyleMedium2;

                // -----------------------------------------------------------------
                // 4. Add a comment to cell A1 (the header cell) that references external docs
                // -----------------------------------------------------------------
                int commentIndex = worksheet.Comments.Add("A1");
                Comment comment = worksheet.Comments[commentIndex];
                comment.Note = "For more details about tables, see the Aspose.Cells documentation.";

                // -----------------------------------------------------------------
                // 5. Attach a hyperlink to the same cell (A1) that points to the external docs
                // -----------------------------------------------------------------
                worksheet.Hyperlinks.Add(0, 0, 1, 1,
                    "https://reference.aspose.com/cells/net/aspose.cells/worksheet/hyperlinks/");

                // -----------------------------------------------------------------
                // 6. Save the workbook to disk
                // -----------------------------------------------------------------
                string outputPath = "TableWithCommentAndHyperlink.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file, select cell A1 and you will see:");
                Console.WriteLine("- A comment with reference text.");
                Console.WriteLine("- A clickable hyperlink to the external documentation.");
            }
            catch (Exception ex)
            {
                // Any exception will be written to the console – no failures are hidden.
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}