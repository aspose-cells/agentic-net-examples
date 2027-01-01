// Title: Duplicate a header row and freeze it in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy header row to another row and keep it visible while scrolling | How to use Cells.CopyRow and FreezePanes together in Aspose.Cells .NET | C# example for duplicating Excel header and freezing panes with Aspose.Cells | Copy and style a header row then freeze panes in an XLSX file using Aspose.Cells | Aspose.Cells .NET code to duplicate header row at row 23 and freeze top rows
// Tags: Cells.CopyRow duplicate header Aspose.Cells | Worksheet.FreezePanes frozen header row | Aspose.Cells apply style to copied row | Aspose.Cells create styled header Excel | Aspose.Cells save workbook as Xlsx

using System;
using System.IO;
using Aspose.Cells;

namespace HeaderCopyAndFreezeDemo
{
    // The sample creates a new workbook, adds a bold styled header row, fills sample data, copies the header to row 23 using Cells.CopyRow, applies a different style to the copied header, freezes panes so rows above the copied header remain static, and saves the result as HeaderCopyFreeze.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // -------------------------------------------------
                // 1. Create an original header row (row 0)
                // -------------------------------------------------
                Cells cells = worksheet.Cells;
                cells[0, 0].PutValue("ID");
                cells[0, 1].PutValue("Name");
                cells[0, 2].PutValue("Quantity");
                cells[0, 3].PutValue("Price");

                // Apply a simple style to the header for visual clarity
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
                headerStyle.Pattern = BackgroundType.Solid;
                StyleFlag flag = new StyleFlag { Font = true, CellShading = true };
                cells.CreateRange("A1:D1").ApplyStyle(headerStyle, flag);

                // -------------------------------------------------
                // 2. Fill some sample data rows below the header
                // -------------------------------------------------
                for (int i = 1; i <= 20; i++)
                {
                    cells[i, 0].PutValue(i);                     // ID
                    cells[i, 1].PutValue($"Item {i}");           // Name
                    cells[i, 2].PutValue(10 + i);                // Quantity
                    cells[i, 3].PutValue(5.5 + i * 0.75);        // Price
                }

                // -------------------------------------------------
                // 3. Duplicate the header row to a new location (row 22)
                // -------------------------------------------------
                int sourceHeaderRow = 0;          // original header at row index 0 (Excel row 1)
                int destinationHeaderRow = 22;    // copy to row index 22 (Excel row 23)

                // Copy the entire row (data + formatting)
                // Use the overload that copies from the same Cells collection
                cells.CopyRow(cells, sourceHeaderRow, destinationHeaderRow);

                // Optionally, adjust the style of the copied header (e.g., different background)
                Style copiedHeaderStyle = workbook.CreateStyle();
                copiedHeaderStyle.Font.IsBold = true;
                copiedHeaderStyle.ForegroundColor = System.Drawing.Color.LightBlue;
                copiedHeaderStyle.Pattern = BackgroundType.Solid;
                StyleFlag copiedFlag = new StyleFlag { Font = true, CellShading = true };
                cells.CreateRange($"A{destinationHeaderRow + 1}:D{destinationHeaderRow + 1}")
                     .ApplyStyle(copiedHeaderStyle, copiedFlag);

                // -------------------------------------------------
                // 4. Freeze panes so that the copied header stays visible while scrolling
                // -------------------------------------------------
                // Freeze all rows above the copied header (i.e., rows 0..22)
                int freezeRow = destinationHeaderRow + 1; // first row that will scroll
                int freezeColumn = 0;                    // no column freeze
                int frozenRows = destinationHeaderRow + 1; // number of rows to keep static
                int frozenColumns = 0;                    // no columns frozen

                worksheet.FreezePanes(freezeRow, freezeColumn, frozenRows, frozenColumns);

                // -------------------------------------------------
                // 5. Save the workbook
                // -------------------------------------------------
                string outputPath = "HeaderCopyFreeze.xlsx";

                // Ensure the directory exists to avoid FileNotFoundException
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("The original header is at row 1, the copied header at row 23, and panes are frozen at the copied header.");
            }
            catch (Exception ex)
            {
                // Output full exception details for debugging
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
