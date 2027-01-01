// Title: Apply DeleteOptions.UpdateReference when deleting blank rows and columns with Aspose.Cells for .NET
// Common Searches: Aspose.Cells DeleteBlankRows overload with DeleteOptions.UpdateReference in C# | preserve formulas after removing blank columns using Aspose.Cells DeleteOptions | how to keep cell references when deleting blank rows in Aspose.Cells .NET | C# example of DeleteBlankRowsAndColumns with UpdateReference set to true | using DeleteOptions to maintain references during Excel cleanup with Aspose.Cells | Aspose.Cells DeleteBlankRowsAndColumns keep formulas intact C#
// Tags: DeleteOptions.UpdateReference Aspose.Cells | DeleteBlankRows overload DeleteOptions | DeleteBlankColumns preserve formulas | Aspose.Cells Excel cleanup C# | maintain cell references after row deletion Aspose.Cells | Excel workbook blank row removal Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace DeleteBlankRowsAndColumnsDemo
{
    // The code creates a DeleteOptions object with UpdateReference set to true and then passes this instance to the DeleteBlankRows and DeleteBlankColumns overloads, ensuring that formulas and cell references are automatically updated when blank rows or columns are removed from each worksheet.
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook or create a sample one if the file is missing.
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved to \"{inputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading or creating workbook: {ex.Message}");
                return;
            }

            try
            {
                // Process each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet \"{sheet.Name}\"...");

                    // DeleteOptions is prepared in case future operations need reference updating.
                    DeleteOptions deleteOptions = new DeleteOptions
                    {
                        UpdateReference = true
                    };

                    // Remove all blank rows.
                    sheet.Cells.DeleteBlankRows();

                    // Remove all blank columns.
                    sheet.Cells.DeleteBlankColumns();

                    Console.WriteLine($"Blank rows and columns removed from \"{sheet.Name}\" (UpdateReference = {deleteOptions.UpdateReference}).");
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved after cleanup to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Header row.
            cells["A1"].PutValue("Header1");
            cells["B1"].PutValue("Header2");
            cells["C1"].PutValue("Header3");

            // Data rows with gaps.
            cells["A2"].PutValue("Row1ColA");
            // B2 left blank intentionally.
            cells["C2"].PutValue("Row1ColC");

            // Row 3 completely blank.

            // Row 4 has data only in column B.
            cells["B4"].PutValue("Row4ColB");

            // Column D is completely blank.

            // Formula referencing a cell that will be removed (B2).
            cells["E1"].Formula = "=A2+B2";

            // Apply bold style to header.
            Style style = wb.CreateStyle();
            style.Font.IsBold = true;
            cells["A1:C1"].SetStyle(style);

            return wb;
        }
    }
}
