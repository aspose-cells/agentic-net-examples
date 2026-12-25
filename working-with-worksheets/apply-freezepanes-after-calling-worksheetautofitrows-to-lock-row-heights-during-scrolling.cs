using System;
using System.IO;
using Aspose.Cells;

namespace FreezePanesAfterAutoFitRowsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate the worksheet with sample data that requires
                //    varying row heights (multi‑line text, wrapped text, etc.).
                // -----------------------------------------------------------------
                Cells cells = worksheet.Cells;

                // Header row (will be frozen later)
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Description");
                cells["C1"].PutValue("Price");

                // Sample data rows
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue("Fresh red apple\nCrisp and juicy");
                cells["C2"].PutValue(1.25);

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue("Ripe banana with a very long description that should wrap onto multiple lines to demonstrate row height auto‑fitting.");
                cells["C3"].PutValue(0.80);

                cells["A4"].PutValue("Cherry");
                cells["B4"].PutValue("Sweet cherry");
                cells["C4"].PutValue(2.50);

                // Enable text wrapping for the description column so that long text
                // forces the row height to increase.
                Style wrapStyle = workbook.CreateStyle();
                wrapStyle.IsTextWrapped = true;
                StyleFlag flag = new StyleFlag { WrapText = true };
                cells["B2"].SetStyle(wrapStyle, flag);
                cells["B3"].SetStyle(wrapStyle, flag);
                cells["B4"].SetStyle(wrapStyle, flag);

                // -----------------------------------------------------------------
                // 3. Auto‑fit all rows. This calculates the optimal row height
                //    based on the cell contents (including wrapped text).
                // -----------------------------------------------------------------
                worksheet.AutoFitRows();

                // -----------------------------------------------------------------
                // 4. Freeze the top header row so that it stays visible while
                //    scrolling. The FreezePanes method uses zero‑based indexes.
                //    Freeze at cell A2 (row index 1, column index 0) and freeze
                //    1 row above it, 0 columns to the left.
                // -----------------------------------------------------------------
                worksheet.FreezePanes(1, 0, 1, 0);

                // -----------------------------------------------------------------
                // 5. Save the workbook to a file in the current directory.
                // -----------------------------------------------------------------
                string outputFile = Path.Combine(
                    Environment.CurrentDirectory,
                    "FreezePanesAfterAutoFitRows.xlsx");

                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputFile}");
                Console.WriteLine("Rows have been auto‑fitted and the header row is frozen.");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., licensing, I/O) will be reported here.
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}