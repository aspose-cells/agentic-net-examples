// Title: Copy an Excel range with values, formulas, and formatting to a new workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to copy a range with formatting to another workbook using Aspose.Cells in C# | Aspose.Cells copy range preserving styles to a new Excel file | C# copy cells B2:D5 to a new workbook with formulas and borders | preserve cell formatting and comments when duplicating a range with Aspose.Cells | using Aspose.Cells Range.Copy to duplicate a styled range into a separate workbook
// Tags: range copy with style Aspose.Cells | copy range to new workbook C# | preserve formulas and formatting Aspose.Cells | Aspose.Cells duplicate styled range | Excel range transfer using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace CopyRangeWithStyleDemo
{
    // The program loads a source Excel file (or creates a sample workbook if missing), defines the B2:D5 range, creates a new workbook, and uses the Range.Copy method to transfer the range—including values, formulas, comments, hyperlinks, drawing objects, and all formatting—to the destination workbook, which is then saved as destination.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the source and destination workbooks.
            // If a source path is supplied via command‑line arguments it will be used,
            // otherwise a default file name in the executable directory is assumed.
            string sourcePath = args.Length > 0 ? args[0] : "source.xlsx";
            string destinationPath = "destination.xlsx";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load (or create) the source workbook.
                // -----------------------------------------------------------------
                Workbook sourceWorkbook;
                if (File.Exists(sourcePath))
                {
                    Console.WriteLine($"Loading source workbook from \"{sourcePath}\"...");
                    sourceWorkbook = new Workbook(sourcePath);
                }
                else
                {
                    Console.WriteLine($"Source file \"{sourcePath}\" not found. Creating a sample workbook...");
                    sourceWorkbook = CreateSampleWorkbook();
                    sourceWorkbook.Save(sourcePath);
                    Console.WriteLine($"Sample source workbook saved to \"{sourcePath}\".");
                }

                // -----------------------------------------------------------------
                // 2. Define the range to be copied.
                //    For this demo we copy cells B2:D5 (4 rows × 3 columns).
                // -----------------------------------------------------------------
                Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                Cells sourceCells = sourceSheet.Cells;
                Aspose.Cells.Range sourceRange = sourceCells.CreateRange("B2:D5");

                // Populate the range with some data and formatting if it is a freshly
                // created sample workbook (optional – does not affect existing files).
                if (!File.Exists(sourcePath))
                {
                    ApplySampleFormatting(sourceRange);
                }

                // -----------------------------------------------------------------
                // 3. Create a new workbook that will receive the copied range.
                // -----------------------------------------------------------------
                Workbook destWorkbook = new Workbook(); // contains a default worksheet
                Worksheet destSheet = destWorkbook.Worksheets[0];
                Cells destCells = destSheet.Cells;

                // Ensure the destination range has the same size as the source.
                // Here we place it at the same address, but you could change it.
                Aspose.Cells.Range destRange = destCells.CreateRange("B2:D5");

                // -----------------------------------------------------------------
                // 4. Copy the range, preserving values, formulas, formatting,
                //    comments, hyperlinks, and drawing objects.
                // -----------------------------------------------------------------
                sourceRange.Copy(destRange);

                // -----------------------------------------------------------------
                // 5. Save the destination workbook.
                // -----------------------------------------------------------------
                destWorkbook.Save(destinationPath);
                Console.WriteLine($"Range successfully copied to \"{destinationPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the copy operation:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Fill some data in the area B2:D5
            string[,] data = {
                { "Item", "Quantity", "Price" },
                { "Apple", "10", "0.50" },
                { "Banana", "20", "0.30" },
                { "Cherry", "15", "0.80" }
            };

            for (int r = 0; r < data.GetLength(0); r++)
            {
                for (int c = 0; c < data.GetLength(1); c++)
                {
                    cells[r + 1, c + 1].PutValue(data[r, c]); // B2 is (1,1)
                }
            }

            // Apply a simple style to the header row (B2:D2)
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = System.Drawing.Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;

            StyleFlag flag = new StyleFlag { All = true };
            Aspose.Cells.Range headerRange = cells.CreateRange("B2:D2");
            headerRange.ApplyStyle(headerStyle, flag);

            return wb;
        }

        private static void ApplySampleFormatting(Aspose.Cells.Range range)
        {
            // Create a style with borders and a background color.
            Workbook wb = range.Worksheet.Workbook;
            Style style = wb.CreateStyle();
            style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
            style.ForegroundColor = System.Drawing.Color.LightYellow;
            style.Pattern = BackgroundType.Solid;

            StyleFlag flag = new StyleFlag { All = true };
            range.ApplyStyle(style, flag);
        }
    }
}
