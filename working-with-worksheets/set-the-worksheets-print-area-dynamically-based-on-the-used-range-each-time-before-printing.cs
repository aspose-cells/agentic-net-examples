using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace DynamicPrintAreaDemo
{
    class Program
    {
        /// <summary>
        /// Converts zero‑based row and column indexes to an Excel cell name (e.g. 0,0 => "A1").
        /// </summary>
        private static string GetCellName(int rowIndex, int columnIndex)
        {
            // Aspose.Cells provides a helper for this conversion.
            return CellsHelper.CellIndexToName(rowIndex, columnIndex);
        }

        /// <summary>
        /// Sets the print area of the supplied worksheet to the used range (A1:LastCell).
        /// </summary>
        private static void SetPrintAreaToUsedRange(Worksheet sheet)
        {
            // Determine the last row/column that actually contain data.
            int maxRow = sheet.Cells.MaxDataRow;      // zero‑based
            int maxCol = sheet.Cells.MaxDataColumn;   // zero‑based

            // If the sheet is completely empty, default to A1.
            if (maxRow < 0 || maxCol < 0)
            {
                sheet.PageSetup.PrintArea = "A1";
                return;
            }

            // Build the address string "A1:LastCell".
            string lastCell = GetCellName(maxRow, maxCol);
            string printArea = $"A1:{lastCell}";

            // Apply the print area.
            sheet.PageSetup.PrintArea = printArea;

            Console.WriteLine($"Worksheet \"{sheet.Name}\" print area set to \"{printArea}\".");
        }

        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Create a sample workbook (or load an existing file).
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Populate three worksheets with different amounts of data.
            for (int i = 0; i < 3; i++)
            {
                Worksheet ws = i == 0 ? workbook.Worksheets[0] : workbook.Worksheets.Add($"Sheet{i + 1}");
                Cells cells = ws.Cells;

                // Fill a rectangular block of data; size varies per sheet.
                int rows = 5 + i * 3;      // 5, 8, 11 rows
                int cols = 4 + i * 2;      // 4, 6, 8 columns

                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        cells[r, c].PutValue($"R{r + 1}C{c + 1}");
                    }
                }
            }

            // -----------------------------------------------------------------
            // 2. Dynamically set the print area for each worksheet based on its used range.
            // -----------------------------------------------------------------
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                SetPrintAreaToUsedRange(sheet);
            }

            // -----------------------------------------------------------------
            // 3. Demonstrate the effect by saving each sheet as a separate PDF.
            //    The PDF will contain only the cells inside the defined print area.
            // -----------------------------------------------------------------
            string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "Output");
            Directory.CreateDirectory(outputDir);

            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet sheet = workbook.Worksheets[i];

                // Create PDF save options that respect the worksheet's PageSetup.PrintArea.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure only the active sheet is saved.
                    OnePagePerSheet = true,
                    // The default behavior already respects PrintArea, no extra flag needed.
                };

                // Activate the sheet we want to render.
                workbook.Worksheets.ActiveSheetIndex = i;

                string pdfPath = Path.Combine(outputDir, $"{sheet.Name}_PrintArea.pdf");
                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"Saved PDF for \"{sheet.Name}\" to \"{pdfPath}\".");
            }

            // -----------------------------------------------------------------
            // 4. (Optional) Direct printing to the default printer.
            //    Uncomment the following lines if you have a printer configured.
            // -----------------------------------------------------------------
            // PrintOptions printOptions = new PrintOptions
            // {
            //     // Print only the active sheet.
            //     PrintArea = PrintAreaType.PrintArea,
            // };
            // workbook.Print(printOptions);

            Console.WriteLine("Dynamic print area processing completed.");
        }
    }
}