using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace TxtToPdfWithPageBreaks
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string txtPath = "input.txt";
            string pdfPath = "output.pdf";

            // Verify the input file exists
            if (!File.Exists(txtPath))
            {
                Console.WriteLine($"Error: The file \"{txtPath}\" was not found.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the TXT file into a Workbook.
                // ------------------------------------------------------------
                // TxtLoadOptions allows us to control how the text is parsed.
                // Here we treat the file as a simple tab‑delimited text.
                TxtLoadOptions loadOptions = new TxtLoadOptions
                {
                    // Use tab as column separator – change if your file uses another delimiter
                    Separator = '\t',
                    // Do not treat the first row as a header
                    HeaderRowsCount = 0,
                    // Ensure the whole file is loaded (no sheet limit)
                    ExtendToNextSheet = false
                };

                // Load the workbook from the TXT file
                Workbook workbook = new Workbook(txtPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 2. Insert horizontal page breaks after each paragraph.
                // ------------------------------------------------------------
                // For this example a "paragraph" is defined as a block of consecutive
                // non‑empty rows separated by at least one empty row.
                // The algorithm scans the rows and adds a page break before the first
                // row of the next paragraph (i.e., after the last non‑empty row of the
                // current paragraph).

                int maxRow = sheet.Cells.MaxDataRow; // zero‑based index of the last row containing data
                bool previousRowEmpty = true; // treat the start as an empty line

                for (int row = 0; row <= maxRow; row++)
                {
                    bool currentRowEmpty = IsRowEmpty(sheet, row);

                    // Transition from non‑empty to empty indicates the end of a paragraph.
                    if (!previousRowEmpty && currentRowEmpty)
                    {
                        // Insert a page break before the empty row (i.e., after the paragraph)
                        // HorizontalPageBreaks.Add inserts a break *before* the specified row.
                        sheet.HorizontalPageBreaks.Add(row);
                    }

                    previousRowEmpty = currentRowEmpty;
                }

                // If the file does not end with an empty line, add a final page break
                // after the last paragraph to ensure the last block starts on a new page.
                if (!previousRowEmpty)
                {
                    sheet.HorizontalPageBreaks.Add(maxRow + 1);
                }

                // ------------------------------------------------------------
                // 3. Save the workbook as PDF.
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                workbook.Save(pdfPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{txtPath}\" to PDF with page breaks.");
                Console.WriteLine($"PDF saved at: {Path.GetFullPath(pdfPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Determines whether a given row in the worksheet is completely empty.
        /// </summary>
        /// <param name="sheet">The worksheet to inspect.</param>
        /// <param name="rowIndex">Zero‑based row index.</param>
        /// <returns>True if all cells in the row are empty; otherwise false.</returns>
        private static bool IsRowEmpty(Worksheet sheet, int rowIndex)
        {
            // Get the maximum column that contains data in this row.
            int maxCol = sheet.Cells.MaxDataColumn;
            if (maxCol < 0) return true; // No data in the sheet at all

            for (int col = 0; col <= maxCol; col++)
            {
                var cell = sheet.Cells[rowIndex, col];
                if (cell != null && cell.Value != null && !string.IsNullOrEmpty(cell.StringValue))
                {
                    return false;
                }
            }
            return true;
        }
    }
}