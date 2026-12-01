// Title: Replace EM DASH and BULLET Unicode characters with a custom font when converting an Excel workbook to PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# replace EM DASH Unicode character with Arial Unicode MS during PDF export | how to apply a custom font to cells that contain bullet symbols before saving Excel as PDF | enable font substitution granularity for specific Unicode symbols in Aspose.Cells PDF conversion | detect and style cells with target Unicode characters in a .NET workbook prior to PDF generation | set PdfSaveOptions to embed custom fonts for Unicode characters in Excel to PDF conversion
// Tags: unicode character font substitution Aspose.Cells | excel to pdf custom font for specific symbols | pdfsaveoptions font substitution granularity .NET | c# scan workbook cells for target unicode chars | apply custom font to cells containing bullet character

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ReplaceUnicodeWithCustomFontPdf
{
    // The example loads an Excel workbook, iterates through all string cells to find EM DASH (U+2014) and BULLET (U+2022) characters, applies the "Arial Unicode MS" font to those cells, configures PdfSaveOptions to enable character‑level font substitution and embed standard Windows fonts, and finally saves the workbook as a PDF with the custom font correctly rendered.
    class Program
    {
        // Unicode characters to replace (e.g., EM DASH and BULLET)
        private static readonly char[] TargetUnicodeChars = new char[] { '\u2014', '\u2022' };

        // Custom font that supports the target characters (must be installed or accessible)
        private const string CustomFontName = "Arial Unicode MS";

        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPdfPath = "output.pdf";

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range boundaries
                    var usedRange = cells.MaxDisplayRange;
                    int startRow = usedRange.FirstRow;
                    int startCol = usedRange.FirstColumn;
                    int endRow = startRow + usedRange.RowCount - 1;
                    int endCol = startCol + usedRange.ColumnCount - 1;

                    // Scan each cell in the used range
                    for (int row = startRow; row <= endRow; row++)
                    {
                        for (int col = startCol; col <= endCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell.Type != CellValueType.IsString)
                                continue; // Only string cells can contain the target Unicode chars.

                            string cellText = cell.StringValue;
                            if (string.IsNullOrEmpty(cellText))
                                continue;

                            if (ContainsTargetChar(cellText))
                            {
                                // Apply the custom font to the cell style
                                Style style = cell.GetStyle();
                                style.Font.Name = CustomFontName;
                                cell.SetStyle(style);
                            }
                        }
                    }
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Substitute only the characters that cannot be rendered with the original font
                    IsFontSubstitutionCharGranularity = true,
                    // Embed standard Windows fonts to ensure the custom font appears in the PDF
                    EmbedStandardWindowsFonts = true
                };

                // Save the workbook as PDF
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        // Helper method to detect any target Unicode character in a string
        private static bool ContainsTargetChar(string text)
        {
            foreach (char c in TargetUnicodeChars)
            {
                if (text.IndexOf(c) >= 0)
                    return true;
            }
            return false;
        }
    }
}
