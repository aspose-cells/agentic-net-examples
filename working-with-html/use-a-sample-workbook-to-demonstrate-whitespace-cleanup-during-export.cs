// Title: How to trim and collapse whitespace in Excel string cells and export the cleaned workbook to PDF and HTML using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# remove leading and trailing spaces from Excel cell values | C# collapse multiple spaces, tabs, and newlines in Excel worksheet using Aspose.Cells | Export cleaned Excel workbook to PDF with Aspose.Cells after whitespace cleanup | Save Excel workbook as HTML without empty rows using Aspose.Cells HtmlSaveOptions | Iterate through all worksheets in Aspose.Cells to clean string cell whitespace | Regex based whitespace normalization in Aspose.Cells C# example
// Tags: whitespace cleanup string cells Aspose.Cells | trim and collapse spaces Excel C# | PDF export after cell content cleanup Aspose.Cells | HTML save options hide empty rows Aspose.Cells | regex whitespace normalization Aspose.Cells | iterate worksheets clean cell values C#

using System;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsWhitespaceCleanupDemo
{
    // The sample creates a workbook with cells containing leading, trailing, and multiple internal whitespace characters, saves the original file, exports it to PDF, then uses a regular expression to trim and collapse whitespace in all string cells across worksheets. After cleaning, the workbook is saved again, exported to PDF, and finally saved as HTML with options that omit empty rows and columns.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a sample workbook with intentional whitespace issues
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate cells with leading, trailing and multiple internal spaces
                cells["A1"].PutValue("   Leading space");
                cells["A2"].PutValue("Trailing space   ");
                cells["A3"].PutValue("  Both sides  ");
                cells["A4"].PutValue("Multiple   internal   spaces");
                cells["A5"].PutValue("\tTab\tand\nNewLine\n");
                cells["B1"].PutValue(123); // numeric cell should remain unchanged
                cells["B2"].PutValue(DateTime.Now); // date cell should remain unchanged

                // Save the original workbook for reference
                string originalPath = "Original.xlsx";
                workbook.Save(originalPath, SaveFormat.Xlsx);
                Console.WriteLine($"Original workbook saved to '{originalPath}'.");

                // 2. Export the workbook to PDF before whitespace cleanup
                string pdfBeforePath = "BeforeCleanup.pdf";
                workbook.Save(pdfBeforePath, SaveFormat.Pdf);
                Console.WriteLine($"PDF before cleanup saved to '{pdfBeforePath}'.");

                // 3. Perform whitespace cleanup on all string cells
                CleanWhitespace(workbook);
                Console.WriteLine("Whitespace cleanup completed.");

                // Save the cleaned workbook
                string cleanedPath = "Cleaned.xlsx";
                workbook.Save(cleanedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Cleaned workbook saved to '{cleanedPath}'.");

                // 4. Export the cleaned workbook to PDF
                string pdfAfterPath = "AfterCleanup.pdf";
                workbook.Save(pdfAfterPath, SaveFormat.Pdf);
                Console.WriteLine($"PDF after cleanup saved to '{pdfAfterPath}'.");

                // 5. Export the cleaned workbook to HTML (demonstrating another export format)
                string htmlPath = "Cleaned.html";
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportImagesAsBase64 = true,
                    // The following option removes empty rows/columns that may appear as whitespace in HTML
                    ExportHiddenWorksheet = false
                };
                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"HTML after cleanup saved to '{htmlPath}'.");
            }
            catch (Exception ex)
            {
                // Do not hide failures – output full exception details
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }

        /// <param name="workbook">The workbook to process.</param>
        private static void CleanWhitespace(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Determine the used range to avoid iterating over empty cells
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];
                        if (cell.Type == CellValueType.IsString && cell.Value != null)
                        {
                            string original = cell.StringValue;
                            // Trim leading/trailing whitespace
                            string trimmed = original.Trim();

                            // Collapse multiple spaces, tabs, and newlines into a single space
                            string collapsed = Regex.Replace(trimmed, @"\s+", " ");

                            // Only write back if the value changed
                            if (!original.Equals(collapsed))
                            {
                                cell.PutValue(collapsed);
                            }
                        }
                    }
                }
            }
        }
    }
}
