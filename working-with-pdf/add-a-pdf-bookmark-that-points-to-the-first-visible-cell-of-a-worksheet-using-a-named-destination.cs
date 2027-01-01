using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AddPdfBookmarkExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Adjust as needed.
            const string inputPath = "input.xlsx";
            // Path for the generated PDF file.
            const string outputPath = "output.pdf";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            // Load the workbook.
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                return;
            }

            // Get the first worksheet (you can change the index or name as required).
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the first visible (non‑hidden) cell.
            // If all rows/columns are visible, this will be the top‑left used cell.
            int firstRow = 0;
            int maxRow = Math.Max(worksheet.Cells.MaxDataRow, worksheet.Cells.MaxRow);
            while (firstRow <= maxRow && worksheet.Cells.Rows[firstRow].IsHidden)
                firstRow++;

            int firstColumn = 0;
            int maxColumn = Math.Max(worksheet.Cells.MaxDataColumn, worksheet.Cells.MaxColumn);
            while (firstColumn <= maxColumn && worksheet.Cells.Columns[firstColumn].IsHidden)
                firstColumn++;

            // Fallback to A1 if no data or all rows/columns are hidden.
            if (firstRow > maxRow) firstRow = 0;
            if (firstColumn > maxColumn) firstColumn = 0;

            Cell firstVisibleCell = worksheet.Cells[firstRow, firstColumn];
            Console.WriteLine($"First visible cell resolved to {firstVisibleCell.Name} (Row {firstRow + 1}, Column {firstColumn + 1})");

            // Create a PDF bookmark entry that uses a named destination.
            PdfBookmarkEntry bookmark = new PdfBookmarkEntry
            {
                Text = "First Visible Cell",
                Destination = firstVisibleCell,
                DestinationName = "FirstVisibleCellDest", // named destination
                IsOpen = true
            };

            // Configure PDF save options with the bookmark.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Bookmark = bookmark
            };

            // Save the workbook as PDF.
            try
            {
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to \"{outputPath}\" with bookmark pointing to {firstVisibleCell.Name}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save PDF: {ex.Message}");
            }
        }
    }
}