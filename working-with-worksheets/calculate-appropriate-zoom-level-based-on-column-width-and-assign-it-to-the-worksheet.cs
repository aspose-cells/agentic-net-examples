using System;
using System.IO;
using Aspose.Cells;

namespace ZoomBasedOnColumnWidth
{
    class Program
    {
        /// <summary>
        /// Calculates an appropriate zoom level for a worksheet based on the total width of its columns.
        /// The zoom is set so that the summed column widths fit into a target width (in character units).
        /// </summary>
        /// <param name="worksheet">The worksheet whose zoom will be adjusted.</param>
        /// <param name="firstColumnIndex">Zero‑based index of the first column to consider.</param>
        /// <param name="lastColumnIndex">Zero‑based index of the last column to consider.</param>
        /// <param name="targetWidthInChars">Desired total width (in character units) that should fit on screen.</param>
        private static void SetZoomBasedOnColumnWidth(Worksheet worksheet, int firstColumnIndex, int lastColumnIndex, double targetWidthInChars = 100.0)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));
            if (firstColumnIndex < 0 || lastColumnIndex < firstColumnIndex)
                throw new ArgumentException("Invalid column range.");

            // Sum the widths of the specified columns. GetColumnWidth returns the width in character units.
            double totalColumnWidth = 0.0;
            for (int col = firstColumnIndex; col <= lastColumnIndex; col++)
            {
                totalColumnWidth += worksheet.Cells.GetColumnWidth(col);
            }

            // Guard against division by zero.
            if (totalColumnWidth <= 0)
            {
                Console.WriteLine("Total column width is zero; leaving default zoom (100%).");
                worksheet.Zoom = 100;
                return;
            }

            // Calculate zoom factor: (target / actual) * 100.
            double rawZoom = (targetWidthInChars / totalColumnWidth) * 100.0;

            // Worksheet.Zoom accepts integer values between 10 and 400.
            int zoom = (int)Math.Round(rawZoom);
            zoom = Math.Max(10, Math.Min(400, zoom));

            worksheet.Zoom = zoom;
            Console.WriteLine($"Calculated zoom: {zoom}% (Total column width: {totalColumnWidth:F2} chars, Target: {targetWidthInChars} chars)");
        }

        static void Main(string[] args)
        {
            // Paths – adjust as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a new one.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load \"{inputPath}\": {ex.Message}");
                    Console.WriteLine("Creating a new workbook instead.");
                    workbook = new Workbook();
                }
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input file not found. Created a new workbook.");
            }

            // Work with the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "ZoomDemo";

            // Example: set explicit column widths for columns A‑D (indices 0‑3).
            // Widths are in character units (the same unit returned by GetColumnWidth).
            sheet.Cells.SetColumnWidth(0, 15); // Column A
            sheet.Cells.SetColumnWidth(1, 25); // Column B
            sheet.Cells.SetColumnWidth(2, 10); // Column C
            sheet.Cells.SetColumnWidth(3, 30); // Column D

            // Populate some sample data so the columns have visible content.
            sheet.Cells["A1"].PutValue("Short");
            sheet.Cells["B1"].PutValue("This is a longer piece of text");
            sheet.Cells["C1"].PutValue(12345);
            sheet.Cells["D1"].PutValue("Very very long text that will require more space");

            // Determine zoom based on columns A‑D.
            SetZoomBasedOnColumnWidth(sheet, firstColumnIndex: 0, lastColumnIndex: 3, targetWidthInChars: 100.0);

            // Save the workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with zoom set to {sheet.Zoom}%.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}