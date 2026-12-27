using System;
using Aspose.Cells;

namespace SetColumnWidthExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Column C is the third column, zero‑based index = 2.
            int columnIndex = 2;

            // Desired width: 20 points.
            // 1 point = 1/72 inch. Convert points to inches.
            double inches = 20.0 / 72.0;

            // Typical screen DPI for Aspose.Cells is 96 DPI.
            // Convert inches to pixels.
            int pixels = (int)Math.Round(inches * 96.0);

            // Set the column width in pixels.
            // GridDesktop and GridWeb have SetColumnWidthPixel, but the core Worksheet
            // uses SetColumnWidth (character units) or SetColumnWidthPixel via the
            // Cells collection's SetColumnWidthPixel extension method.
            // We'll use the Cells collection's SetColumnWidthPixel method.
            worksheet.Cells.SetColumnWidthPixel(columnIndex, pixels);

            // Optional: add some data to demonstrate the width.
            worksheet.Cells["C1"].PutValue("This is a long text that should fit within the 20‑point column width.");

            // Save the workbook.
            string outputPath = "ColumnC_Width_20Points.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Column C width set to 20 points (~{pixels} pixels). Workbook saved to '{outputPath}'.");
        }
    }
}