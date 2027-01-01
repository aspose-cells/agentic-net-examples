// Title: How to auto‑fit an Excel column and then set an exact pixel width with Cells.SetColumnWidthPixel in C# (Aspose.Cells)
// Common Searches: C# Aspose.Cells set column width in pixels after AutoFitColumn | How to fine‑tune Excel column width to 200 pixels using Aspose.Cells for .NET | Aspose.Cells .NET precise column width control with SetColumnWidthPixel | AutoFitColumn then adjust column width by pixels in a C# workbook | Set exact pixel column width in generated Excel file using Aspose.Cells
// Tags: auto‑fit column pixel adjustment Aspose.Cells | SetColumnWidthPixel method usage | exact pixel column width C# | Excel column width fine‑tuning Aspose | column width precision .NET

using System;
using Aspose.Cells;

namespace ColumnWidthFineTuneDemo
{
    // The example creates a workbook, auto‑fits column A based on its content, then uses Cells.SetColumnWidthPixel to set the column width to an exact pixel value (e.g., 200 px), and finally saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some data in column A (index 0) with varying lengths
                worksheet.Cells["A1"].PutValue("Short");
                worksheet.Cells["A2"].PutValue("A medium length text");
                worksheet.Cells["A3"].PutValue("A very long piece of text that will cause the column to expand significantly after auto‑fit.");

                // Auto‑fit the column based on the current content
                worksheet.AutoFitColumn(0);

                // Retrieve the width after auto‑fit (in characters) for information
                double widthAfterAutoFit = worksheet.Cells.GetColumnWidth(0);
                Console.WriteLine($"Column A width after AutoFitColumn: {widthAfterAutoFit} characters.");

                // Fine‑tune the column width to an exact pixel value (e.g., 200 pixels)
                // Use Cells.SetColumnWidthPixel to set width in pixel units.
                worksheet.Cells.SetColumnWidthPixel(0, 200);
                Console.WriteLine("Column A width set to 200 pixels using Cells.SetColumnWidthPixel.");

                // Save the workbook to verify the result
                string outputPath = "ColumnWidthFineTuneDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
