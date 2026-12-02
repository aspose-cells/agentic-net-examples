// Title: Auto‑fit Excel column widths and add custom pixel padding with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells auto fit column width and add extra pixels | Get column width in pixels after AutoFitColumn using Aspose.Cells | Set Excel column width with pixel precision and padding in C# | Adjust column width based on cell content pixel size Aspose.Cells | How to use GetColumnWidthPixel and SetColumnWidthPixel in Aspose.Cells
// Tags: auto‑fit column pixel width Aspose.Cells | set column width pixel padding C# | measure cell content pixel width Aspose.Cells | worksheet.AutoFitColumn GetColumnWidthPixel | column width adjustment pixel Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AdjustColumnWidthByPixel
{
    // The example creates a workbook, fills cells with varying text lengths, applies a consistent Calibri style, auto‑fits each column, retrieves the calculated pixel width via GetColumnWidthPixel, adds a 5‑pixel padding, sets the final column width using SetColumnWidthPixel, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data with varying text lengths
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("Short");
                worksheet.Cells["C1"].PutValue("A very very long piece of text that should expand the column");
                worksheet.Cells["A2"].PutValue(1);
                worksheet.Cells["B2"].PutValue("Medium length");
                worksheet.Cells["C2"].PutValue("Another long text example for testing column auto‑size");
                worksheet.Cells["A3"].PutValue(2);
                worksheet.Cells["B3"].PutValue("Tiny");
                worksheet.Cells["C3"].PutValue("Short");

                // Apply a default style to ensure fonts are consistent (optional)
                Style defaultStyle = workbook.CreateStyle();
                defaultStyle.Font.Name = "Calibri";
                defaultStyle.Font.Size = 11;
                worksheet.Cells.ApplyStyle(defaultStyle, new StyleFlag { Font = true });

                // Determine the used range
                int maxColumn = worksheet.Cells.MaxColumn;
                int maxRow = worksheet.Cells.MaxRow;

                // Auto‑fit each column and then set the width with a small padding
                const int padding = 5; // pixels
                for (int col = 0; col <= maxColumn; col++)
                {
                    // Auto‑fit column based on its content (include all rows)
                    worksheet.AutoFitColumn(col, 0, maxRow);

                    // Get the calculated pixel width
                    double pixelWidth = worksheet.Cells.GetColumnWidthPixel(col);

                    // Apply the width with additional padding
                    worksheet.Cells.SetColumnWidthPixel(col, (int)Math.Ceiling(pixelWidth) + padding);
                }

                // Save the workbook to verify the result
                string outputPath = "AdjustedColumnWidths.xlsx";

                // Ensure the directory exists (if a directory part is present)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Column widths have been adjusted based on pixel measurements.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
