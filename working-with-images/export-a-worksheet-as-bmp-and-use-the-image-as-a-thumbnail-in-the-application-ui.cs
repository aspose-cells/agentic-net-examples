// Title: Export an Excel worksheet to a BMP file and use it as a thumbnail in a C# .NET UI with Aspose.Cells
// Common Searches: how to render an Excel worksheet to BMP using Aspose.Cells in C# | create bitmap thumbnail from Excel sheet for Windows Forms UI with Aspose.Cells | C# generate BMP image of a worksheet for application thumbnail | set page setup and export worksheet as BMP for UI preview Aspose.Cells | use SheetRender to save Excel worksheet as BMP file in .NET | configure ImageOrPrintOptions for BMP export of Excel data
// Tags: Worksheet BMP image generation Aspose.Cells | SheetRender bitmap rendering C# | ImageOrPrintOptions BMP export Aspose.Cells | Excel sheet thumbnail creation .NET | Fit-to-page BMP export for UI preview

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetBmpThumbnailDemo
{
    // The sample creates a workbook, fills the first worksheet with product data, configures page setup and ImageOrPrintOptions for BMP output at 150 dpi, renders the sheet to a temporary BMP file using SheetRender, and provides the file path for use as a UI thumbnail in a .NET application.
    class Program
    {
        [STAThread]
        static void Main()
        {
            try
            {
                // Create a workbook and populate it with sample data.
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];
                    PopulateSampleData(sheet);

                    // Configure page setup (optional).
                    PageSetup pageSetup = sheet.PageSetup;
                    pageSetup.PrintArea = "A1:E10";
                    pageSetup.SetFitToPages(1, 1); // Fit all data on one page.

                    // Prepare image rendering options.
                    ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                    {
                        ImageType = Aspose.Cells.Drawing.ImageType.Bmp, // Export as BMP.
                        OnePagePerSheet = true,                         // Render the whole sheet as a single page.
                        HorizontalResolution = 150,
                        VerticalResolution = 150
                    };

                    // Render the worksheet to a BMP file.
                    string bmpFilePath = Path.Combine(Path.GetTempPath(), "WorksheetThumbnail.bmp");
                    SheetRender sheetRender = null;
                    try
                    {
                        sheetRender = new SheetRender(sheet, renderOptions);
                        sheetRender.ToImage(0, bmpFilePath);
                        Console.WriteLine($"Worksheet rendered and saved as BMP: {bmpFilePath}");
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Failed to render or save BMP file: {ex.Message}");
                    }
                    finally
                    {
                        sheetRender?.Dispose();
                    }
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
            }
        }

        /// <param name="sheet">Worksheet to fill.</param>
        private static void PopulateSampleData(Worksheet sheet)
        {
            Cells cells = sheet.Cells;

            // Header row.
            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Category");
            cells["C1"].PutValue("Quantity");
            cells["D1"].PutValue("Unit Price");
            cells["E1"].PutValue("Total");

            // Sample rows.
            string[,] data = new string[,]
            {
                { "Apple", "Fruit", "120", "0.50" },
                { "Banana", "Fruit", "80", "0.30" },
                { "Carrot", "Vegetable", "150", "0.20" },
                { "Detergent", "Household", "40", "3.00" },
                { "Eggs", "Dairy", "200", "0.10" }
            };

            for (int i = 0; i < data.GetLength(0); i++)
            {
                int row = i + 1; // Data starts at row 2 (index 1)
                cells[row, 0].PutValue(data[i, 0]); // Product
                cells[row, 1].PutValue(data[i, 1]); // Category
                cells[row, 2].PutValue(int.Parse(data[i, 2])); // Quantity
                cells[row, 3].PutValue(double.Parse(data[i, 3])); // Unit Price
                // Formula for Total = Quantity * Unit Price
                cells[row, 4].Formula = $"=C{row + 1}*D{row + 1}";
            }

            // Add a total sum row.
            int totalRow = data.GetLength(0) + 1;
            cells[totalRow, 3].PutValue("Grand Total:");
            cells[totalRow, 4].Formula = $"=SUM(E2:E{totalRow + 1})";

            // Recalculate formulas so that the workbook has up‑to‑date values.
            sheet.Workbook.CalculateFormula();
        }
    }
}
