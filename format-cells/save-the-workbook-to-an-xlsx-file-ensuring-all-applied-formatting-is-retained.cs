// Title: Save an Aspose.Cells workbook to XLSX with all cell formatting retained using C#
// Common Searches: how to export a workbook to XLSX with styles using Aspose.Cells C# | Aspose.Cells C# keep header formatting when saving Excel file | preserve number format and borders when saving XLSX with Aspose.Cells | C# Aspose.Cells save workbook after applying auto‑fit columns | save formatted Excel workbook to file path using Aspose.Cells SaveFormat.Xlsx
// Tags: save workbook to XLSX Aspose.Cells C# | retain cell styling on Excel export | header row formatting with Aspose.Cells | currency column number format Aspose.Cells | auto‑fit columns before workbook save

using System;
using System.IO;
using Aspose.Cells;
using System.Drawing;

// The program loads or creates an Excel workbook, adds sample data, applies bold header styling with a light‑blue background and borders, formats the price column as currency, auto‑fits columns, and saves the file as an XLSX while preserving all applied formatting.
class Program
{
    static void Main()
    {
        // Define input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output_formatted.xlsx";

        Workbook workbook = null;

        try
        {
            // Load existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                workbook = new Workbook(inputPath);
            }
            else
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook.");
                workbook = new Workbook();
            }

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data (if the sheet is empty)
            if (sheet.Cells.MaxDataRow <= 0 && sheet.Cells.MaxDataColumn <= 0)
            {
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(0.80);
            }

            // Apply formatting to the header row (A1:B1)
            Style headerStyle = workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightBlue;
            headerStyle.Pattern = BackgroundType.Solid;
            headerStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            headerStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;

            StyleFlag headerFlag = new StyleFlag
            {
                FontBold = true,
                CellShading = true,
                Borders = true
            };

            // Apply the style to the range A1:B1
            Aspose.Cells.Range headerRange = sheet.Cells.CreateRange("A1:B1");
            headerRange.ApplyStyle(headerStyle, headerFlag);

            // Apply number format to the price column (B column)
            Style priceStyle = workbook.CreateStyle();
            priceStyle.Number = 10; // Currency format with two decimal places
            StyleFlag priceFlag = new StyleFlag { NumberFormat = true };
            int lastRow = sheet.Cells.MaxDataRow + 1;
            Aspose.Cells.Range priceRange = sheet.Cells.CreateRange($"B2:B{lastRow}");
            priceRange.ApplyStyle(priceStyle, priceFlag);

            // Auto-fit columns to display content nicely
            sheet.AutoFitColumns();

            // Save the workbook to XLSX ensuring all formatting is retained
            Console.WriteLine($"Saving formatted workbook to \"{outputPath}\"...");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine("Workbook saved successfully with all formatting preserved.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
        }
        finally
        {
            // Clean up resources
            workbook?.Dispose();
        }
    }
}
