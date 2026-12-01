// Title: Export an Excel worksheet to PDF while preserving cell background colors and borders with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet to PDF keeping cell background colors | Convert styled Excel sheet to PDF with borders using Aspose.Cells .NET | PdfSaveOptions preserve cell formatting during Excel to PDF conversion | How to retain exact worksheet layout when saving as PDF with Aspose.Cells | Export Excel to PDF PDF/A‑1b compliance while keeping styles in C#
// Tags: Aspose.Cells PDF export cell styles | preserve worksheet formatting PDF conversion | PdfSaveOptions background color retention | Excel to PDF visual fidelity .NET | C# styled worksheet PDF output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorksheetToPdf
{
    // The example creates or loads an Excel workbook, applies header background colors, borders, and alternating row shading, then uses Aspose.Cells PdfSaveOptions (including OnePagePerSheet = false and PDF/A‑1b compliance) to save the worksheet as a PDF that retains the original cell colors and borders.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel and output PDF
            string excelPath = "SampleData.xlsx";
            string pdfPath = "WorksheetExport.pdf";

            try
            {
                Workbook workbook;

                // If the sample Excel file does not exist, create one with styled cells
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Input file \"{excelPath}\" not found. Creating a sample workbook...");

                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "StyledSheet";

                    // Populate some data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Laptop");
                    sheet.Cells["B2"].PutValue(1299.99);
                    sheet.Cells["A3"].PutValue("Smartphone");
                    sheet.Cells["B3"].PutValue(799.49);
                    sheet.Cells["A4"].PutValue("Tablet");
                    sheet.Cells["B4"].PutValue(499.00);

                    // Apply background colors to header
                    Style headerStyle = workbook.CreateStyle();
                    headerStyle.ForegroundColor = System.Drawing.Color.LightBlue;
                    headerStyle.Pattern = BackgroundType.Solid;
                    headerStyle.Font.IsBold = true;
                    headerStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;
                    headerStyle.Borders[BorderType.BottomBorder].Color = System.Drawing.Color.DarkBlue;

                    for (int col = 0; col < 2; col++)
                    {
                        sheet.Cells[0, col].SetStyle(headerStyle);
                    }

                    // Apply borders and alternating row colors
                    for (int row = 1; row <= 4; row++)
                    {
                        for (int col = 0; col < 2; col++)
                        {
                            Cell cell = sheet.Cells[row, col];
                            // Border
                            cell.SetStyle(CreateBorderStyle(workbook));

                            // Alternate background
                            if (row % 2 == 0)
                            {
                                Style altStyle = workbook.CreateStyle();
                                altStyle.ForegroundColor = System.Drawing.Color.LightYellow;
                                altStyle.Pattern = BackgroundType.Solid;
                                cell.SetStyle(altStyle);
                            }
                        }
                    }

                    // Save the sample workbook for future runs
                    workbook.Save(excelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created at \"{excelPath}\".");
                }
                else
                {
                    // Load existing workbook
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded workbook from \"{excelPath}\".");
                }

                // Configure PDF save options to ensure visual fidelity
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Preserve the exact layout of each worksheet
                    OnePagePerSheet = false,
                    // Set PDF/A compliance (optional)
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Worksheet exported successfully to \"{pdfPath}\" with background colors and borders preserved.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static Style CreateBorderStyle(Workbook workbook)
        {
            Style style = workbook.CreateStyle();
            style.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thin;
            style.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thin;

            style.Borders[BorderType.LeftBorder].Color = System.Drawing.Color.Black;
            style.Borders[BorderType.RightBorder].Color = System.Drawing.Color.Black;
            style.Borders[BorderType.TopBorder].Color = System.Drawing.Color.Black;
            style.Borders[BorderType.BottomBorder].Color = System.Drawing.Color.Black;

            return style;
        }
    }
}
