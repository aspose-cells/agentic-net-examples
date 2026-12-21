// Title: How to format worksheet cells with Japanese era dates and export the workbook to PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# format cells with Japanese era (ggge) date style | Create PDF from workbook that contains Japanese era formatted dates using Aspose.Cells | Set custom number format for Japanese era in an Excel worksheet with Aspose.Cells .NET | Export Gregorian dates as Japanese era dates to PDF with PdfSaveOptions in C# | Apply Japanese era date style to a range and save as PDF/A-1b using Aspose.Cells
// Tags: Japanese era custom number format Aspose.Cells | apply style to cell range Aspose.Cells | export workbook to PDF/A-1b Aspose.Cells | PdfSaveOptions one page per sheet C# | date localization ggge format Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Saving;

namespace JapaneseEraPdfExport
{
    // The example creates a new workbook, inserts Gregorian dates, defines a custom style using the Japanese era number format "[$-ja-JP]ggge\"年\"m\"月\"d\"日\"", applies the style to a specific range, configures PdfSaveOptions for PDF/A-1b compliance with one page per sheet, and saves the result as a PDF file, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample Gregorian dates in column A
                DateTime[] sampleDates = new DateTime[]
                {
                    new DateTime(2023, 4, 1),   // Reiwa 5
                    new DateTime(2019, 5, 1),   // Reiwa 1
                    new DateTime(1989, 1, 8),   // Heisei 1
                    new DateTime(1926, 12, 25), // Showa 1
                    new DateTime(1912, 7, 30)   // Taisho 1
                };

                for (int i = 0; i < sampleDates.Length; i++)
                {
                    // Insert Gregorian date value
                    Cell cell = sheet.Cells[i, 0]; // Column A
                    cell.PutValue(sampleDates[i]);

                    // Optional label in column B
                    sheet.Cells[i, 1].PutValue($"Sample {i + 1}");
                }

                // Create a style that formats dates using Japanese era
                Style eraStyle = workbook.CreateStyle();
                eraStyle.Custom = "[$-ja-JP]ggge\"年\"m\"月\"d\"日\"";

                // Apply the style to the range A1:A5
                Aspose.Cells.Range dateRange = sheet.Cells.CreateRange("A1:A5");
                StyleFlag flag = new StyleFlag { NumberFormat = true };
                dateRange.ApplyStyle(eraStyle, flag);

                // Output formatted values to console (optional)
                Console.WriteLine("Formatted dates in Japanese era:");
                for (int i = 0; i < sampleDates.Length; i++)
                {
                    Console.WriteLine($"Cell A{i + 1}: {sheet.Cells[i, 0].StringValue}");
                }

                // Set PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };

                // Save workbook as PDF
                string outputPdfPath = "JapaneseEraDates.pdf";
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
