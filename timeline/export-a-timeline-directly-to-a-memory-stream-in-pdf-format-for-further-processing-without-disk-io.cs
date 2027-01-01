using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;          // For ChartType enum
using Aspose.Cells.Rendering;      // For PdfSaveOptions

namespace ExportTimelineToPdfInMemory
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and populate it with sample data.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SalesData";

                // Header
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Revenue");

                // Sample data
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] revenue = { 12000, 15000, 13000, 17000, 16000, 18000 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 2, 0].PutValue(months[i]);   // Column A
                    sheet.Cells[i + 2, 1].PutValue(revenue[i]); // Column B
                }

                // 2. Add a simple line chart.
                int chartIndex = sheet.Charts.Add(ChartType.Line, 8, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B7", true);
                chart.NSeries.CategoryData = "A2:A7";
                chart.Title.Text = "Revenue Over Months";

                // 3. Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                // 4. Export the workbook (including the chart) to a MemoryStream as PDF.
                using (MemoryStream pdfStream = new MemoryStream())
                {
                    // Save to the stream using PDF options.
                    workbook.Save(pdfStream, pdfOptions);

                    // Reset the stream position for further reading.
                    pdfStream.Position = 0;

                    // 5. Demonstrate processing the PDF bytes in memory.
                    byte[] pdfBytes = pdfStream.ToArray();
                    Console.WriteLine($"PDF generated in memory. Size: {pdfBytes.Length} bytes.");

                    // Copy to a second stream as an example.
                    using (MemoryStream copyStream = new MemoryStream())
                    {
                        pdfStream.CopyTo(copyStream);
                        Console.WriteLine($"Copied PDF to a second stream. Length: {copyStream.Length} bytes.");
                    }

                    // The PDF bytes (pdfBytes) can now be returned or transmitted as needed.
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}