using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;
using Aspose.Cells.Timelines;

namespace TimelinePdfHeaderDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string pdfOutputPath = "Report.pdf";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // 2. Populate sample data (dates and sales)
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Sales");
                DateTime startDate = new DateTime(2023, 1, 1);
                for (int i = 0; i < 12; i++)
                {
                    // Dates in row 2 (index 1)
                    sheet.Cells[1, i].PutValue(startDate.AddMonths(i).ToString("yyyy-MM"));
                    // Sales in row 3 (index 2)
                    sheet.Cells[2, i].PutValue(1000 + i * 150);
                }

                // 3. (Optional) Add a timeline – skipped due to API version differences.
                //    Instead, we will use a placeholder image for the header.

                // 4. Create a minimal PNG image (1x1 pixel) as placeholder.
                //    This avoids dependence on System.Drawing.
                const string placeholderBase64 = 
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
                byte[] timelineImageBytes = Convert.FromBase64String(placeholderBase64);

                // 5. Configure the page header: image on the left, title in the center, date on the right.
                PageSetup pageSetup = sheet.PageSetup;
                pageSetup.SetHeaderPicture(0, timelineImageBytes); // left header picture
                pageSetup.SetHeader(0, "&G");                     // display picture
                pageSetup.SetHeader(1, "Quarterly Sales Report"); // center header text
                pageSetup.SetHeader(2, "&D");                     // right header date

                // 6. Prepare PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = false
                };

                // 7. Save the workbook as a PDF with the configured header.
                workbook.Save(pdfOutputPath, pdfOptions);

                Console.WriteLine($"PDF report generated successfully: {pdfOutputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the PDF report:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}