using System;
using System.IO;
using System.Net;
using System.Net.Mail;
using System.Net.Mime;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgEmailDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(60);

                // -----------------------------------------------------------------
                // 2. Render the first worksheet to SVG and keep it in memory.
                // -----------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg, // Export as SVG
                    OnePagePerSheet = true // One SVG per sheet
                    // SvgCssPrefix is obsolete; default is fine.
                };

                SheetRender renderer = new SheetRender(sheet, renderOptions);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Render the first (and only) page of the sheet.
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0; // Reset stream for reading later.

                    // -----------------------------------------------------------------
                    // 3. Build the email with a multipart/related body.
                    // -----------------------------------------------------------------
                    MailMessage message = new MailMessage
                    {
                        From = new MailAddress("sender@example.com"),
                        Subject = "Worksheet Exported as Inline SVG",
                        IsBodyHtml = true
                    };
                    message.To.Add(new MailAddress("recipient@example.com"));

                    // HTML body referencing the SVG via Content-ID.
                    string htmlBody = @"
<html>
  <body>
    <h2>Embedded Worksheet Image (SVG)</h2>
    <p>The following image is rendered directly from an Excel worksheet:</p>
    <img src=""cid:worksheetSvg"" alt=""Worksheet SVG"" />
  </body>
</html>";

                    // Create an AlternateView for the HTML part.
                    AlternateView htmlView = AlternateView.CreateAlternateViewFromString(
                        htmlBody,
                        null,
                        MediaTypeNames.Text.Html);

                    // Prepare the SVG as a linked resource.
                    ContentType svgContentType = new ContentType("image/svg+xml");
                    LinkedResource svgResource = new LinkedResource(svgStream, svgContentType)
                    {
                        ContentId = "worksheetSvg",
                        TransferEncoding = TransferEncoding.Base64
                        // Inline disposition is default for linked resources; no need to set explicitly.
                    };

                    // Attach the SVG to the HTML view; this makes the view a multipart/related.
                    htmlView.LinkedResources.Add(svgResource);
                    message.AlternateViews.Add(htmlView);

                    // -----------------------------------------------------------------
                    // 4. Send the email.
                    // -----------------------------------------------------------------
                    // NOTE: Adjust the SMTP host, port, and credentials as needed for your environment.
                    using (SmtpClient smtp = new SmtpClient("localhost", 25))
                    {
                        // If your SMTP server requires authentication, uncomment and set:
                        // smtp.Credentials = new NetworkCredential("username", "password");
                        // smtp.EnableSsl = true;

                        smtp.Send(message);
                        Console.WriteLine("Email sent successfully.");
                    }
                }
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}