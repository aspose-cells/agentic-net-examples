using System;
using System.IO;
using System.Net;
using System.Net.Mail;
using System.Net.Mime;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgEmailDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            const string workbookPath = "input.xlsx";   // source workbook (must exist)
            const string smtpHost = "smtp.example.com"; // your SMTP server
            const int smtpPort = 587;                    // typical port for TLS
            const string smtpUser = "user@example.com";  // SMTP credentials
            const string smtpPass = "password";          // SMTP credentials

            try
            {
                // ------------------------------------------------------------
                // 1. Load or create a workbook
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from '{workbookPath}'.");
                }
                else
                {
                    // If the file does not exist, create a simple workbook on the fly
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "DemoSheet";
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(1.20);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(0.80);
                    Console.WriteLine("Created a demo workbook in memory.");
                }

                // ------------------------------------------------------------
                // 2. Render the first worksheet to SVG (in-memory)
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true
                };

                SheetRender renderer = new SheetRender(workbook.Worksheets[0], imgOptions);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0; // rewind for reading

                    // ------------------------------------------------------------
                    // 3. Build the e‑mail with multipart/related
                    // ------------------------------------------------------------
                    using (MailMessage mail = new MailMessage())
                    {
                        mail.From = new MailAddress("sender@example.com");
                        mail.Subject = "Worksheet as Inline SVG";
                        mail.IsBodyHtml = true;
                        mail.To.Add("recipient@example.com");

                        // HTML body referencing the SVG via Content‑ID (cid)
                        const string contentId = "worksheetSvg";
                        string htmlBody = $@"
<html>
  <body>
    <h2>Embedded Worksheet Image (SVG)</h2>
    <img src=""cid:{contentId}"" alt=""Worksheet SVG""/>
  </body>
</html>";

                        // Create an AlternateView for the HTML part
                        AlternateView htmlView = AlternateView.CreateAlternateViewFromString(
                            htmlBody,
                            null,
                            MediaTypeNames.Text.Html);

                        // Create a LinkedResource for the SVG image
                        LinkedResource svgResource = new LinkedResource(svgStream, "image/svg+xml")
                        {
                            ContentId = contentId,
                            TransferEncoding = TransferEncoding.Base64
                            // No need to set ContentDisposition; LinkedResource is inline by default
                        };

                        // Attach the SVG to the HTML view
                        htmlView.LinkedResources.Add(svgResource);
                        mail.AlternateViews.Add(htmlView);

                        // ------------------------------------------------------------
                        // 4. Send the e‑mail (optional – you can comment out if not needed)
                        // ------------------------------------------------------------
                        try
                        {
                            using (SmtpClient smtp = new SmtpClient(smtpHost, smtpPort))
                            {
                                smtp.EnableSsl = true;
                                smtp.Credentials = new NetworkCredential(smtpUser, smtpPass);

                                Console.WriteLine("Sending e‑mail...");
                                smtp.Send(mail);
                                Console.WriteLine("E‑mail sent successfully.");
                            }
                        }
                        catch (Exception smtpEx)
                        {
                            Console.Error.WriteLine("Failed to send e‑mail:");
                            Console.Error.WriteLine(smtpEx.ToString());
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                // Output full details for any unexpected errors
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}