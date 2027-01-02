using System;
using System.IO;
using System.Net;
using System.Net.Mail;
using System.Net.Mime;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsEmailChart
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - SMTP host (e.g. smtp.gmail.com)
            // 1 - SMTP port (e.g. 587)
            // 2 - Sender e‑mail address
            // 3 - Recipient e‑mail address
            // 4 - E‑mail subject
            // 5 - Optional plain‑text body (HTML will be generated automatically)
            if (args.Length < 5)
            {
                Console.WriteLine("Usage: AsposeCellsEmailChart <smtpHost> <smtpPort> <fromEmail> <toEmail> <subject> [bodyText]");
                return;
            }

            string smtpHost = args[0];
            if (!int.TryParse(args[1], out int smtpPort))
            {
                Console.WriteLine("Invalid SMTP port number.");
                return;
            }

            string fromEmail = args[2];
            string toEmail = args[3];
            string subject = args[4];
            string bodyText = args.Length >= 6 ? args[5] : "Please see the chart below.";

            // Optional: read credentials from environment variables
            string smtpUser = Environment.GetEnvironmentVariable("SMTP_USER");
            string smtpPass = Environment.GetEnvironmentVariable("SMTP_PASS");

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook with sample data and a chart
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["A4"].PutValue("Banana");

                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(800);
                sheet.Cells["B4"].PutValue(1500);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.SetChartDataRange("A1:B4", true);

                // -------------------------------------------------
                // 2. Convert the chart to a JPEG image in memory
                // -------------------------------------------------
                using (MemoryStream imageStream = new MemoryStream())
                {
                    try
                    {
                        // Use ImageOrPrintOptions to specify JPEG format
                        ImageOrPrintOptions options = new ImageOrPrintOptions
                        {
                            ImageType = ImageType.Jpeg
                        };
                        chart.ToImage(imageStream, options);
                    }
                    catch (Exception imgEx)
                    {
                        Console.WriteLine("Failed to convert chart to image: " + imgEx.Message);
                        return;
                    }

                    if (imageStream.Length == 0)
                    {
                        Console.WriteLine("Chart conversion returned an empty image stream.");
                        return;
                    }

                    // Reset stream position for later reading
                    imageStream.Position = 0;

                    // -------------------------------------------------
                    // 3. Build the e‑mail with an inline image
                    // -------------------------------------------------
                    MailMessage message = new MailMessage
                    {
                        From = new MailAddress(fromEmail),
                        Subject = subject,
                        IsBodyHtml = true
                    };
                    message.To.Add(new MailAddress(toEmail));

                    // Create HTML body that references the image via Content‑ID
                    string contentId = "ChartImage";
                    string htmlBody = $@"
<html>
<head></head>
<body>
    <p>{WebUtility.HtmlEncode(bodyText)}</p>
    <img src=""cid:{contentId}"" alt=""Chart"" />
</body>
</html>";

                    // Create an AlternateView for the HTML body
                    AlternateView avHtml = AlternateView.CreateAlternateViewFromString(htmlBody, null, MediaTypeNames.Text.Html);

                    // Create a LinkedResource from the image stream
                    LinkedResource chartResource = new LinkedResource(imageStream, MediaTypeNames.Image.Jpeg)
                    {
                        ContentId = contentId,
                        TransferEncoding = TransferEncoding.Base64,
                        ContentLink = new Uri($"cid:{contentId}")
                    };

                    // Attach the resource to the HTML view
                    avHtml.LinkedResources.Add(chartResource);
                    message.AlternateViews.Add(avHtml);

                    // -------------------------------------------------
                    // 4. Send the e‑mail via SMTP
                    // -------------------------------------------------
                    using (SmtpClient smtp = new SmtpClient(smtpHost, smtpPort))
                    {
                        smtp.EnableSsl = true; // Most modern SMTP servers require SSL/TLS
                        if (!string.IsNullOrEmpty(smtpUser) && !string.IsNullOrEmpty(smtpPass))
                        {
                            smtp.Credentials = new NetworkCredential(smtpUser, smtpPass);
                        }
                        else
                        {
                            smtp.UseDefaultCredentials = true;
                        }

                        smtp.Send(message);
                        Console.WriteLine("E‑mail sent successfully.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}