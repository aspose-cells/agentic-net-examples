using System;
using System.IO;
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
            try
            {
                // 1. Create a workbook and add a simple chart
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data for the chart
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Sales");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(1500);
                sheet.Cells["B4"].PutValue(1800);

                // Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];
                chart.SetChartDataRange("A1:B4", true);

                // 2. Convert the chart to a JPEG image in memory
                using (MemoryStream imageStream = new MemoryStream())
                {
                    // Use the overload that accepts a stream and ImageType
                    chart.ToImage(imageStream, ImageType.Jpeg);
                    imageStream.Position = 0; // Reset stream position for reading later

                    // 3. Prepare the email with inline image
                    MailMessage message = new MailMessage();
                    message.From = new MailAddress("sender@example.com");
                    message.To.Add(new MailAddress("recipient@example.com"));
                    message.Subject = "Chart Embedded Inline in Email";

                    // HTML body referencing the image via Content-ID
                    string htmlBody = @"<html>
                                        <body>
                                            <h2>Sales Chart</h2>
                                            <p>Below is the chart generated from Aspose.Cells:</p>
                                            <img src=""cid:ChartImage"" alt=""Chart Image"" />
                                        </body>
                                      </html>";

                    // Create an AlternateView for HTML
                    AlternateView avHtml = AlternateView.CreateAlternateViewFromString(htmlBody, null, MediaTypeNames.Text.Html);

                    // Create a LinkedResource from the image stream
                    LinkedResource chartImage = new LinkedResource(imageStream, MediaTypeNames.Image.Jpeg);
                    chartImage.ContentId = "ChartImage";
                    chartImage.TransferEncoding = TransferEncoding.Base64;
                    chartImage.ContentType.MediaType = MediaTypeNames.Image.Jpeg;
                    chartImage.ContentType.Name = "ChartImage.jpg";

                    // Attach the LinkedResource to the AlternateView
                    avHtml.LinkedResources.Add(chartImage);

                    // Add the AlternateView to the message
                    message.AlternateViews.Add(avHtml);

                    // 4. Send the email (configure SMTP client as needed)
                    using (SmtpClient smtp = new SmtpClient("smtp.example.com", 587))
                    {
                        // If your SMTP server requires authentication, set credentials:
                        // smtp.Credentials = new System.Net.NetworkCredential("username", "password");
                        smtp.EnableSsl = true;

                        Console.WriteLine("Sending email...");
                        smtp.Send(message);
                        Console.WriteLine("Email sent successfully.");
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