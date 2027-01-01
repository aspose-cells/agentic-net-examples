// Title: Generate HTML from an Excel workbook with Aspose.Cells and send it as a newsletter email using System.Net.Mail in C#
// Common Searches: C# convert Excel workbook to HTML string using Aspose.Cells | send HTML newsletter email with System.Net.Mail in .NET | load SMTP host, port and credentials from environment variables in C# | export all worksheets to HTML for email body with Aspose.Cells | create multipart email with HTML and plain‑text alternatives in C#
// Tags: Aspose.Cells export workbook as HTML | System.Net.Mail send HTML email C# | SMTP configuration via environment variables .NET | HTML newsletter generation from Excel data | C# email with HTML and plain‑text alternate views

using System;
using System.IO;
using System.Net;
using System.Net.Mail;
using System.Text;
using Aspose.Cells;

// The example loads an Excel file with Aspose.Cells, converts the workbook to an HTML string using HtmlSaveOptions, and sends that HTML as the body of a newsletter email via System.Net.Mail. SMTP server details, credentials, and sender/recipient addresses are read from environment variables, and a plain‑text alternate view is added for non‑HTML mail clients.
class Program
{
    static void Main(string[] args)
    {
        // Paths and email configuration
        const string excelFilePath = "NewsletterData.xlsx"; // input Excel file
        const string smtpHostEnv = "SMTP_HOST";
        const string smtpPortEnv = "SMTP_PORT";
        const string smtpUserEnv = "SMTP_USER";
        const string smtpPassEnv = "SMTP_PASS";
        const string fromAddressEnv = "MAIL_FROM";
        const string toAddressEnv = "MAIL_TO";

        try
        {
            // Validate input Excel file
            if (!File.Exists(excelFilePath))
                throw new FileNotFoundException($"Excel file not found: {excelFilePath}");

            // Load workbook
            Workbook workbook = new Workbook(excelFilePath);

            // Prepare HTML save options (default options are sufficient for most newsletters)
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Export grid lines if desired
                ExportGridLines = true,
                // Export the active worksheet only (set to false to include all worksheets)
                ExportActiveWorksheetOnly = false,
                // Use UTF-8 encoding
                Encoding = Encoding.UTF8
            };

            // Convert workbook to HTML string using a memory stream
            string htmlBody;
            using (MemoryStream htmlStream = new MemoryStream())
            {
                workbook.Save(htmlStream, htmlOptions);
                htmlBody = Encoding.UTF8.GetString(htmlStream.ToArray());
            }

            // Retrieve SMTP configuration from environment variables
            string smtpHost = Environment.GetEnvironmentVariable(smtpHostEnv);
            string smtpPortStr = Environment.GetEnvironmentVariable(smtpPortEnv);
            string smtpUser = Environment.GetEnvironmentVariable(smtpUserEnv);
            string smtpPass = Environment.GetEnvironmentVariable(smtpPassEnv);
            string fromAddress = Environment.GetEnvironmentVariable(fromAddressEnv);
            string toAddress = Environment.GetEnvironmentVariable(toAddressEnv);

            if (string.IsNullOrWhiteSpace(smtpHost) ||
                string.IsNullOrWhiteSpace(smtpPortStr) ||
                string.IsNullOrWhiteSpace(fromAddress) ||
                string.IsNullOrWhiteSpace(toAddress))
            {
                throw new InvalidOperationException("SMTP configuration environment variables are missing or incomplete.");
            }

            if (!int.TryParse(smtpPortStr, out int smtpPort))
                throw new InvalidOperationException($"Invalid SMTP port value: {smtpPortStr}");

            // Create the email message
            using (MailMessage message = new MailMessage())
            {
                message.From = new MailAddress(fromAddress);
                message.To.Add(new MailAddress(toAddress));
                message.Subject = "Monthly Newsletter";
                message.Body = htmlBody;
                message.IsBodyHtml = true;

                // Optional: add a plain‑text alternate view for clients that do not support HTML
                AlternateView plainView = AlternateView.CreateAlternateViewFromString(
                    "Your email client does not support HTML content.",
                    Encoding.UTF8,
                    "text/plain");
                message.AlternateViews.Add(plainView);

                // Configure and send via SMTP
                using (SmtpClient smtpClient = new SmtpClient(smtpHost, smtpPort))
                {
                    smtpClient.EnableSsl = true; // Most modern SMTP servers require SSL/TLS

                    if (!string.IsNullOrWhiteSpace(smtpUser) && !string.IsNullOrWhiteSpace(smtpPass))
                    {
                        smtpClient.Credentials = new NetworkCredential(smtpUser, smtpPass);
                    }
                    else
                    {
                        // If credentials are not supplied, use default credentials (may work for local relay)
                        smtpClient.UseDefaultCredentials = true;
                    }

                    Console.WriteLine("Sending newsletter email...");
                    smtpClient.Send(message);
                    Console.WriteLine("Email sent successfully.");
                }
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
