// Title: Render an Excel workbook to a high‑resolution TIFF image and send it as an email attachment with Aspose.Cells for .NET
// Common Searches: C# convert Excel file to TIFF using Aspose.Cells and attach to MailMessage | How to render a workbook as a 300 DPI TIFF with LZW compression in .NET | Send generated TIFF image from Excel conversion via SmtpClient in C# | Aspose.Cells render workbook to single TIFF file for email distribution | Configure SMTP client from environment variables for sending Excel‑to‑TIFF email
// Tags: Aspose.Cells workbook rendering to TIFF | ImageOrPrintOptions LZW compression TIFF | WorkbookRender ToImage single TIFF output | C# SmtpClient email attachment of generated image | environment variable SMTP configuration .NET

using System;
using System.IO;
using System.Net;
using System.Net.Mail;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsEmailAttachmentDemo
{
    // The example loads an Excel workbook with Aspose.Cells, renders the entire workbook to a 24‑bit LZW‑compressed TIFF at 300 dpi using ImageOrPrintOptions, saves the image, then creates a MailMessage, attaches the TIFF file, and sends the email via SmtpClient configured from environment variables.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Define file paths
            // -----------------------------------------------------------------
            const string inputWorkbookPath = "input.xlsx";   // Excel file to be converted
            const string outputTiffPath    = "output.tiff"; // Resulting TIFF image

            // -----------------------------------------------------------------
            // 2. Validate input file existence
            // -----------------------------------------------------------------
            if (!File.Exists(inputWorkbookPath))
            {
                Console.Error.WriteLine($"Error: Input workbook \"{inputWorkbookPath}\" not found.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 3. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(inputWorkbookPath);

                // -----------------------------------------------------------------
                // 4. Configure image rendering options for TIFF
                // -----------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    // 24‑bit color depth gives a high‑quality image; change if needed
                    TiffColorDepth = Aspose.Cells.Rendering.ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // -----------------------------------------------------------------
                // 5. Render the entire workbook to a single TIFF file
                // -----------------------------------------------------------------
                WorkbookRender renderer = new WorkbookRender(workbook, renderOptions);
                renderer.ToImage(outputTiffPath);   // Renders whole workbook as TIFF

                Console.WriteLine($"Workbook successfully rendered to TIFF: {outputTiffPath}");

                // -----------------------------------------------------------------
                // 6. Prepare e‑mail parameters (read from environment variables)
                // -----------------------------------------------------------------
                string smtpHost   = Environment.GetEnvironmentVariable("SMTP_HOST");
                string smtpPortStr = Environment.GetEnvironmentVariable("SMTP_PORT");
                string smtpUser   = Environment.GetEnvironmentVariable("SMTP_USER");
                string smtpPass   = Environment.GetEnvironmentVariable("SMTP_PASS");
                string emailFrom  = Environment.GetEnvironmentVariable("EMAIL_FROM");
                string emailTo    = Environment.GetEnvironmentVariable("EMAIL_TO");

                if (string.IsNullOrWhiteSpace(smtpHost) ||
                    string.IsNullOrWhiteSpace(smtpPortStr) ||
                    string.IsNullOrWhiteSpace(emailFrom) ||
                    string.IsNullOrWhiteSpace(emailTo))
                {
                    Console.Error.WriteLine("Error: One or more required e‑mail environment variables are missing.");
                    Console.Error.WriteLine("Required variables: SMTP_HOST, SMTP_PORT, EMAIL_FROM, EMAIL_TO");
                    return;
                }

                if (!int.TryParse(smtpPortStr, out int smtpPort))
                {
                    Console.Error.WriteLine("Error: SMTP_PORT must be a valid integer.");
                    return;
                }

                // -----------------------------------------------------------------
                // 7. Build the e‑mail message
                // -----------------------------------------------------------------
                using (MailMessage message = new MailMessage())
                {
                    message.From = new MailAddress(emailFrom);
                    message.To.Add(new MailAddress(emailTo));
                    message.Subject = "Converted TIFF Image from Excel Workbook";
                    message.Body = "Please find the attached TIFF image generated from the Excel workbook.";

                    // Attach the TIFF file
                    Attachment tiffAttachment = new Attachment(outputTiffPath);
                    message.Attachments.Add(tiffAttachment);

                    // -----------------------------------------------------------------
                    // 8. Configure and send via SmtpClient
                    // -----------------------------------------------------------------
                    using (SmtpClient smtpClient = new SmtpClient(smtpHost, smtpPort))
                    {
                        // If credentials are supplied, use them; otherwise rely on default credentials
                        if (!string.IsNullOrWhiteSpace(smtpUser) && !string.IsNullOrWhiteSpace(smtpPass))
                        {
                            smtpClient.Credentials = new NetworkCredential(smtpUser, smtpPass);
                        }
                        else
                        {
                            smtpClient.UseDefaultCredentials = true;
                        }

                        // Enable TLS if the server requires it (common for port 587)
                        smtpClient.EnableSsl = true;

                        Console.WriteLine("Sending e‑mail...");
                        smtpClient.Send(message);
                        Console.WriteLine("E‑mail sent successfully.");
                    }
                }
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 9. Global exception handling – do not hide failures
                // -----------------------------------------------------------------
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
