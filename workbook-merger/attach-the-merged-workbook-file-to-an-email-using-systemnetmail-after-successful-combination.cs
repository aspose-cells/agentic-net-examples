using System;
using System.IO;
using System.Net;
using System.Net.Mail;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Define the source workbook files to be merged.
        // Ensure these files exist in the same directory as the executable or provide full paths.
        string[] sourceFiles = new string[]
        {
            "input1.xlsx",
            "input2.xlsx",
            "input3.xlsx"
        };

        // Validate that all source files exist before proceeding.
        foreach (string file in sourceFiles)
        {
            if (!File.Exists(file))
            {
                Console.Error.WriteLine($"Source file not found: {file}");
                return;
            }
        }

        try
        {
            // Load the first workbook as the base for merging.
            Workbook mergedWorkbook = new Workbook(sourceFiles[0]);

            // Append worksheets from the remaining workbooks.
            for (int i = 1; i < sourceFiles.Length; i++)
            {
                Workbook tempWorkbook = new Workbook(sourceFiles[i]);
                foreach (Worksheet ws in tempWorkbook.Worksheets)
                {
                    // Add a copy of each worksheet to the merged workbook.
                    // Use worksheet name overload to avoid type mismatch.
                    mergedWorkbook.Worksheets.AddCopy(ws.Name);
                }
            }

            // Save the merged workbook to a temporary location.
            string mergedFilePath = Path.Combine(Path.GetTempPath(), "MergedWorkbook.xlsx");
            mergedWorkbook.Save(mergedFilePath, SaveFormat.Xlsx);
            Console.WriteLine($"Merged workbook saved to: {mergedFilePath}");

            // Verify that the merged file was created before attempting to email it.
            if (!File.Exists(mergedFilePath))
            {
                Console.Error.WriteLine("Merged workbook file was not created.");
                return;
            }

            // Prepare and send the email with the merged workbook attached.
            try
            {
                using (MailMessage mail = new MailMessage())
                {
                    mail.From = new MailAddress("sender@example.com"); // replace with actual sender
                    mail.To.Add("recipient@example.com"); // replace with actual recipient
                    mail.Subject = "Merged Workbook Attachment";
                    mail.Body = "Please find the merged workbook attached.";
                    mail.IsBodyHtml = false;

                    // Attach the merged workbook file.
                    using (Attachment attachment = new Attachment(mergedFilePath))
                    {
                        mail.Attachments.Add(attachment);

                        // Configure the SMTP client.
                        using (SmtpClient smtpClient = new SmtpClient("smtp.example.com", 587) // replace with actual SMTP host and port
                        {
                            Credentials = new NetworkCredential("smtp_user", "smtp_password"), // replace with real credentials
                            EnableSsl = true,
                            DeliveryMethod = SmtpDeliveryMethod.Network,
                            Timeout = 10000
                        })
                        {
                            // Send the email.
                            smtpClient.Send(mail);
                            Console.WriteLine("Email sent successfully with the merged workbook attached.");
                        }
                    }
                }
            }
            catch (Exception emailEx)
            {
                Console.Error.WriteLine("Failed to send email:");
                Console.Error.WriteLine(emailEx.Message);
                Console.Error.WriteLine(emailEx.StackTrace);
            }
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}