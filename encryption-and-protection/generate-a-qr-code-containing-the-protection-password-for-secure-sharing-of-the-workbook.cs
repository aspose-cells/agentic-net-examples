// Title: Embed a QR‑code image of a workbook protection password into an Excel file with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells protect Excel workbook with password and embed QR code image | How to insert a PNG picture from a FileStream into cell B2 using Aspose.Cells | Aspose.Cells example for adding a QR code that contains the workbook password | Save a password‑protected workbook with an embedded QR code using Aspose.Cells .NET | Insert image at specific cell in Excel worksheet with Aspose.Cells C#
// Tags: protect workbook with password Aspose.Cells | insert picture from FileStream Aspose.Cells | embed QR code image Excel worksheet C# | add picture to cell B2 Aspose.Cells | save protected workbook with QR code Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The C# program creates a new workbook, applies full protection using a specified password, checks for a QR‑code PNG file, inserts the image at cell B2 of the first worksheet via a FileStream, adds explanatory notes, and saves the file as a password‑protected Excel workbook with the QR code embedded.
class Program
{
    static void Main()
    {
        try
        {
            // Password that protects the workbook and will be encoded in the QR code
            const string protectionPassword = "Secret123!";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Protect the workbook (structure and windows) with the password
            workbook.Protect(ProtectionType.All, protectionPassword);

            // Path to the QR code image (must exist in the executable folder)
            const string qrImagePath = "qr.png";

            // Insert the QR code image into the first worksheet at cell B2 (row 1, column 1) if the file exists
            if (File.Exists(qrImagePath))
            {
                using (FileStream fs = new FileStream(qrImagePath, FileMode.Open, FileAccess.Read))
                {
                    // Add picture from the stream; Add returns the picture index
                    int pictureIndex = workbook.Worksheets[0].Pictures.Add(1, 1, fs);
                    Picture picture = workbook.Worksheets[0].Pictures[pictureIndex];
                    picture.Name = "PasswordQR";
                }
            }
            else
            {
                Console.WriteLine($"QR code image file '{qrImagePath}' not found. Skipping image insertion.");
            }

            // Add explanatory notes
            Cells cells = workbook.Worksheets[0].Cells;
            cells["A1"].PutValue("Workbook is password protected.");
            cells["A2"].PutValue("Scan the QR code to retrieve the password.");

            // Save the workbook
            const string outputPath = "ProtectedWorkbookWithQR.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine($"Password protection enabled with password: {protectionPassword}");
            Console.WriteLine("QR code containing the password has been embedded in the workbook (if the image file was present).");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
