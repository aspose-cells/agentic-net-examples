// Title: Insert a clickable signature line linked to a LinkedIn profile in an Excel .xlsx file using Aspose.Cells for .NET (C#)
// Common Searches: how to embed a signature line with a LinkedIn hyperlink in an Excel workbook using Aspose.Cells C# | Aspose.Cells add signature line picture shape and set hyperlink address programmatically | C# create Excel signature line that opens a professional profile when clicked | set screen tip for signature line hyperlink in Aspose.Cells .NET | adjust size of signature line shape and attach URL with Aspose.Cells
// Tags: Aspose.Cells add signature line hyperlink | C# signature line picture shape Excel | set hyperlink address on Excel shape Aspose | custom screen tip for signature line Aspose.Cells | adjust signature line shape dimensions C#

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineWithHyperlink
{
    // The example creates a new workbook, adds a SignatureLine object as a picture shape on the first worksheet, retrieves the read‑only Hyperlink object from the shape, sets its Address to a LinkedIn URL and its ScreenTip to custom display text, optionally resizes the shape, and saves the result as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "SignatureLineWithHyperlink.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // ------------------------------------------------------------
                // 1. Create a SignatureLine object and set its basic properties
                // ------------------------------------------------------------
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Senior Software Engineer",
                    Email = "john.doe@example.com",
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here",
                    IsLine = true // display as a line (instead of a picture)
                };

                // ------------------------------------------------------------
                // 2. Add the signature line to the worksheet as a picture shape
                // ------------------------------------------------------------
                // Parameters: upper left row, upper left column, the SignatureLine object
                Picture picture = worksheet.Shapes.AddSignatureLine(2, 1, signatureLine);

                // ------------------------------------------------------------
                // 3. Attach a hyperlink to the picture (signature line)
                // ------------------------------------------------------------
                const string displayText = "John Doe – LinkedIn Profile";
                const string profileUrl = "https://www.linkedin.com/in/johndoe";

                // The Hyperlink property is read‑only; obtain the object and set its fields
                Hyperlink hyperlink = picture.Hyperlink;
                hyperlink.Address = profileUrl;      // URL to open
                hyperlink.ScreenTip = displayText;   // Tooltip shown on hover

                // ------------------------------------------------------------
                // 4. (Optional) Adjust picture size and position for better appearance
                // ------------------------------------------------------------
                picture.Width = 200;   // pixels
                picture.Height = 50;   // pixels
                picture.Top = 30;      // pixels from the top of the worksheet
                picture.Left = 30;     // pixels from the left of the worksheet

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                Console.WriteLine("Signature line with hyperlink has been added.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
