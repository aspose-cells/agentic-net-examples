// Title: Insert a signature line with a LinkedIn hyperlink and custom screen tip into an Excel .xlsx file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add a signature line with a hyperlink to a LinkedIn profile | how to set a screen tip for a signature line hyperlink in an Excel workbook using Aspose.Cells | C# create signature line shape and assign hyperlink address in .xlsx with Aspose.Cells | add clickable signature line that opens professional profile in Excel via Aspose.Cells | Aspose.Cells example for embedding a URL in a signature line picture shape
// Tags: add signature line hyperlink Aspose.Cells | signature line picture shape hyperlink .xlsx | set screen tip for Excel signature line Aspose.Cells | embed LinkedIn URL in Excel signature line C# | Aspose.Cells create signature line with hyperlink

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace SignatureLineHyperlinkDemo
{
    // Demonstrates how to create a new workbook, add a signature line shape to the first worksheet, attach a LinkedIn URL as a hyperlink with a custom screen tip, and save the result as an .xlsx file using Aspose.Cells for .NET.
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

                // Configure the signature line
                SignatureLine sigLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Senior Software Engineer",
                    Email = "john.doe@example.com",
                    Id = Guid.NewGuid(),
                    ProviderId = Guid.NewGuid(),
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here."
                };

                // Add the signature line shape (row 2, column 1 – zero‑based)
                Picture signaturePicture = worksheet.Shapes.AddSignatureLine(2, 1, sigLine);

                // Obtain the shape's hyperlink object and set its properties
                Hyperlink hyperlink = signaturePicture.Hyperlink;
                hyperlink.Address = "https://www.linkedin.com/in/johndoe";
                hyperlink.ScreenTip = "Open John Doe's professional profile";

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Signature line with hyperlink has been added.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the signature line:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
