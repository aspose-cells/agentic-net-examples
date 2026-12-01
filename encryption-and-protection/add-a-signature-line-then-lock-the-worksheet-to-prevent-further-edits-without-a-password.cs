// Title: Insert a digital signature line and password‑protect an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add signature line to Excel worksheet at a specific cell | How to protect an Aspose.Cells worksheet with a password in .NET | Aspose.Cells example for inserting a signature line and then locking the sheet | Set worksheet protection to all types with a password using Aspose.Cells C# | Save a signed and protected workbook as .xlsx with Aspose.Cells
// Tags: add signature line Aspose.Cells C# | protect worksheet with password Aspose.Cells | worksheet.Protect ProtectionType.All usage | signature line shape placement C# | save workbook as Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, fills it with sample data, inserts a SignatureLine shape at cell C5, configures its appearance, protects the entire worksheet with a password using ProtectionType.All, and saves the result as SignedAndProtected.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data
            worksheet.Cells["A1"].PutValue("Item");
            worksheet.Cells["B1"].PutValue("Price");
            worksheet.Cells["A2"].PutValue("Apple");
            worksheet.Cells["B2"].PutValue(2.5);
            worksheet.Cells["A3"].PutValue("Orange");
            worksheet.Cells["B3"].PutValue(1.8);
            worksheet.Cells["A4"].PutValue("Total:");
            worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

            // Evaluate formulas
            workbook.CalculateFormula();

            // -----------------------------------------------------------------
            // 1. Add a signature line
            // -----------------------------------------------------------------
            SignatureLine signatureLine = new SignatureLine
            {
                Signer = "John Doe",
                Title = "Finance Manager",
                Email = "john.doe@example.com",
                IsLine = true,               // display as a line
                AllowComments = true,        // allow comments after signing
                ShowSignedDate = true,       // show the date when signed
                Instructions = "Please sign here"
            };

            // Add the signature line to the worksheet at cell C5 (row index 4, column index 2)
            Picture signaturePicture = worksheet.Shapes.AddSignatureLine(4, 2, signatureLine);
            signaturePicture.Width = 150;   // width in points
            signaturePicture.Height = 50;   // height in points

            // -----------------------------------------------------------------
            // 2. Protect (lock) the worksheet with a password
            // -----------------------------------------------------------------
            string password = "Secret123";
            try
            {
                // Protect the entire worksheet (all protection types) with the password.
                // The third parameter is the old password; null is used when there is no previous password.
                worksheet.Protect(ProtectionType.All, password, null);
            }
            catch (Exception protectEx)
            {
                Console.WriteLine("Failed to protect worksheet: " + protectEx.Message);
                throw;
            }

            // -----------------------------------------------------------------
            // Save the workbook
            // -----------------------------------------------------------------
            string outputPath = "SignedAndProtected.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            Console.WriteLine($"Worksheet is protected with password: '{password}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
