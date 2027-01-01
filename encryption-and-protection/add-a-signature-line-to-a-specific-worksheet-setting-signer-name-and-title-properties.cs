// Title: Insert a custom signature line with signer name and title into an Excel worksheet using Aspose.Cells for .NET
// Common Searches: how to insert a signature line with specific signer details in an Excel file using Aspose.Cells C# | Aspose.Cells add signature line to worksheet and set signer title programmatically | C# code to create a digital signature line with custom name and title in XLSX using Aspose.Cells | using Shapes.AddSignatureLine to place a signature placeholder in a .NET workbook | adjust size of signature line picture after adding with Aspose.Cells
// Tags: Aspose.Cells insert digital signature placeholder | configure signer information Aspose.Cells | resize signature placeholder image Aspose.Cells | Excel worksheet signature line API .NET | customize signature line properties Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an existing workbook or creates a new one, accesses the first worksheet, creates a SignatureLine object with signer "John Doe" and title "Chief Engineer", adds it to the sheet via Shapes.AddSignatureLine, optionally resizes the resulting picture, and saves the workbook as SignatureLineResult.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Path to an optional source workbook. If it does not exist, a new workbook will be created.
            string sourcePath = "input.xlsx";
            Workbook workbook;

            if (File.Exists(sourcePath))
            {
                workbook = new Workbook(sourcePath);
                Console.WriteLine($"Loaded workbook from '{sourcePath}'.");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because the source file was not found.");
            }

            // Access the first worksheet (or create a new one if needed)
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "SignatureSheet";

            // Create a SignatureLine object and set signer name and title
            SignatureLine signatureLine = new SignatureLine
            {
                Signer = "John Doe",
                Title = "Chief Engineer"
            };

            // Add the signature line to the worksheet.
            // AddSignatureLine returns a Picture object representing the signature line.
            Picture picture = worksheet.Shapes.AddSignatureLine(2, 1, signatureLine);

            // Optionally adjust the size of the signature line picture.
            picture.Width = 200;   // pixels
            picture.Height = 60;   // pixels

            // Save the workbook with the added signature line.
            string outputPath = "SignatureLineResult.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Signature line added and workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
