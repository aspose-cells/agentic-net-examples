// Title: Remove all signature lines and add a new custom signature line in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells remove all signature lines from an existing .xlsx workbook | Add a new signature line with signer name and email using Aspose.Cells Shapes.AddSignatureLine | Delete signature line pictures and create a custom signature line in Excel with Aspose.Cells .NET | Replace existing signature lines with updated signer details in an Excel file using Aspose.Cells | Programmatically clear signature lines and insert a new one in Excel using Aspose.Cells for C#
// Tags: Aspose.Cells delete signature line pictures | Aspose.Cells add custom signature line | C# update Excel signature line details | Shapes.AddSignatureLine usage Aspose.Cells | clear existing signature lines .xlsx

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an input.xlsx workbook (or creates a new workbook if the file is missing), iterates through each worksheet to remove any picture that contains a SignatureLine, creates a new SignatureLine with custom signer information (name, title, email), adds it to the first worksheet via Shapes.AddSignatureLine, and saves the result as output.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Load the workbook (create a new one if the input file does not exist)
            Workbook workbook;
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine($"Input file \"{inputPath}\" not found. Created a new workbook.");
            }

            // ------------------------------------------------------------
            // 1. Remove all existing signature lines from every worksheet
            // ------------------------------------------------------------
            foreach (Worksheet ws in workbook.Worksheets)
            {
                // Iterate backwards because we will be removing items
                for (int i = ws.Pictures.Count - 1; i >= 0; i--)
                {
                    Picture pic = ws.Pictures[i];
                    if (pic.SignatureLine != null)
                    {
                        ws.Pictures.RemoveAt(i);
                        Console.WriteLine($"Removed a signature line from worksheet \"{ws.Name}\" (picture index {i}).");
                    }
                }
            }

            // ------------------------------------------------------------
            // 2. Add a new signature line with updated signer details
            // ------------------------------------------------------------
            if (workbook.Worksheets.Count == 0)
            {
                workbook.Worksheets.Add();
            }

            // Choose the first worksheet (you can change this as needed)
            Worksheet targetSheet = workbook.Worksheets[0];

            // Create and configure the signature line
            SignatureLine newSignatureLine = new SignatureLine
            {
                Signer = "John Doe",
                Title = "Approved By",
                Email = "john.doe@example.com"
                // Additional optional properties can be set here
            };

            // Add the signature line to the worksheet using Shapes.AddSignatureLine
            Picture signaturePicture = targetSheet.Shapes.AddSignatureLine(2, 2, newSignatureLine);
            Console.WriteLine($"Added new signature line to worksheet \"{targetSheet.Name}\" (picture name \"{signaturePicture.Name}\").");

            // ------------------------------------------------------------
            // 3. Save the modified workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
