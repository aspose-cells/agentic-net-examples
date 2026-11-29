// Title: Add a signature line to the last worksheet of an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add signature line to the final worksheet in an existing workbook | determine last worksheet index and insert signature line using Shapes.AddSignatureLine | programmatically create a signature line with signer details in Excel using Aspose.Cells | C# load workbook, find last sheet, add digital signature placeholder with Aspose.Cells | how to use SignatureLine object with Aspose.Cells to place signature in cell A1
// Tags: add signature line to last worksheet Aspose.Cells | Shapes.AddSignatureLine Excel C# | SignatureLine object configuration Aspose.Cells | determine last worksheet index workbook.Worksheets.Count | save workbook with signature line Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddSignatureLineToLastWorksheet
{
    // The example loads an existing Excel file (or creates a new one), calculates the index of the last worksheet using Worksheets.Count, configures a SignatureLine object with signer information, inserts the signature line into cell A1 of the last sheet via Shapes.AddSignatureLine (returning a Picture), and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if it exists; otherwise create a new one with sample data
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a new workbook with sample worksheets.");
                    workbook = new Workbook();

                    // Add a few worksheets to demonstrate the "last worksheet" logic
                    workbook.Worksheets[0].Name = "Sheet1";
                    workbook.Worksheets.Add("Sheet2");
                    workbook.Worksheets.Add("Sheet3");

                    // Populate some cells in each sheet (optional)
                    for (int i = 0; i < workbook.Worksheets.Count; i++)
                    {
                        Worksheet ws = workbook.Worksheets[i];
                        ws.Cells["A1"].PutValue($"Data in {ws.Name}");
                    }
                }

                // Determine the last worksheet using the worksheet count
                int lastIndex = workbook.Worksheets.Count - 1;
                Worksheet lastWorksheet = workbook.Worksheets[lastIndex];
                Console.WriteLine($"Targeting last worksheet: \"{lastWorksheet.Name}\" (index {lastIndex})");

                // Create and configure a SignatureLine object
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Manager",
                    Email = "john.doe@example.com",
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here."
                };

                // Add the signature line to the worksheet.
                // The AddSignatureLine method returns a Picture object that represents the signature line.
                Picture signaturePicture = lastWorksheet.Shapes.AddSignatureLine(1, 1, signatureLine);
                Console.WriteLine($"Signature line added as picture with name \"{signaturePicture.Name}\".");

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any errors without suppressing them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
