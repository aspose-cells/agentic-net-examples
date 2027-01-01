// Title: Add a digital signature line to the last worksheet of an Excel file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add signature line to the final sheet in a workbook | how to insert a signature line in the last worksheet using Aspose.Cells .NET | C# locate last worksheet by count and attach SignatureLine with Aspose.Cells | add picture placeholder with signature line to cell B2 in the last sheet Aspose.Cells | save Excel workbook with signature line using Aspose.Cells SaveFormat.Xlsx
// Tags: Aspose.Cells insert digital signature line | signature line picture placeholder Excel .NET | retrieve final sheet index Aspose.Cells | C# embed signature line in Excel file | save workbook with signature line Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddSignatureLineToLastWorksheet
{
    // The example loads an existing workbook or creates a new one, determines the last worksheet by using Worksheets.Count‑1, creates a SignatureLine object with signer details, adds a placeholder picture at cell B2, assigns the signature line to that picture, optionally sets its size, and saves the workbook as an Xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If no arguments are supplied, a new workbook will be created and saved as "Result.xlsx".
            string inputPath = null;
            string outputPath = "Result.xlsx";

            if (args.Length >= 1)
            {
                inputPath = args[0];
                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }
                else
                {
                    // Derive output name from input if only input is supplied.
                    outputPath = System.IO.Path.GetFileNameWithoutExtension(inputPath) + "_Signed.xlsx";
                }
            }

            Workbook workbook = null;

            try
            {
                if (!string.IsNullOrEmpty(inputPath))
                {
                    // Load existing workbook.
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a new workbook with a single default worksheet.
                    Console.WriteLine("Creating a new workbook...");
                    workbook = new Workbook();
                    // Add a second worksheet to demonstrate that we are targeting the *last* one.
                    workbook.Worksheets.Add("SecondSheet");
                }

                // Locate the last worksheet using the worksheet count.
                int lastIndex = workbook.Worksheets.Count - 1;
                Worksheet lastWorksheet = workbook.Worksheets[lastIndex];
                Console.WriteLine($"Targeting worksheet \"{lastWorksheet.Name}\" (index {lastIndex}).");

                // Create and configure a SignatureLine object.
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = "John Doe",
                    Title = "Senior Analyst",
                    Email = "john.doe@example.com",
                    IsLine = true,
                    AllowComments = true,
                    ShowSignedDate = true,
                    Instructions = "Please sign here.",
                    // Use default Id and ProviderId (Aspose will handle defaults).
                };

                // Add a placeholder picture to host the signature line.
                // Row and column indices are zero‑based. Here we place it at cell B2 (row 1, column 1).
                int pictureIndex = lastWorksheet.Pictures.Add(1, 1, (string)null);
                Picture picture = lastWorksheet.Pictures[pictureIndex];

                // Assign the signature line to the picture.
                picture.SignatureLine = signatureLine;

                // Optionally adjust picture size (width/height in pixels) for better visibility.
                picture.Width = 200;
                picture.Height = 50;

                // Save the workbook.
                Console.WriteLine($"Saving workbook with signature line to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Operation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
