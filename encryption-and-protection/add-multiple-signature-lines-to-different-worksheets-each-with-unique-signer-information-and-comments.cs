// Title: Create and place multiple signature lines with individual signer details on separate worksheets in an Excel file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# add signature line to a specific cell on a worksheet | How to insert multiple signature lines with different signers in an Excel workbook using .NET | C# code for adding signature lines with comments enabled in Aspose.Cells | Place signature line shapes on different sheets in an XLSX file with Aspose.Cells | Set custom signer name, title, and email for each signature line in Aspose.Cells | Use Shapes.AddSignatureLine method to add signature lines in C#
// Tags: signature line shape insertion Aspose.Cells | custom signer details Excel signature line | multiple signature lines workbook | Shapes.AddSignatureLine usage | enable comments on signature line | signature line per worksheet XLSX

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new Workbook, ensures three worksheets exist, defines an array of signer information (sheet index, cell coordinates, signer name, title, email, comment permission, and instructions), and iterates over this array to build a SignatureLine object for each entry. Each signature line is added as a shape to the specified cell using Shapes.AddSignatureLine, then the workbook is saved as MultipleSignatureLines.xlsx. Error handling is included for both insertion and saving steps.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (contains at least one default worksheet)
            Workbook workbook = new Workbook();

            // Ensure we have three worksheets to demonstrate multiple signature lines
            while (workbook.Worksheets.Count < 3)
            {
                workbook.Worksheets.Add();
            }

            // Define data for each signature line (different worksheet, position, and signer info)
            var signatureInfos = new[]
            {
                new
                {
                    SheetIndex = 0,
                    Row = 1,          // zero‑based row index
                    Column = 1,       // zero‑based column index
                    Signer = "Alice Johnson",
                    Title = "Project Manager",
                    Email = "alice.johnson@example.com",
                    AllowComments = true,
                    Instructions = "Please sign to approve the project plan."
                },
                new
                {
                    SheetIndex = 1,
                    Row = 2,
                    Column = 2,
                    Signer = "Bob Smith",
                    Title = "Quality Analyst",
                    Email = "bob.smith@example.com",
                    AllowComments = false,
                    Instructions = "Confirm that testing is complete."
                },
                new
                {
                    SheetIndex = 2,
                    Row = 3,
                    Column = 3,
                    Signer = "Carol Lee",
                    Title = "Chief Executive Officer",
                    Email = "carol.lee@example.com",
                    AllowComments = true,
                    Instructions = "Executive approval required."
                }
            };

            // Iterate over each definition and add a signature line to the corresponding worksheet
            foreach (var info in signatureInfos)
            {
                Worksheet sheet = workbook.Worksheets[info.SheetIndex];

                // Create and configure a SignatureLine object
                SignatureLine signatureLine = new SignatureLine
                {
                    Signer = info.Signer,
                    Title = info.Title,
                    Email = info.Email,
                    AllowComments = info.AllowComments,
                    Instructions = info.Instructions,
                    ShowSignedDate = true,
                    IsLine = true,
                    Id = Guid.NewGuid(),
                    ProviderId = Guid.NewGuid()
                };

                try
                {
                    // Add the signature line shape to the worksheet.
                    // The method returns a Picture object representing the shape.
                    Picture picture = sheet.Shapes.AddSignatureLine(info.Row, info.Column, signatureLine);
                    Console.WriteLine($"Added signature line to sheet '{sheet.Name}' at row {info.Row}, column {info.Column}.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error adding signature line to sheet '{sheet.Name}': {ex.Message}");
                }
            }

            // Save the workbook to a file
            string outputPath = "MultipleSignatureLines.xlsx";
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}
