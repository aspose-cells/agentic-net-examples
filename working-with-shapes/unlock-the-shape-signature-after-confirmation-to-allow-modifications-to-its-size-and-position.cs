using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UnlockSignatureShapeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (must exist in the same folder as the executable)
            const string inputPath = "input.xlsx";
            // Path where the modified workbook will be saved
            const string outputPath = "output.xlsx";

            // Verify that the input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                // Work with the first worksheet (adjust index if needed)
                Worksheet sheet = workbook.Worksheets[0];

                // Find the shape that represents the signature.
                // The demo assumes the shape is named "Signature". Adjust the name as required.
                Shape signatureShape = null;
                foreach (Shape shape in sheet.Shapes)
                {
                    if (string.Equals(shape.Name, "Signature", StringComparison.OrdinalIgnoreCase))
                    {
                        signatureShape = shape;
                        break;
                    }
                }

                if (signatureShape == null)
                {
                    Console.WriteLine("No shape named \"Signature\" was found on the first worksheet.");
                    return;
                }

                // Display current lock status and geometry
                Console.WriteLine("Signature shape found:");
                Console.WriteLine($"  Locked   : {signatureShape.IsLocked}");
                Console.WriteLine($"  Position : Left={signatureShape.Left} pt, Top={signatureShape.Top} pt");
                Console.WriteLine($"  Size     : Width={signatureShape.Width} pt, Height={signatureShape.Height} pt");

                // Ask the user for confirmation before unlocking
                Console.Write("Do you want to unlock this shape to allow size/position changes? (y/n): ");
                string answer = Console.ReadLine()?.Trim().ToLowerInvariant();

                if (answer != "y" && answer != "yes")
                {
                    Console.WriteLine("Operation cancelled by the user.");
                    return;
                }

                // Unlock the shape
                signatureShape.IsLocked = false;
                Console.WriteLine("Shape unlocked.");

                // Modify size and position (example values – adjust as needed)
                // Move the shape 20 points to the right and 10 points down
                signatureShape.Left += 20;
                signatureShape.Top += 10;

                // Increase width by 30 points and height by 15 points
                signatureShape.Width += 30;
                signatureShape.Height += 15;

                Console.WriteLine("Shape geometry updated:");
                Console.WriteLine($"  New Position : Left={signatureShape.Left} pt, Top={signatureShape.Top} pt");
                Console.WriteLine($"  New Size     : Width={signatureShape.Width} pt, Height={signatureShape.Height} pt");

                // If the worksheet is protected, we need to ensure that the protection
                // still allows object modifications. The demo re-applies protection
                // without the Objects flag so that other users can still edit cells.
                if (sheet.IsProtected)
                {
                    // Preserve the existing password (if any) – Aspose.Cells does not expose it,
                    // so we simply unprotect and protect again without a password.
                    sheet.Unprotect();
                    // Protect the worksheet but allow objects to be edited.
                    sheet.Protect(ProtectionType.Contents);
                    Console.WriteLine("Worksheet re‑protected (Objects protection removed).");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}