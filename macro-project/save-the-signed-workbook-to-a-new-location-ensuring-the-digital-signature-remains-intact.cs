// Title: Save an Excel workbook with an existing digital signature to a new location without losing the signature using Aspose.Cells for .NET (C#)
// Common Searches: how to keep a digital signature when copying an Excel file with Aspose.Cells C# | Aspose.Cells save signed workbook to another path preserving signature | C# code to verify IsDigitallySigned after saving workbook with Aspose.Cells | copy Excel workbook that contains a digital signature using Aspose.Cells .NET | preserve digital signature while saving workbook to new file Aspose.Cells
// Tags: Aspose.Cells retain signature on save | C# save signed Excel workbook | DigitalSignatureCollection enumeration Aspose.Cells | IsDigitallySigned property usage | duplicate signed Excel file Aspose.Cells | save workbook to new location preserving signature

using System;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace DigitalSignaturePreserveDemo
{
    // The example loads an Excel workbook that already has a digital signature, optionally enumerates the signature details via DigitalSignatureCollection, saves the workbook to a different file path while automatically retaining the signature, and then reloads the copied file to confirm that the IsDigitallySigned flag remains true.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your system.
            const string sourcePath = "SignedInput.xlsx";
            const string destinationPath = "SignedCopy.xlsx";

            try
            {
                // Load the existing workbook that already contains a digital signature.
                using (Workbook signedWorkbook = new Workbook(sourcePath))
                {
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                    Console.WriteLine($"Is the workbook digitally signed? {signedWorkbook.IsDigitallySigned}");

                    // Optional: retrieve the existing signature collection for inspection.
                    DigitalSignatureCollection existingSignatures = signedWorkbook.GetDigitalSignature();
                    if (existingSignatures != null)
                    {
                        int count = 0;
                        foreach (DigitalSignature sig in existingSignatures)
                        {
                            count++;
                            Console.WriteLine($"Signature {count}:");
                            Console.WriteLine($"  Comments : {sig.Comments}");
                            Console.WriteLine($"  Sign Time: {sig.SignTime}");
                            Console.WriteLine($"  Is Valid : {sig.IsValid}");
                        }
                    }
                    else
                    {
                        Console.WriteLine("No digital signature collection found in the workbook.");
                    }

                    // Save the workbook to a new location. The digital signature is preserved automatically.
                    signedWorkbook.Save(destinationPath);
                    Console.WriteLine($"Workbook saved to \"{destinationPath}\" preserving the digital signature.");
                }

                // Verify that the saved copy still reports as digitally signed.
                using (Workbook copiedWorkbook = new Workbook(destinationPath))
                {
                    Console.WriteLine($"Loaded copied workbook from \"{destinationPath}\".");
                    Console.WriteLine($"Is the copied workbook digitally signed? {copiedWorkbook.IsDigitallySigned}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
