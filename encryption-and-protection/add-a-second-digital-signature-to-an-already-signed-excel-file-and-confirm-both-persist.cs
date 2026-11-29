// Title: How to add a second digital signature to an existing signed Excel workbook using Aspose.Cells for .NET
// Common Searches: C# add another digital signature to a signed .xlsx with Aspose.Cells | append multiple signatures to an Excel file using Aspose.Cells .NET API | verify that both digital signatures remain after saving workbook in C# | how to retrieve DigitalSignatureCollection from an existing workbook Aspose.Cells | sign Excel workbook with PFX certificate and then add a second signature
// Tags: Aspose.Cells DigitalSignatureCollection manipulation | C# add second signature to signed .xlsx | save workbook with updated digital signatures Aspose.Cells | load and verify multiple Excel signatures .NET | use X509Certificate2 for Excel digital signing Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

// The example loads an already signed Excel workbook, accesses its DigitalSignatureCollection, creates a new DigitalSignature from a PFX certificate, adds the signature to the collection, saves the workbook, reloads it, and confirms that both the original and the newly added signatures are present.
class Program
{
    static void Main()
    {
        // Paths to the files. Adjust these paths to point to your actual files.
        string signedWorkbookPath = "SignedWorkbook.xlsx";               // Existing signed workbook
        string certificatePath = "certificate.pfx";                     // Certificate file (PFX)
        string certificatePassword = "password";                        // Password for the PFX file
        string outputWorkbookPath = "SignedWorkbookWithSecondSignature.xlsx";

        // Verify that the source files exist
        if (!File.Exists(signedWorkbookPath))
        {
            Console.WriteLine($"Error: Signed workbook not found at '{signedWorkbookPath}'.");
            return;
        }

        if (!File.Exists(certificatePath))
        {
            Console.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
            return;
        }

        try
        {
            // Load the already signed workbook
            Workbook workbook = new Workbook(signedWorkbookPath);
            Console.WriteLine($"Loaded workbook '{signedWorkbookPath}'.");
            Console.WriteLine($"Is workbook digitally signed? {workbook.IsDigitallySigned}");

            // Retrieve the existing digital signature collection
            DigitalSignatureCollection signatureCollection = workbook.GetDigitalSignature();

            // If there is no existing collection, create a new one
            if (signatureCollection == null)
            {
                Console.WriteLine("No existing digital signatures found. Creating a new collection.");
                signatureCollection = new DigitalSignatureCollection();
            }

            // Count existing signatures before adding the new one
            int existingCount = 0;
            foreach (var sig in signatureCollection)
                existingCount++;

            Console.WriteLine($"Existing digital signatures count: {existingCount}");

            // Load the certificate to create a new digital signature
            X509Certificate2 certificate = new X509Certificate2(certificatePath, certificatePassword);
            DigitalSignature newSignature = new DigitalSignature(
                certificate,
                "Second digital signature added by Aspose.Cells",
                DateTime.Now);

            // Add the new signature to the collection
            signatureCollection.Add(newSignature);
            Console.WriteLine("Added second digital signature to the collection.");

            // Save the workbook with the updated signature collection
            workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with second signature as '{outputWorkbookPath}'.");

            // Reload the saved workbook to verify both signatures persist
            Workbook reloadedWorkbook = new Workbook(outputWorkbookPath);
            DigitalSignatureCollection reloadedCollection = reloadedWorkbook.GetDigitalSignature();

            int finalCount = 0;
            if (reloadedCollection != null)
            {
                foreach (var sig in reloadedCollection)
                    finalCount++;
            }

            Console.WriteLine($"After reload, digital signatures count: {finalCount}");
            Console.WriteLine($"Is reloaded workbook digitally signed? {reloadedWorkbook.IsDigitallySigned}");

            if (finalCount >= 2)
                Console.WriteLine("Success: Both digital signatures are present.");
            else
                Console.WriteLine("Warning: Expected at least 2 signatures, but found fewer.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
