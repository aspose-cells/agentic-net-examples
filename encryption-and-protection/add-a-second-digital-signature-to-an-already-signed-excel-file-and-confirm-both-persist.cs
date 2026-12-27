using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

class Program
{
    static void Main()
    {
        // Paths to the files – adjust these paths as needed.
        const string originalSignedPath = "SignedWorkbook.xlsx";               // Existing workbook that already has one digital signature
        const string certificatePath = "cert.pfx";                           // Certificate used to create the second signature
        const string certificatePassword = "password";                       // Password for the .pfx file
        const string outputPath = "SignedWorkbook_WithSecondSignature.xlsx";

        // Verify that the required files exist before proceeding.
        if (!File.Exists(originalSignedPath))
        {
            Console.WriteLine($"Error: The signed workbook \"{originalSignedPath}\" was not found.");
            return;
        }
        if (!File.Exists(certificatePath))
        {
            Console.WriteLine($"Error: The certificate file \"{certificatePath}\" was not found.");
            return;
        }

        try
        {
            // -----------------------------------------------------------------
            // 1. Load the already signed workbook.
            // -----------------------------------------------------------------
            using (Workbook workbook = new Workbook(originalSignedPath))
            {
                Console.WriteLine($"Loaded workbook \"{originalSignedPath}\".");
                Console.WriteLine($"Is digitally signed? {workbook.IsDigitallySigned}");

                // -----------------------------------------------------------------
                // 2. Retrieve the existing digital signature collection.
                // -----------------------------------------------------------------
                DigitalSignatureCollection signatureCollection = workbook.GetDigitalSignature();

                if (signatureCollection == null)
                {
                    Console.WriteLine("No digital signatures were found in the workbook. Exiting.");
                    return;
                }

                // Count existing signatures (DigitalSignatureCollection does not expose Count directly)
                int existingCount = 0;
                foreach (DigitalSignature _ in signatureCollection) existingCount++;
                Console.WriteLine($"Existing digital signatures count: {existingCount}");

                // Display details of existing signatures.
                int idx = 1;
                foreach (DigitalSignature ds in signatureCollection)
                {
                    Console.WriteLine($"Signature {idx}:");
                    Console.WriteLine($"  Comments : {ds.Comments}");
                    Console.WriteLine($"  SignTime : {ds.SignTime}");
                    Console.WriteLine($"  IsValid  : {ds.IsValid}");
                    idx++;
                }

                // -----------------------------------------------------------------
                // 3. Create a new digital signature using the provided certificate.
                // -----------------------------------------------------------------
                X509Certificate2 cert;
                try
                {
                    cert = new X509Certificate2(certificatePath, certificatePassword);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load certificate: {ex.Message}");
                    return;
                }

                DigitalSignature newSignature = new DigitalSignature(
                    cert,
                    "Second digital signature added by Aspose.Cells",
                    DateTime.Now);

                // -----------------------------------------------------------------
                // 4. Add the new signature to the collection.
                // -----------------------------------------------------------------
                signatureCollection.Add(newSignature);
                Console.WriteLine("Added the second digital signature to the collection.");

                // -----------------------------------------------------------------
                // 5. Apply the updated collection back to the workbook.
                // -----------------------------------------------------------------
                workbook.SetDigitalSignature(signatureCollection);
                Console.WriteLine("Updated the workbook with the new signature collection.");

                // -----------------------------------------------------------------
                // 6. Save the workbook to a new file.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with both signatures to \"{outputPath}\".");
            }

            // -----------------------------------------------------------------
            // 7. Reload the saved workbook and verify that both signatures persist.
            // -----------------------------------------------------------------
            using (Workbook verificationWorkbook = new Workbook(outputPath))
            {
                Console.WriteLine($"Reloaded workbook \"{outputPath}\" for verification.");
                Console.WriteLine($"Is digitally signed? {verificationWorkbook.IsDigitallySigned}");

                DigitalSignatureCollection finalCollection = verificationWorkbook.GetDigitalSignature();

                if (finalCollection == null)
                {
                    Console.WriteLine("Verification failed: No digital signatures found after saving.");
                    return;
                }

                // Count final signatures
                int finalCount = 0;
                foreach (DigitalSignature _ in finalCollection) finalCount++;
                Console.WriteLine($"Final digital signatures count: {finalCount}");

                int sigIndex = 1;
                foreach (DigitalSignature ds in finalCollection)
                {
                    Console.WriteLine($"Signature {sigIndex}:");
                    Console.WriteLine($"  Comments : {ds.Comments}");
                    Console.WriteLine($"  SignTime : {ds.SignTime}");
                    Console.WriteLine($"  IsValid  : {ds.IsValid}");
                    sigIndex++;
                }

                if (finalCount >= 2)
                {
                    Console.WriteLine("Success: Both digital signatures are present.");
                }
                else
                {
                    Console.WriteLine("Warning: Expected at least two signatures, but fewer were found.");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}