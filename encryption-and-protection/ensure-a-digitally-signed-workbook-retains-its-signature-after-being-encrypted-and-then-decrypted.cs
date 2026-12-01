// Title: How to keep an Aspose.Cells workbook digitally signed after password encryption and decryption in C#
// Common Searches: C# Aspose.Cells preserve digital signature when saving workbook with password protection | Load encrypted Excel file with Aspose.Cells and verify signature remains | Remove password from an Aspose.Cells workbook without losing its digital signature | Check IsDigitallySigned after decrypting a password‑protected XLSX using Aspose.Cells | Apply a digital signature to a workbook then encrypt it with Aspose.Cells .NET
// Tags: Aspose.Cells password‑protected workbook signature handling | C# digital signature retention after workbook encryption | LoadOptions encrypted XLSX signature verification | SetDigitalSignature on encrypted Excel file | IsDigitallySigned property after decryption

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Saving;

// The example creates an Excel workbook, attaches a digital signature from a PFX certificate, saves the file with password protection, reloads it using LoadOptions, removes the password, and confirms that the digital signature remains present and valid throughout the encryption‑decryption cycle.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to a PFX certificate file that contains a private key.
        // 1 - Password for the PFX file.
        // 2 - (Optional) Folder where the demo files will be written.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <certificate.pfx> <certPassword> [outputFolder]");
            return;
        }

        string certPath = args[0];
        string certPassword = args[1];
        string outputFolder = args.Length >= 3 ? args[2] : Directory.GetCurrentDirectory();

        if (!File.Exists(certPath))
        {
            Console.WriteLine($"Certificate file not found: {certPath}");
            return;
        }

        // Ensure output folder exists
        Directory.CreateDirectory(outputFolder);

        // Prepare file names
        string unsignedPath = Path.Combine(outputFolder, "UnsignedWorkbook.xlsx");
        string encryptedPath = Path.Combine(outputFolder, "EncryptedSignedWorkbook.xlsx");
        string decryptedPath = Path.Combine(outputFolder, "DecryptedSignedWorkbook.xlsx");

        try
        {
            // -------------------------------------------------
            // 1. Create a workbook and add some sample data.
            // -------------------------------------------------
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";
                sheet.Cells["A1"].PutValue("Aspose.Cells Digital Signature Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);

                // -------------------------------------------------
                // 2. Load the certificate and create a digital signature.
                // -------------------------------------------------
                X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);
                DigitalSignature signature = new DigitalSignature(certificate,
                                                                 "Signed by Aspose.Cells demo",
                                                                 DateTime.UtcNow);

                DigitalSignatureCollection signatures = new DigitalSignatureCollection();
                signatures.Add(signature);

                // -------------------------------------------------
                // 3. Attach the signature to the workbook.
                // -------------------------------------------------
                workbook.SetDigitalSignature(signatures);

                // Verify that the signature is present before any encryption.
                Console.WriteLine($"Before encryption - IsDigitallySigned: {workbook.IsDigitallySigned}");

                // -------------------------------------------------
                // 4. Save the workbook with encryption (password protection).
                // -------------------------------------------------
                workbook.Settings.Password = "EncryptPwd123!"; // encryption password
                workbook.Save(encryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved encrypted to: {encryptedPath}");
            }

            // -------------------------------------------------
            // 5. Load the encrypted workbook using the same password.
            // -------------------------------------------------
            if (!File.Exists(encryptedPath))
            {
                Console.WriteLine($"Encrypted file not found: {encryptedPath}");
                return;
            }

            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = "EncryptPwd123!"
            };

            using (Workbook encryptedWorkbook = new Workbook(encryptedPath, loadOptions))
            {
                // Verify that the digital signature survived the encryption round‑trip.
                Console.WriteLine($"After decryption - IsDigitallySigned: {encryptedWorkbook.IsDigitallySigned}");

                // -------------------------------------------------
                // 6. Save the workbook again without encryption (plain file).
                // -------------------------------------------------
                encryptedWorkbook.Settings.Password = null; // remove password
                encryptedWorkbook.Save(decryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Decrypted workbook saved to: {decryptedPath}");
            }

            // -------------------------------------------------
            // 7. Load the plain (decrypted) workbook and confirm the signature still exists.
            // -------------------------------------------------
            if (!File.Exists(decryptedPath))
            {
                Console.WriteLine($"Decrypted file not found: {decryptedPath}");
                return;
            }

            using (Workbook finalWorkbook = new Workbook(decryptedPath))
            {
                Console.WriteLine($"Final check - IsDigitallySigned: {finalWorkbook.IsDigitallySigned}");

                // Enumerate signatures and display their comments and timestamps.
                DigitalSignatureCollection finalSignatures = finalWorkbook.GetDigitalSignature();
                if (finalSignatures != null)
                {
                    int count = 0;
                    foreach (DigitalSignature ds in finalSignatures)
                    {
                        count++;
                        Console.WriteLine($"Signature {count}:");
                        Console.WriteLine($"  Comments : {ds.Comments}");
                        Console.WriteLine($"  SignTime : {ds.SignTime:u}");
                        Console.WriteLine($"  IsValid  : {ds.IsValid}");
                    }

                    if (count == 0)
                    {
                        Console.WriteLine("No digital signatures found in the final workbook.");
                    }
                }
                else
                {
                    Console.WriteLine("No digital signatures found in the final workbook.");
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the process:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
