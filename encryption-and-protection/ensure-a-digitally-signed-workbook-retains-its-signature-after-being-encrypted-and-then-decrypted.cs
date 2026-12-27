// Title: How to retain a digital signature on an Excel workbook after encrypting and decrypting it with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# encrypt XLSX without removing existing digital signature | verify digital signature after opening password protected workbook using Aspose.Cells | C# save signed workbook with password then reload and keep signature Aspose.Cells | preserve workbook digital signature during OOXML encryption Aspose.Cells .NET | load encrypted Excel file and check IsDigitallySigned property Aspose.Cells
// Tags: digital signature preservation during workbook encryption | Aspose.Cells password‑protected XLSX with signature | Workbook.Settings.Password OOXML encryption | LoadOptions.Password for opening encrypted Excel | IsDigitallySigned verification after decryption

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Saving;

// The example creates a workbook, applies a digital signature using a PFX certificate, encrypts the signed file by setting Workbook.Settings.Password, saves it, reloads the password‑protected workbook via LoadOptions.Password, decrypts by saving without a password, and finally confirms the signature survived the encrypt/decrypt cycle using IsDigitallySigned and GetDigitalSignature.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 1. Path to the PFX certificate file (must contain a private key)
        // 2. Password for the PFX file
        // 3. Directory where output files will be written
        if (args.Length < 3)
        {
            Console.WriteLine("Usage: Program.exe <certificate.pfx> <pfxPassword> <outputDirectory>");
            return;
        }

        string certPath = args[0];
        string certPassword = args[1];
        string outputDir = args[2];

        if (!File.Exists(certPath))
        {
            Console.WriteLine($"Certificate file not found: {certPath}");
            return;
        }

        if (!Directory.Exists(outputDir))
        {
            Console.WriteLine($"Output directory does not exist. Creating: {outputDir}");
            Directory.CreateDirectory(outputDir);
        }

        // File names used in the demo
        string signedFile = Path.Combine(outputDir, "SignedWorkbook.xlsx");
        string encryptedFile = Path.Combine(outputDir, "SignedEncryptedWorkbook.xlsx");
        string decryptedFile = Path.Combine(outputDir, "SignedDecryptedWorkbook.xlsx");

        try
        {
            // ------------------------------------------------------------
            // 1. Create a simple workbook and add some data
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("Aspose.Cells Digital Signature Demo");
            sheet.Cells["A2"].PutValue(DateTime.Now);

            // ------------------------------------------------------------
            // 2. Load the certificate and create a digital signature
            // ------------------------------------------------------------
            X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);
            DigitalSignature signature = new DigitalSignature(certificate, "Signed by Aspose.Cells demo", DateTime.UtcNow);
            DigitalSignatureCollection signatures = new DigitalSignatureCollection { signature };

            // ------------------------------------------------------------
            // 3. Attach the signature to the workbook
            // ------------------------------------------------------------
            workbook.SetDigitalSignature(signatures);

            // Verify that the signature is present before any encryption
            Console.WriteLine($"Before encryption - IsDigitallySigned: {workbook.IsDigitallySigned}");

            // ------------------------------------------------------------
            // 4. Save the signed workbook (plain, for reference)
            // ------------------------------------------------------------
            workbook.Save(signedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Signed workbook saved to: {signedFile}");

            // ------------------------------------------------------------
            // 5. Encrypt the signed workbook while saving
            // ------------------------------------------------------------
            // Set password on workbook settings for OOXML encryption
            workbook.Settings.Password = "EncryptPwd123!";
            workbook.Save(encryptedFile, SaveFormat.Xlsx);
            // Clear password from settings after saving
            workbook.Settings.Password = null;
            Console.WriteLine($"Encrypted (password‑protected) workbook saved to: {encryptedFile}");

            // ------------------------------------------------------------
            // 6. Load the encrypted workbook using the password
            // ------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = "EncryptPwd123!"
            };
            Workbook loadedEncrypted = new Workbook(encryptedFile, loadOptions);
            Console.WriteLine($"Loaded encrypted workbook - IsDigitallySigned: {loadedEncrypted.IsDigitallySigned}");

            // ------------------------------------------------------------
            // 7. Decrypt by saving without a password
            // ------------------------------------------------------------
            loadedEncrypted.Save(decryptedFile, SaveFormat.Xlsx);
            Console.WriteLine($"Decrypted workbook saved to: {decryptedFile}");

            // ------------------------------------------------------------
            // 8. Verify that the signature survived the encrypt/decrypt cycle
            // ------------------------------------------------------------
            Workbook finalWorkbook = new Workbook(decryptedFile);
            Console.WriteLine($"Final workbook - IsDigitallySigned: {finalWorkbook.IsDigitallySigned}");

            // Optionally enumerate signatures to show they are still accessible
            DigitalSignatureCollection finalSignatures = finalWorkbook.GetDigitalSignature();
            if (finalSignatures != null)
            {
                int count = 0;
                foreach (DigitalSignature ds in finalSignatures)
                {
                    count++;
                    Console.WriteLine($"Signature {count}: Comments=\"{ds.Comments}\", SignTime={ds.SignTime}, IsValid={ds.IsValid}");
                }
                Console.WriteLine($"Total signatures after decryption: {count}");
            }
            else
            {
                Console.WriteLine("No digital signatures found after decryption.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
