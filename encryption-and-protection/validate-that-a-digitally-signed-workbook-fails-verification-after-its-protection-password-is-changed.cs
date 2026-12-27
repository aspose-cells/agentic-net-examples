using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsDigitalSignatureDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the certificate and the workbook files.
            // Adjust these paths to point to existing files on your machine.
            string certificatePath = "cert.pfx";          // X509 certificate file (PKCS#12)
            string certificatePassword = "certpwd";       // Password for the certificate
            string signedWorkbookPath = "SignedWorkbook.xlsm";
            string changedPasswordWorkbookPath = "ChangedPasswordWorkbook.xlsm";

            // Verify that the certificate file exists.
            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Certificate file not found: {certificatePath}");
                return;
            }

            // -----------------------------------------------------------------
            // 1. Create a new workbook and add a simple sheet.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DemoSheet";
            sheet.Cells["A1"].PutValue("This workbook will be digitally signed.");

            // -----------------------------------------------------------------
            // 2. Load the X509 certificate and create a DigitalSignature object.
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

            DigitalSignature digitalSignature = new DigitalSignature(cert, "Aspose.Cells Demo Signature", DateTime.Now);

            // -----------------------------------------------------------------
            // 3. Sign the VBA project of the workbook.
            //    (A workbook without a VBA project can still be signed; Aspose creates an empty project.)
            // -----------------------------------------------------------------
            try
            {
                workbook.VbaProject.Sign(digitalSignature);
                Console.WriteLine("Workbook VBA project signed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during signing: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 4. Verify that the signature is present and valid.
            // -----------------------------------------------------------------
            Console.WriteLine($"IsSigned (initial): {workbook.VbaProject.IsSigned}");
            Console.WriteLine($"IsValidSigned (initial): {workbook.VbaProject.IsValidSigned}");

            // Save the signed workbook for inspection.
            try
            {
                workbook.Save(signedWorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to: {signedWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save signed workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 5. Change the protection password of the VBA project.
            //    Changing the protection status should invalidate the existing signature.
            // -----------------------------------------------------------------
            try
            {
                // Protect the VBA project with a new password.
                // The first argument (islockedForViewing) is set to false to keep the project viewable.
                workbook.VbaProject.Protect(false, "NewPassword123");
                Console.WriteLine("VBA project protection password changed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while changing protection password: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 6. Re‑evaluate the signature validity after the password change.
            // -----------------------------------------------------------------
            Console.WriteLine($"IsSigned (after password change): {workbook.VbaProject.IsSigned}");
            Console.WriteLine($"IsValidSigned (after password change): {workbook.VbaProject.IsValidSigned}");

            // Save the workbook after password modification.
            try
            {
                workbook.Save(changedPasswordWorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Workbook after password change saved to: {changedPasswordWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook after password change: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 7. Load the workbook again to double‑check the signature status.
            // -----------------------------------------------------------------
            try
            {
                Workbook reloaded = new Workbook(changedPasswordWorkbookPath);
                Console.WriteLine($"Reloaded workbook - IsSigned: {reloaded.VbaProject.IsSigned}");
                Console.WriteLine($"Reloaded workbook - IsValidSigned: {reloaded.VbaProject.IsValidSigned}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error reloading workbook: {ex.Message}");
            }

            Console.WriteLine("Demo completed.");
        }
    }
}