// Title: Digitally sign an Excel macro-enabled workbook's VBA project using a Windows certificate thumbprint with Aspose.Cells for .NET (C#)
// Common Searches: C# how to sign a VBA project in an .xlsm file using Aspose.Cells and a certificate thumbprint | retrieve X509 certificate from Windows store by thumbprint for Excel macro signing in .NET | Aspose.Cells example for adding a digital signature to a VBA project in C# | verify VBA macro signature after signing with Aspose.Cells in C# | programmatically sign and save a macro-enabled workbook using Aspose.Cells
// Tags: sign VBA project Aspose.Cells C# | retrieve X509 certificate by thumbprint .NET | digital signature macro-enabled workbook | verify VBA project signature Aspose.Cells | load and save .xlsm with VBA signing

using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigning
{
    // The sample loads a macro‑enabled .xlsm workbook, fetches an X509Certificate2 from the CurrentUser\My store using a supplied thumbprint, creates a DigitalSignature, signs the workbook's VbaProject, saves the signed file, and optionally checks the signature status.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: AsposeCellsVbaSigning <input.xlsm> <output.xlsm> <certificateThumbprint>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string thumbprint = args[2].Replace(" ", string.Empty).ToUpperInvariant();

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook (must be macro‑enabled to contain a VBA project)
                Workbook workbook = new Workbook(inputPath);

                // Ensure the workbook actually has a VBA project; if not, create a dummy one
                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project. Creating a temporary macro‑enabled workbook.");
                    // Save as macro‑enabled, reopen to get a VbaProject instance
                    string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                // Retrieve the certificate from the CurrentUser\My store
                X509Certificate2 certificate = GetCertificateByThumbprint(thumbprint);
                if (certificate == null)
                {
                    Console.WriteLine($"Error: Certificate with thumbprint '{thumbprint}' not found in the CurrentUser\\My store.");
                    return;
                }

                // Create a DigitalSignature object using the certificate
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Signed by Aspose.Cells VBA signing utility",
                    DateTime.Now);

                // Sign the VBA project
                workbook.VbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // Save the signed workbook
                workbook.Save(outputPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to: {outputPath}");

                // Optional verification step
                VerifySignature(outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Retrieves an X509Certificate2 from the CurrentUser\My store by thumbprint.
        /// </summary>
        private static X509Certificate2 GetCertificateByThumbprint(string thumbprint)
        {
            X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
            try
            {
                store.Open(OpenFlags.ReadOnly);
                X509Certificate2Collection found = store.Certificates.Find(
                    X509FindType.FindByThumbprint,
                    thumbprint,
                    validOnly: false);

                return found.Cast<X509Certificate2>().FirstOrDefault();
            }
            finally
            {
                store.Close();
            }
        }

        /// <summary>
        /// Loads a workbook and prints out the VBA signature status.
        /// </summary>
        private static void VerifySignature(string signedWorkbookPath)
        {
            try
            {
                Workbook signedWorkbook = new Workbook(signedWorkbookPath);
                VbaProject vbaProject = signedWorkbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("Verification: No VBA project found in the signed workbook.");
                    return;
                }

                Console.WriteLine($"Verification: IsSigned = {vbaProject.IsSigned}");
                Console.WriteLine($"Verification: IsValidSigned = {vbaProject.IsValidSigned}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Verification failed: {ex.Message}");
            }
        }
    }
}
