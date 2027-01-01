// Title: How to sign an Excel VBA project in an XLSM workbook using a Windows certificate thumbprint with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells sign VBA project using certificate thumbprint | Create or load macro-enabled XLSM workbook and apply digital signature with Aspose.Cells | Retrieve X509Certificate2 from CurrentUser\My store by thumbprint in .NET | Verify VBA project signature after signing with Aspose.Cells | Use VbaProject.Sign method to sign Excel macros programmatically
// Tags: Aspose.Cells sign VBA project | digital signature XLSM workbook | retrieve X509 certificate by thumbprint .NET | macro-enabled workbook signing C# | VbaProject.Sign method Aspose.Cells

using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigning
{
    // The example loads (or creates) a macro‑enabled XLSM workbook, adds a simple VBA module if needed, fetches an X509Certificate2 from the CurrentUser\My store using a supplied thumbprint, builds an Aspose.Cells DigitalSignature, signs the workbook's VbaProject, saves the signed file, and then reloads it to display the IsSigned and IsValidSigned properties.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length != 2)
                {
                    Console.WriteLine("Incorrect number of arguments.");
                    Console.WriteLine("Usage: AsposeCellsVbaSigning.exe <WorkbookPath> <CertificateThumbprint>");
                    return;
                }

                string workbookPath = args[0];
                string thumbprint = args[1].Replace(" ", string.Empty).ToUpperInvariant();

                // Load or create workbook
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    Console.WriteLine($"Loading workbook from \"{workbookPath}\"...");
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    Console.WriteLine($"Workbook not found. Creating a new macro-enabled workbook at \"{workbookPath}\"...");
                    workbook = new Workbook();

                    // Ensure the workbook is macro-enabled by adding a simple VBA module
                    VbaProject vbaProject = workbook.VbaProject;
                    int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "AutoModule");
                    VbaModule module = vbaProject.Modules[moduleIndex];
                    module.Codes = "Sub AutoOpen()\r\n    MsgBox \"Workbook opened.\"\r\nEnd Sub";

                    // Save as macro-enabled file so that the VBA project persists
                    workbook.Save(workbookPath, SaveFormat.Xlsm);
                    // Reload the saved file to work with a proper OOXML macro-enabled package
                    workbook = new Workbook(workbookPath);
                }

                // Retrieve certificate from the CurrentUser\My store by thumbprint
                Console.WriteLine($"Searching for certificate with thumbprint: {thumbprint}");
                X509Certificate2 certificate = FindCertificateByThumbprint(thumbprint);
                if (certificate == null)
                {
                    Console.WriteLine("Certificate not found in the CurrentUser\\My store.");
                    return;
                }

                Console.WriteLine($"Certificate found: Subject = \"{certificate.Subject}\"");

                // Create a DigitalSignature instance using the certificate
                DigitalSignature digitalSignature = new DigitalSignature(
                    certificate,
                    "Signed by Aspose.Cells VBA signing example",
                    DateTime.UtcNow);

                // Sign the VBA project
                VbaProject vbaProj = workbook.VbaProject;
                Console.WriteLine("Signing the VBA project...");
                vbaProj.Sign(digitalSignature);

                // Save the signed workbook
                string signedPath = Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_Signed.xlsm");

                workbook.Save(signedPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to \"{signedPath}\".");

                // Verify the signature by reloading the workbook
                Workbook verifyWorkbook = new Workbook(signedPath);
                VbaProject verifyVba = verifyWorkbook.VbaProject;

                Console.WriteLine($"IsSigned: {verifyVba.IsSigned}");
                Console.WriteLine($"IsValidSigned: {verifyVba.IsValidSigned}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="thumbprint">The thumbprint of the certificate (case‑insensitive, spaces ignored).</param>
        /// <returns>The matching X509Certificate2 or null if not found.</returns>
        private static X509Certificate2 FindCertificateByThumbprint(string thumbprint)
        {
            X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
            try
            {
                store.Open(OpenFlags.ReadOnly);
                var collection = store.Certificates.Find(
                    X509FindType.FindByThumbprint,
                    thumbprint,
                    validOnly: false);

                return collection.OfType<X509Certificate2>().FirstOrDefault();
            }
            finally
            {
                store.Close();
            }
        }
    }
}
