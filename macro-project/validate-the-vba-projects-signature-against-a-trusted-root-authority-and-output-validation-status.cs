// Title: How to validate a VBA project's digital signature in a macro-enabled .xlsm workbook using Aspose.Cells for .NET
// Common Searches: C# verify VBA project signature in an .xlsm file with Aspose.Cells | check if Excel macro VBA project is signed and trusted using .NET | build X509Chain for VBA certificate extracted from workbook in C# | Aspose.Cells IsValidSigned vs X509Chain validation for macro workbook | validate VBA project certificate chain against OS trusted roots in C#
// Tags: Aspose.Cells VBA project signature validation | X509Chain certificate chain verification for .xlsm macros | C# extract VBA project certificate raw data | IsValidSigned flag usage Aspose.Cells | macro-enabled workbook digital signature check

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaSignatureValidator
{
    // Loads a macro-enabled .xlsm workbook, accesses its VbaProject, confirms the project is signed, extracts the certificate's raw data, builds an X509Chain against the OS trusted root store with online revocation checking, compares the chain result with Aspose.Cells' IsValidSigned flag, and reports the overall signature trust status.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the path to a macro-enabled workbook (.xlsm) as the first argument.");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"File not found: {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook (must be macro-enabled to contain a VBA project)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check if the VBA project is signed
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("VBA project is not signed.");
                    return;
                }

                Console.WriteLine("VBA project is signed.");

                // Aspose provides a quick validation flag
                Console.WriteLine($"Aspose.IsValidSigned flag: {vbaProject.IsValidSigned}");

                // Retrieve the raw certificate data from the VBA project
                byte[] certRawData = vbaProject.CertRawData;

                if (certRawData == null || certRawData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is unavailable.");
                    return;
                }

                // Load the certificate from raw data
                X509Certificate2 certificate = new X509Certificate2(certRawData);

                // Build a certificate chain to validate against trusted roots
                X509Chain chain = new X509Chain();
                // Use the default chain policy (which checks against the OS trusted root store)
                chain.ChainPolicy.RevocationMode = X509RevocationMode.Online;
                chain.ChainPolicy.RevocationFlag = X509RevocationFlag.ExcludeRoot;
                chain.ChainPolicy.VerificationFlags = X509VerificationFlags.NoFlag;
                chain.ChainPolicy.VerificationTime = DateTime.Now;

                bool chainIsValid = chain.Build(certificate);

                Console.WriteLine($"Certificate chain built: {chainIsValid}");

                if (chainIsValid)
                {
                    Console.WriteLine("Certificate chain validation succeeded. The signature is trusted.");
                }
                else
                {
                    Console.WriteLine("Certificate chain validation failed. Details:");
                    foreach (X509ChainStatus status in chain.ChainStatus)
                    {
                        Console.WriteLine($" - {status.StatusInformation.Trim()} ({status.Status})");
                    }
                }

                // Additional check: compare Aspose's IsValidSigned with our chain result
                if (vbaProject.IsValidSigned && chainIsValid)
                {
                    Console.WriteLine("Overall validation result: VALID");
                }
                else
                {
                    Console.WriteLine("Overall validation result: INVALID");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
