// Title: Validate a VBA project’s digital signature in an .xlsm workbook using Aspose.Cells for .NET
// Common Searches: how to check if a VBA project in an .xlsm file is digitally signed with Aspose.Cells C# | C# code to read certificate details from a signed VBA project using Aspose.Cells | using Aspose.Cells to verify VBA macro signature and get validation errors | Aspose.Cells .NET verify VBA project signature and display certificate information | detect unsigned VBA project in Excel workbook with Aspose.Cells API
// Tags: Aspose.Cells VBA signature verification | C# extract VBA project certificate Aspose.Cells | VbaProject IsValidSigned usage | read raw certificate data from VBA project | detect unsigned macro workbook .xlsm

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;
using System.Security.Cryptography.X509Certificates;

namespace VbaSignatureValidator
{
    // The program loads an .xlsm workbook, accesses its VbaProject, prints basic project properties, extracts the raw certificate data, creates an X509Certificate2 to show certificate details, and reports whether the VBA project's digital signature is valid using the IsSigned and IsValidSigned properties.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Resolve input file
                // -----------------------------------------------------------------
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: VbaSignatureValidator <path-to-workbook.xlsm>");
                    return;
                }

                string workbookPath = args[0];

                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                    return;
                }

                // -----------------------------------------------------------------
                // 2. Load the workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook: {Path.GetFileName(workbookPath)}");

                // -----------------------------------------------------------------
                // 3. Access the VBA project
                // -----------------------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // -----------------------------------------------------------------
                // 4. Report basic VBA project information
                // -----------------------------------------------------------------
                Console.WriteLine($"VBA Project Name          : {vbaProject.Name}");
                Console.WriteLine($"Is Signed                 : {vbaProject.IsSigned}");
                Console.WriteLine($"Is Valid Signed           : {vbaProject.IsValidSigned}");
                Console.WriteLine($"Is Protected              : {vbaProject.IsProtected}");
                Console.WriteLine($"Is Locked For Viewing     : {vbaProject.IsLockedForView}");
                Console.WriteLine($"Modules Count             : {vbaProject.Modules.Count}");

                // -----------------------------------------------------------------
                // 5. If signed, attempt deeper verification
                // -----------------------------------------------------------------
                if (vbaProject.IsSigned)
                {
                    // The IsValidSigned property already performs internal verification.
                    // We can additionally expose the certificate details.
                    byte[] certRaw = vbaProject.CertRawData;

                    if (certRaw != null && certRaw.Length > 0)
                    {
                        try
                        {
                            X509Certificate2 cert = new X509Certificate2(certRaw);
                            Console.WriteLine("Certificate Details:");
                            Console.WriteLine($"  Subject        : {cert.Subject}");
                            Console.WriteLine($"  Issuer         : {cert.Issuer}");
                            Console.WriteLine($"  NotBefore      : {cert.NotBefore}");
                            Console.WriteLine($"  NotAfter       : {cert.NotAfter}");
                            Console.WriteLine($"  Thumbprint     : {cert.Thumbprint}");
                        }
                        catch (Exception certEx)
                        {
                            Console.WriteLine($"Failed to parse certificate data: {certEx.Message}");
                        }
                    }
                    else
                    {
                        Console.WriteLine("Certificate raw data is unavailable.");
                    }

                    // Report validation result
                    if (vbaProject.IsValidSigned)
                    {
                        Console.WriteLine("The VBA project signature is valid.");
                    }
                    else
                    {
                        Console.WriteLine("The VBA project signature is INVALID.");
                        // Additional diagnostics could be added here if Aspose exposed error codes.
                    }
                }
                else
                {
                    Console.WriteLine("The VBA project is not signed. No verification performed.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
