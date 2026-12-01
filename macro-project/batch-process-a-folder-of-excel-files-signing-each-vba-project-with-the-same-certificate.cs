// Title: Batch signing VBA projects in macro‑enabled Excel (.xlsm) workbooks using Aspose.Cells for .NET (C#)
// Common Searches: C# code to sign VBA projects in all .xlsm files in a folder with Aspose.Cells | Aspose.Cells batch VBA digital signature for macro‑enabled Excel workbooks | How to apply an X509Certificate2 to VBA projects in multiple Excel files using .NET | Automate signing of macro‑enabled Excel files in C# with Aspose.Cells VbaProject.Sign | Command‑line tool to sign VBA macros in a directory of .xlsm workbooks
// Tags: batch VBA project signing Aspose.Cells | VbaProject.Sign with X509Certificate2 | sign macro-enabled .xlsm workbooks C# | digital signature for Excel VBA projects .NET | process folder of .xlsm files Aspose.Cells | load X509Certificate2 for VBA signing

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace BatchVbaSigner
{
    // A C# console utility that takes input and output folder paths, a certificate file and password, loads the X509Certificate2 once, creates a DigitalSignature, iterates over every *.xlsm file in the input folder, loads each workbook with Aspose.Cells, checks for a VbaProject, signs it via VbaProject.Sign, saves the signed workbook to the output folder, and logs the signing status and any errors.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 4)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: BatchVbaSigner.exe <inputFolder> <outputFolder> <certificatePath> <certificatePassword>");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];
            string certPath = args[2];
            string certPassword = args[3];

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Certificate file not found: {certPath}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Load the certificate once – it will be reused for every workbook
            X509Certificate2 certificate;
            try
            {
                certificate = new X509Certificate2(certPath, certPassword);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load certificate: {ex.Message}");
                return;
            }

            // Prepare a DigitalSignature instance that will be applied to each VBA project
            DigitalSignature signature = new DigitalSignature(certificate, "Batch VBA signing", DateTime.Now);

            string[] excelFiles = Directory.GetFiles(inputFolder, "*.xlsm", SearchOption.TopDirectoryOnly);
            if (excelFiles.Length == 0)
            {
                Console.WriteLine("No macro‑enabled Excel files (*.xlsm) found in the input folder.");
                return;
            }

            foreach (string filePath in excelFiles)
            {
                string fileName = Path.GetFileName(filePath);
                string outputPath = Path.Combine(outputFolder, fileName);

                try
                {
                    // Load the workbook (macro‑enabled)
                    Workbook workbook = new Workbook(filePath);

                    // Verify that a VBA project exists
                    VbaProject vbaProject = workbook.VbaProject;
                    if (vbaProject == null)
                    {
                        Console.WriteLine($"[{fileName}] No VBA project found – skipping.");
                        continue;
                    }

                    // Sign the VBA project
                    vbaProject.Sign(signature);

                    // Save the signed workbook (overwrite or write to output folder)
                    workbook.Save(outputPath, SaveFormat.Xlsm);

                    // Verify signing status (optional but helpful for logging)
                    bool isSigned = workbook.VbaProject.IsSigned;
                    bool isValid = workbook.VbaProject.IsValidSigned;

                    Console.WriteLine($"[{fileName}] Signed successfully. IsSigned={isSigned}, IsValidSigned={isValid}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[{fileName}] Error: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }
    }
}
