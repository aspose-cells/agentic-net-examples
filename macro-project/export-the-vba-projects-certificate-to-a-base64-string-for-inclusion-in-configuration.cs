// Title: Export a signed VBA macro project's certificate to a Base64 string with Aspose.Cells for .NET
// Common Searches: how to extract a signed VBA project's certificate as Base64 using Aspose.Cells in C# | Aspose.Cells C# retrieve VbaProject CertRawData and convert to Base64 | export signed macro certificate to a text file with Aspose.Cells .NET | command‑line tool to output VBA project certificate Base64 string in C# | retrieve VBA project certificate bytes from an Excel workbook using Aspose.Cells
// Tags: VbaProject.CertRawData extraction Aspose.Cells | export signed VBA certificate to Base64 C# | write VBA macro certificate to file Aspose.Cells | retrieve VBA project certificate bytes .NET | convert certificate bytes to Base64 Aspose.Cells | command‑line VBA certificate exporter C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace VbaCertificateExporter
{
    // A C# console utility that loads an Excel workbook with Aspose.Cells, verifies the presence of a signed VBA project, extracts the raw certificate data via VbaProject.CertRawData, converts it to a Base64 string, and either writes the result to a specified file or prints it to the console, with comprehensive error handling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args == null || args.Length == 0)
                {
                    Console.WriteLine("Error: No input workbook path specified.");
                    Console.WriteLine("Usage: VbaCertificateExporter.exe <inputWorkbookPath> [outputFilePath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath = null;
                if (args.Length >= 2)
                {
                    outputPath = args[1];
                }

                // Load the workbook (auto-detect format)
                using (Workbook workbook = new Workbook(inputPath))
                {
                    VbaProject vbaProject = workbook.VbaProject;

                    // Verify that a VBA project exists
                    if (vbaProject == null)
                    {
                        Console.WriteLine("The workbook does not contain a VBA project.");
                        return;
                    }

                    // Check if the VBA project is signed
                    if (!vbaProject.IsSigned)
                    {
                        Console.WriteLine("The VBA project is not signed. No certificate data available.");
                        return;
                    }

                    // Retrieve the raw certificate data
                    byte[] certData = vbaProject.CertRawData;
                    if (certData == null || certData.Length == 0)
                    {
                        Console.WriteLine("Certificate raw data is empty.");
                        return;
                    }

                    // Convert to Base64
                    string base64Cert = Convert.ToBase64String(certData);

                    // Output result
                    if (!string.IsNullOrWhiteSpace(outputPath))
                    {
                        try
                        {
                            File.WriteAllText(outputPath, base64Cert, Encoding.UTF8);
                            Console.WriteLine($"Base64 certificate written to \"{outputPath}\".");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to write to output file: {ex.Message}");
                            Console.WriteLine("Base64 certificate (fallback to console):");
                            Console.WriteLine(base64Cert);
                        }
                    }
                    else
                    {
                        Console.WriteLine("Base64 Certificate:");
                        Console.WriteLine(base64Cert);
                    }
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
