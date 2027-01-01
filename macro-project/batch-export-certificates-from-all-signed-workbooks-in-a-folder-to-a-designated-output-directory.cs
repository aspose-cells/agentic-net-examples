// Title: Export digital certificates from all signed Excel workbooks in a folder using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells batch export certificates from signed Excel files | How to extract digital signatures from multiple workbooks with Aspose.Cells | Save X509Certificate2 from Excel workbook signatures to .cer files using .NET | Command‑line tool to export certificates from signed .xlsx files with Aspose.Cells | Retrieve and export digital certificates from signed Excel workbooks in C#
// Tags: Aspose.Cells export workbook certificates C# | batch process signed Excel files .NET | retrieve digital signatures Aspose.Cells | save X509Certificate2 as .cer file C# | command line certificate extraction Excel

using System;
using System.IO;
using System.Collections;
using System.Reflection;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;

namespace BatchExportCertificates
{
    // A C# console application that takes a source and output folder, scans the source for Excel files, loads each workbook with Aspose.Cells, uses reflection to access the Signatures collection, extracts each X509Certificate2, exports it as a DER‑encoded .cer file named with the workbook base name and an index, and writes the certificates to the output directory while logging progress and errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: BatchExportCertificates.exe <sourceFolder> <outputFolder>");
                return;
            }

            string sourceFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Source folder does not exist: {sourceFolder}");
                return;
            }

            // Ensure output folder exists
            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder: {ex.Message}");
                    return;
                }
            }

            // Process each Excel file in the source folder (top level only)
            string[] excelFiles = Directory.GetFiles(sourceFolder, "*.*", SearchOption.TopDirectoryOnly);
            foreach (string filePath in excelFiles)
            {
                // Filter supported Excel extensions
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (ext != ".xls" && ext != ".xlsx" && ext != ".xlsm" && ext != ".xlsb")
                {
                    continue;
                }

                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipped): {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");
                    Workbook workbook = new Workbook(filePath);

                    // Attempt to retrieve the Signatures collection via reflection
                    PropertyInfo signaturesProp = workbook.GetType().GetProperty("Signatures", BindingFlags.Public | BindingFlags.Instance);
                    if (signaturesProp == null)
                    {
                        Console.WriteLine("  Digital signature feature not available in this Aspose.Cells version.");
                        continue;
                    }

                    object signaturesObj = signaturesProp.GetValue(workbook);
                    if (signaturesObj is not IEnumerable signaturesEnum)
                    {
                        Console.WriteLine("  No digital signatures found.");
                        continue;
                    }

                    int certIndex = 0;
                    foreach (object signature in signaturesEnum)
                    {
                        try
                        {
                            // Retrieve the Certificate property via reflection
                            PropertyInfo certProp = signature.GetType().GetProperty("Certificate", BindingFlags.Public | BindingFlags.Instance);
                            X509Certificate2 cert = certProp?.GetValue(signature) as X509Certificate2;

                            if (cert == null)
                            {
                                Console.WriteLine("  Signature does not contain a certificate.");
                                continue;
                            }

                            // Export the certificate in DER encoded .cer format.
                            byte[] certBytes = cert.Export(X509ContentType.Cert);

                            string baseFileName = Path.GetFileNameWithoutExtension(filePath);
                            string certFileName = $"{baseFileName}_cert_{certIndex}.cer";
                            string certPath = Path.Combine(outputFolder, certFileName);

                            File.WriteAllBytes(certPath, certBytes);
                            Console.WriteLine($"  Exported certificate #{certIndex} to: {certFileName}");
                            certIndex++;
                        }
                        catch (Exception innerEx)
                        {
                            Console.WriteLine($"  Error processing a signature: {innerEx.Message}");
                        }
                    }

                    if (certIndex == 0)
                    {
                        Console.WriteLine("  No certificates were exported from this file.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch export completed.");
        }
    }
}
