// Title: Validate digital signatures of multiple Excel workbooks and export results to a CSV report with Aspose.Cells for .NET
// Common Searches: C# code to batch verify digital signatures in .xlsx files using Aspose.Cells | How to generate a CSV summary of Excel workbook signature validation with Aspose.Cells .NET | Aspose.Cells iterate through a folder and check workbook digital signatures in C# | Report invalid digital signatures in multiple Excel files using Aspose.Cells | Handle password‑protected Excel files while validating signatures with Aspose.Cells
// Tags: Aspose.Cells batch digital signature verification | C# generate Excel signature validation CSV | process multiple .xlsx digital signatures Aspose | error handling for protected workbooks Aspose.Cells | digital signature collection enumeration Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace BatchSignatureValidator
{
    // The utility scans a given directory for Excel workbooks (.xlsx, .xlsm, .xlsb, .xls), loads each file with Aspose.Cells, extracts its DigitalSignatureCollection, counts total, valid, and invalid signatures, captures any loading errors (including password‑protected or corrupted files), and writes a CSV report summarizing filename, signature counts, overall status, and error messages.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: BatchSignatureValidator <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported workbook extensions
            string[] extensions = new[] { "*.xlsx", "*.xlsm", "*.xlsb", "*.xls" };
            List<string> workbookFiles = new List<string>();

            foreach (var ext in extensions)
            {
                try
                {
                    workbookFiles.AddRange(Directory.GetFiles(folderPath, ext, SearchOption.TopDirectoryOnly));
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Could not enumerate files with pattern \"{ext}\": {ex.Message}");
                }
            }

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine("No workbook files found in the specified folder.");
                return;
            }

            string reportPath = Path.Combine(folderPath, "SignatureValidationReport.csv");
            try
            {
                using (var writer = new StreamWriter(reportPath, false))
                {
                    // CSV header
                    writer.WriteLine("FileName,SignatureCount,ValidCount,InvalidCount,OverallStatus,ErrorMessage");

                    foreach (var filePath in workbookFiles)
                    {
                        string fileName = Path.GetFileName(filePath);
                        int signatureCount = 0;
                        int validCount = 0;
                        int invalidCount = 0;
                        string overallStatus = "NoSignatures";
                        string errorMessage = string.Empty;

                        try
                        {
                            if (!File.Exists(filePath))
                                throw new FileNotFoundException("Workbook file not found.", filePath);

                            // Load workbook (no password handling – will throw if password protected)
                            Workbook workbook = new Workbook(filePath);

                            // Retrieve digital signatures attached to the workbook
                            DigitalSignatureCollection signatures = workbook.GetDigitalSignature();

                            if (signatures != null)
                            {
                                foreach (DigitalSignature sig in signatures)
                                {
                                    signatureCount++;
                                    if (sig.IsValid)
                                        validCount++;
                                    else
                                        invalidCount++;
                                }

                                if (signatureCount > 0)
                                    overallStatus = (invalidCount == 0) ? "AllValid" : "SomeInvalid";
                                else
                                    overallStatus = "NoSignatures";
                            }
                            else
                            {
                                overallStatus = "NoSignatures";
                            }
                        }
                        catch (Exception ex)
                        {
                            // Capture any exception (e.g., corrupted file, password protected, unsupported format)
                            errorMessage = ex.Message.Replace(',', ';'); // Avoid breaking CSV columns
                            overallStatus = "Error";
                        }

                        // Write CSV line
                        writer.WriteLine($"{EscapeCsv(fileName)},{signatureCount},{validCount},{invalidCount},{overallStatus},{EscapeCsv(errorMessage)}");
                        Console.WriteLine($"{fileName}: Signatures={signatureCount}, Valid={validCount}, Invalid={invalidCount}, Status={overallStatus}");
                    }
                }

                Console.WriteLine($"Validation report generated at: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to generate report: {ex.Message}");
            }
        }

        private static string EscapeCsv(string field)
        {
            if (string.IsNullOrEmpty(field))
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return field;
            }
        }
    }
}
