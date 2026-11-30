// Title: C# batch encrypt Excel workbooks with Aspose.Cells and create a CSV encryption report
// Common Searches: c# bulk encrypt xlsx files in a folder using Aspose.Cells | how to apply password protection to multiple Excel workbooks programmatically | generate a CSV log of encrypted Excel files with Aspose.Cells | asp.net encrypt all .xls and .xlsx files and output report | Aspose.Cells encrypt workbook and record encryption algorithm in CSV
// Tags: Aspose.Cells bulk workbook encryption | password protection for Excel files C# | CSV log generation for encrypted workbooks | process multiple .xls .xlsx .xlsm .xlsb files Aspose.Cells | programmatic Excel file security .NET | record encryption algorithm Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.Collections.Generic;
using Aspose.Cells;

namespace BatchEncryptWorkbooks
{
    // The sample loads every .xls, .xlsx, .xlsm, and .xlsb file from a specified input directory, applies a common password using Aspose.Cells' workbook Settings.Password property, saves the encrypted files to an output folder, and writes a UTF‑8 CSV report that lists each file name together with the applied encryption algorithm (PasswordProtected) or any error that occurred.
    class Program
    {
        // Adjust these paths as needed or pass them as command‑line arguments.
        private const string InputFolder = @"InputWorkbooks";
        private const string OutputFolder = @"EncryptedWorkbooks";
        private const string ReportCsvPath = @"EncryptionReport.csv";

        // Password to apply to all workbooks.
        private const string EncryptionPassword = "Password123";

        static void Main(string[] args)
        {
            try
            {
                // Allow overriding folders via command line.
                string inputFolder = InputFolder;
                string outputFolder = OutputFolder;
                string reportPath = ReportCsvPath;

                if (args.Length >= 1) inputFolder = args[0];
                if (args.Length >= 2) outputFolder = args[1];
                if (args.Length >= 3) reportPath = args[2];

                Console.WriteLine($"Input folder : {Path.GetFullPath(inputFolder)}");
                Console.WriteLine($"Output folder: {Path.GetFullPath(outputFolder)}");
                Console.WriteLine($"Report file  : {Path.GetFullPath(reportPath)}");

                // Ensure folders exist.
                if (!Directory.Exists(inputFolder))
                {
                    Console.Error.WriteLine($"Input folder does not exist: {inputFolder}");
                    return;
                }
                Directory.CreateDirectory(outputFolder);

                // Prepare CSV report.
                var reportLines = new List<string> { "FileName,EncryptionAlgorithm" };

                // Process each supported workbook.
                string[] supportedExtensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };
                foreach (string filePath in Directory.GetFiles(inputFolder))
                {
                    string ext = Path.GetExtension(filePath).ToLowerInvariant();
                    if (Array.IndexOf(supportedExtensions, ext) < 0)
                    {
                        Console.WriteLine($"Skipping unsupported file: {Path.GetFileName(filePath)}");
                        continue;
                    }

                    try
                    {
                        Console.WriteLine($"Encrypting: {Path.GetFileName(filePath)}");

                        // Verify the file exists before loading.
                        if (!File.Exists(filePath))
                        {
                            Console.Error.WriteLine($"File not found: {filePath}");
                            reportLines.Add($"{Path.GetFileName(filePath)},ERROR:File not found");
                            continue;
                        }

                        // Load the workbook.
                        Workbook workbook = new Workbook(filePath);

                        // Apply password protection (default encryption).
                        workbook.Settings.Password = EncryptionPassword;

                        // Save encrypted workbook. Aspose.Cells infers format from the file extension.
                        string outputFilePath = Path.Combine(outputFolder, Path.GetFileName(filePath));
                        workbook.Save(outputFilePath);

                        // Record the algorithm used (standard password protection).
                        string algorithmName = "PasswordProtected";
                        reportLines.Add($"{Path.GetFileName(filePath)},{algorithmName}");

                        Console.WriteLine($"Successfully encrypted to {outputFilePath} using {algorithmName}");
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"Error processing file {Path.GetFileName(filePath)}: {ex.Message}");
                        reportLines.Add($"{Path.GetFileName(filePath)},ERROR:{ex.Message.Replace(',', ';')}");
                    }
                }

                // Write CSV report.
                File.WriteAllLines(reportPath, reportLines, Encoding.UTF8);
                Console.WriteLine($"Encryption report written to {reportPath}");
            }
            catch (Exception outerEx)
            {
                Console.Error.WriteLine($"Fatal error: {outerEx.Message}");
            }
        }
    }
}
