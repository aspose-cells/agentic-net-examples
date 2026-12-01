// Title: Add stdole VBA library reference to multiple Excel workbooks and produce a batch summary using Aspose.Cells for .NET
// Common Searches: C# code to add stdole reference to all .xls, .xlsx, .xlsm files in a folder with Aspose.Cells | How to convert a non‑macro Excel workbook to macro‑enabled and insert a VBA library reference programmatically | Batch update Excel workbooks with VBA references and get a success/failure report in .NET | Aspose.Cells VbaProject AddRegisteredReference for bulk workbook processing | Automate adding the standard OLE library to multiple Excel files using Aspose.Cells
// Tags: add stdole reference Aspose.Cells VbaProject | batch update VBA references in Excel workbooks C# | convert Excel to macro-enabled Aspose.Cells | bulk process .xls .xlsx .xlsm files Aspose.Cells | generate processing summary Aspose.Cells batch

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace BatchVbaReferenceAdder
{
    // The C# utility scans a given directory for .xls, .xlsx, and .xlsm files, loads each workbook with Aspose.Cells, creates a temporary macro‑enabled copy when necessary, ensures a VBA project exists, adds the stdole library reference via VbaProject.References.AddRegisteredReference, saves the workbook back as a macro‑enabled file, cleans up any temporary files, and records successful and failed updates. At the end it prints a concise summary of total files processed, successes, and failures with detailed error information.
    class Program
    {
        // Standard library reference details (stdole)
        private const string StdOleName = "stdole";
        private const string StdOleLibId = "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\system32\\stdole2.tlb#OLE Automation";

        static void Main(string[] args)
        {
            // Determine the folder to process
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm" };

            // Collect files
            var files = new List<string>();
            foreach (var ext in extensions)
            {
                files.AddRange(Directory.GetFiles(folderPath, "*" + ext, SearchOption.TopDirectoryOnly));
            }

            if (files.Count == 0)
            {
                Console.WriteLine("No Excel files found in the specified folder.");
                return;
            }

            var successes = new List<string>();
            var failures = new List<string>();

            foreach (var filePath in files)
            {
                Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");
                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    bool createdTempFile = false;
                    string tempFilePath = filePath;

                    // Ensure the workbook is macro-enabled (.xlsm) so that a VBA project can exist
                    if (!Path.GetExtension(filePath).Equals(".xlsm", StringComparison.OrdinalIgnoreCase))
                    {
                        // Save a temporary macro-enabled copy
                        tempFilePath = Path.Combine(Path.GetTempPath(),
                            Path.GetFileNameWithoutExtension(filePath) + "_temp.xlsm");
                        workbook.Save(tempFilePath, SaveFormat.Xlsm);
                        workbook = new Workbook(tempFilePath);
                        createdTempFile = true;
                    }

                    // Verify that a VBA project is present
                    if (workbook.VbaProject == null)
                    {
                        throw new InvalidOperationException("VBA project could not be created.");
                    }

                    // Add the standard library reference (stdole)
                    workbook.VbaProject.References.AddRegisteredReference(StdOleName, StdOleLibId);

                    // Save the workbook back to the original location (as .xlsm)
                    workbook.Save(filePath, SaveFormat.Xlsm);

                    // Clean up temporary file if one was created
                    if (createdTempFile && File.Exists(tempFilePath))
                    {
                        File.Delete(tempFilePath);
                    }

                    successes.Add(filePath);
                    Console.WriteLine("  Success");
                }
                catch (Exception ex)
                {
                    failures.Add($"{filePath}: {ex.Message}");
                    Console.WriteLine($"  Failed: {ex.Message}");
                }
            }

            // Summary
            Console.WriteLine();
            Console.WriteLine("Batch processing completed.");
            Console.WriteLine($"Total files processed: {files.Count}");
            Console.WriteLine($"Successful updates:   {successes.Count}");
            Console.WriteLine($"Failures:            {failures.Count}");

            if (failures.Count > 0)
            {
                Console.WriteLine();
                Console.WriteLine("Failure details:");
                foreach (var fail in failures)
                {
                    Console.WriteLine($" - {fail}");
                }
            }
        }
    }
}
