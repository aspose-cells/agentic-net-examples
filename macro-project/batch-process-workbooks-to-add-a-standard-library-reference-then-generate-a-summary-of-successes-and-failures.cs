// Title: C# program to batch add the stdole VBA library reference to macro‑enabled Excel workbooks using Aspose.Cells
// Common Searches: how to add stdole reference to multiple .xlsm files with Aspose.Cells C# | batch update VBA references in Excel workbooks using Aspose.Cells for .NET | C# code to ensure a VBA project exists before adding a library reference in Excel files | process a folder of .xlsx and .xlsm files to insert stdole library via Aspose.Cells | Aspose.Cells macro project automation to add standard OLE library to workbooks
// Tags: batch add VBA reference Aspose.Cells | insert stdole library into macro-enabled workbook C# | ensure VBA project exists before saving Aspose.Cells | process .xlsm and .xlsx files programmatically | macro project reference management Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsBatchVbaReference
{
    // The C# utility validates input and output directories, scans for .xlsm and .xlsx files, loads each workbook with Aspose.Cells, creates a VBA project when missing, adds the stdole library reference if not already present, saves the workbook as a macro‑enabled file, logs successes and failures, and finally prints a summary of total, successful, and failed files.
    class Program
    {
        // Standard library reference details (stdole)
        private const string StdOleName = "stdole";
        private const string StdOleLibId = "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\system32\\stdole2.tlb#OLE Automation";

        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsBatchVbaReference <input_folder> [output_folder]");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args.Length > 1 ? args[1] : inputFolder;

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\": {ex.Message}");
                    return;
                }
            }

            // Gather workbook files (process .xlsm and .xlsx)
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            List<string> supportedFiles = new List<string>();
            foreach (var file in workbookFiles)
            {
                string ext = Path.GetExtension(file).ToLowerInvariant();
                if (ext == ".xlsm" || ext == ".xlsx")
                {
                    supportedFiles.Add(file);
                }
            }

            if (supportedFiles.Count == 0)
            {
                Console.WriteLine("No .xlsm or .xlsx files found in the input folder.");
                return;
            }

            int total = supportedFiles.Count;
            int successCount = 0;
            int failureCount = 0;
            List<string> failureDetails = new List<string>();

            foreach (var sourcePath in supportedFiles)
            {
                string fileName = Path.GetFileName(sourcePath);
                string destPath = Path.Combine(outputFolder, fileName);

                try
                {
                    // Load workbook (auto-detect format)
                    Workbook workbook = new Workbook(sourcePath);

                    // Ensure workbook is macro-enabled (has a VBA project)
                    EnsureVbaProjectExists(workbook, ref destPath);

                    // Add the standard library reference
                    AddStandardReference(workbook);

                    // Save workbook (overwrite or to output folder)
                    workbook.Save(destPath, SaveFormat.Xlsm);
                    workbook.Dispose();

                    Console.WriteLine($"[SUCCESS] Processed \"{fileName}\" -> \"{Path.GetFileName(destPath)}\"");
                    successCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[FAIL]   {fileName} : {ex.Message}");
                    failureCount++;
                    failureDetails.Add($"{fileName}: {ex.Message}");
                }
            }

            // Summary
            Console.WriteLine();
            Console.WriteLine("=== Batch Processing Summary ===");
            Console.WriteLine($"Total files examined : {total}");
            Console.WriteLine($"Successfully processed: {successCount}");
            Console.WriteLine($"Failed                : {failureCount}");

            if (failureCount > 0)
            {
                Console.WriteLine();
                Console.WriteLine("Failure details:");
                foreach (var detail in failureDetails)
                {
                    Console.WriteLine($" - {detail}");
                }
            }
        }

        private static void EnsureVbaProjectExists(Workbook workbook, ref string destPath)
        {
            // If the workbook already has a VBA project, nothing to do.
            if (workbook.VbaProject != null)
                return;

            // Save as temporary macro-enabled workbook
            string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
            workbook.Save(tempPath, SaveFormat.Xlsm);
            workbook.Dispose();

            // Reload the temporary workbook which now contains a VBA project
            Workbook macroWorkbook = new Workbook(tempPath);
            // Replace the original workbook reference with the macro-enabled one
            workbook = macroWorkbook;

            // Update destination path to ensure we save as .xlsm
            string originalExt = Path.GetExtension(destPath).ToLowerInvariant();
            if (originalExt != ".xlsm")
            {
                destPath = Path.ChangeExtension(destPath, ".xlsm");
            }

            // Clean up temporary file
            try
            {
                File.Delete(tempPath);
            }
            catch
            {
                // Ignored – not critical
            }
        }

        /// <summary>
        /// Adds the standard library reference (stdole) to the workbook's VBA project.
        /// If the reference already exists, the method silently skips adding it again.
        /// </summary>
        private static void AddStandardReference(Workbook workbook)
        {
            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
                throw new InvalidOperationException("VBA project could not be created.");

            VbaProjectReferenceCollection references = vbaProject.References;

            // Check if the reference already exists to avoid duplicates
            foreach (var refItem in references)
            {
                if (string.Equals(refItem.Name, StdOleName, StringComparison.OrdinalIgnoreCase))
                {
                    // Reference already present
                    return;
                }
            }

            // Add the registered reference
            int addedIndex = references.AddRegisteredReference(StdOleName, StdOleLibId);
            if (addedIndex < 0)
                throw new InvalidOperationException("Failed to add the standard library reference.");
        }
    }
}
