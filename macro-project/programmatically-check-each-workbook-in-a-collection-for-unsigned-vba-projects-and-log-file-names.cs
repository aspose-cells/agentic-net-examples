// Title: C# program to scan a folder of Excel workbooks and log files with unsigned VBA projects using Aspose.Cells
// Common Searches: how to list Excel files with unsigned VBA macros using Aspose.Cells in C# | C# Aspose.Cells check VBA project signature for multiple workbooks | detect unsigned macro-enabled Excel workbooks programmatically with Aspose.Cells | log workbook names that have unsigned VBA projects using Aspose.Cells .NET | enumerate Excel files and identify unsigned VBA projects in a directory C#
// Tags: scan Excel workbooks for unsigned VBA projects using Aspose.Cells | batch VBA signature verification in .xlsm and .xlsb files C# | log file names of workbooks with unsigned VBA macros Aspose.Cells | enumerate macro-enabled Excel files and check IsSigned property | automate VBA project signature detection across a folder .NET

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace UnsignedVbaChecker
{
    // The sample loads each Excel file in a specified folder (or the current directory) with Aspose.Cells, skips files without macros, accesses the VbaProject, evaluates its IsSigned property, collects the paths of workbooks whose VBA projects are not signed, and writes those names to an UnsignedVbaWorkbooks.txt log file while providing console status and error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder that contains the workbooks.
            string folderPath;
            if (args.Length > 0 && Directory.Exists(args[0]))
            {
                folderPath = args[0];
            }
            else
            {
                folderPath = Directory.GetCurrentDirectory();
                Console.WriteLine($"No valid folder argument supplied. Using current directory: {folderPath}");
            }

            // Prepare a list to collect file names with unsigned VBA projects.
            List<string> unsignedVbaFiles = new List<string>();

            // Define the file extensions we want to process.
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".xls2003", ".xls2007" };

            // Enumerate all matching files in the folder (non‑recursive; change SearchOption if needed).
            IEnumerable<string> workbookFiles = Directory.EnumerateFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly);
            foreach (string filePath in workbookFiles)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // Skip non‑Excel files.

                try
                {
                    // Load the workbook.
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        // Quick check: does the workbook contain any macros?
                        // HasMacro is true for .xlsm, .xlsb, etc. If false, there is no VBA project to inspect.
                        if (!workbook.HasMacro)
                        {
                            // No VBA project present – nothing to sign.
                            continue;
                        }

                        // Access the VBA project. The property is never null for macro‑enabled files,
                        // but we guard against unexpected nulls.
                        VbaProject vbaProject = workbook.VbaProject;
                        if (vbaProject == null)
                        {
                            // Unexpected situation – treat as unsigned for safety.
                            unsignedVbaFiles.Add(filePath);
                            Console.WriteLine($"[WARN] VBA project object is null for file: {Path.GetFileName(filePath)}");
                            continue;
                        }

                        // Determine if the VBA project is signed.
                        bool isSigned = vbaProject.IsSigned;

                        if (!isSigned)
                        {
                            unsignedVbaFiles.Add(filePath);
                            Console.WriteLine($"[UNSIGNED] {Path.GetFileName(filePath)}");
                        }
                        else
                        {
                            Console.WriteLine($"[SIGNED]   {Path.GetFileName(filePath)}");
                        }
                    }
                }
                catch (Exception ex)
                {
                    // Log any errors that occur while processing a file.
                    Console.WriteLine($"[ERROR] Failed to process '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            // Write the results to a log file in the same folder.
            string logFilePath = Path.Combine(folderPath, "UnsignedVbaWorkbooks.txt");
            try
            {
                File.WriteAllLines(logFilePath, unsignedVbaFiles);
                Console.WriteLine();
                Console.WriteLine($"Processing complete. {unsignedVbaFiles.Count} unsigned VBA workbook(s) logged to:");
                Console.WriteLine(logFilePath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[ERROR] Unable to write log file: {ex.Message}");
            }
        }
    }
}
