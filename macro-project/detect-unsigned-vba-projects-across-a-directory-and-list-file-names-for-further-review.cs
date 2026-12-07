// Title: Scanning a directory for unsigned VBA projects in Excel workbooks with Aspose.Cells for .NET (C#)
// Common Searches: C# code to find Excel files with unsigned VBA macros using Aspose.Cells | how to list unsigned VBA projects in a folder of .xlsm files in .NET | Aspose.Cells example for checking VBA project signing status across multiple workbooks | generate a text report of Excel files that contain unsigned VBA projects in C# | recursive scan for macro-enabled Excel files and detect unsigned VBA projects with Aspose.Cells
// Tags: detect unsigned VBA projects Aspose.Cells | enumerate macro-enabled Excel files C# | check VBA signing status .NET | write unsigned VBA file list to text file | load workbook with LoadOptions Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace DetectUnsignedVbaProjects
{
    // A C# console application that recursively scans a given folder (or the current directory), enumerates all Excel workbooks—including macro‑enabled formats—loads each workbook with Aspose.Cells, checks if a VBA project exists and whether it is signed via VbaProject.IsSigned, collects the paths of unsigned VBA projects, prints them to the console, and writes the list to an "UnsignedVbaProjects.txt" report file.
    class Program
    {
        /// <param name="args">
        /// Optional: first argument is the path to the directory to scan.
        /// If omitted, the current working directory is used.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the directory to scan
            string targetDirectory = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(targetDirectory))
            {
                Console.Error.WriteLine($"Error: Directory does not exist -> {targetDirectory}");
                return;
            }

            Console.WriteLine($"Scanning directory: {targetDirectory}");
            Console.WriteLine();

            // Supported Excel extensions (including macro-enabled formats)
            string[] excelExtensions = new[]
            {
                ".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx", ".xltm"
            };

            // List to hold files with unsigned VBA projects
            List<string> unsignedVbaFiles = new List<string>();

            // Enumerate files recursively
            IEnumerable<string> allFiles;
            try
            {
                allFiles = Directory.EnumerateFiles(targetDirectory, "*.*", SearchOption.AllDirectories);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"[ERROR] Unable to enumerate files: {ex.Message}");
                return;
            }

            int totalExamined = 0;

            foreach (string filePath in allFiles)
            {
                // Filter by extension (case‑insensitive)
                string ext = Path.GetExtension(filePath);
                if (!excelExtensions.Contains(ext, StringComparer.OrdinalIgnoreCase))
                {
                    continue; // Not an Excel file
                }

                totalExamined++;

                // Ensure the file actually exists before attempting to load
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"[WARNING] File not found (skipped): {filePath}");
                    continue;
                }

                try
                {
                    // Load the workbook (use LoadOptions to avoid loading macros if not needed)
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);
                    Workbook workbook = new Workbook(filePath, loadOptions);

                    // Check if a VBA project exists
                    VbaProject vbaProject = workbook.VbaProject;
                    if (vbaProject == null)
                    {
                        // No VBA project – nothing to report
                        continue;
                    }

                    // Determine signing status
                    bool isSigned = vbaProject.IsSigned;

                    if (!isSigned)
                    {
                        unsignedVbaFiles.Add(filePath);
                        Console.WriteLine($"[UNSIGNED] {filePath}");
                    }
                }
                catch (Exception ex)
                {
                    // Log the error but continue processing other files
                    Console.Error.WriteLine($"[ERROR] Failed to process '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine("=== Scan Summary ===");
            Console.WriteLine($"Total Excel files examined: {totalExamined}");
            Console.WriteLine($"Unsigned VBA projects found: {unsignedVbaFiles.Count}");

            if (unsignedVbaFiles.Count > 0)
            {
                string reportPath = Path.Combine(targetDirectory, "UnsignedVbaProjects.txt");
                try
                {
                    File.WriteAllLines(reportPath, unsignedVbaFiles);
                    Console.WriteLine($"List of unsigned files written to: {reportPath}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to write report file: {ex.Message}");
                }
            }
            else
            {
                Console.WriteLine("No unsigned VBA projects detected.");
            }
        }
    }
}
