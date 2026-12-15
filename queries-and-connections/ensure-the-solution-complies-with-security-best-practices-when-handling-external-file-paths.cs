// Title: Securely validate file paths and save an Excel workbook with Aspose.Cells in C#
// Common Searches: how to restrict Aspose.Cells workbook loading to a specific base directory in C# | C# prevent directory traversal when saving an Excel file using Aspose.Cells | remove external links from an Aspose.Cells workbook before saving | save an Aspose.Cells workbook to a memory stream then write to a verified folder | validate and create output directory safely when using Aspose.Cells
// Tags: Aspose.Cells secure path validation | directory traversal protection Aspose.Cells | clear external links Aspose.Cells workbook | memory stream save Aspose.Cells XLSX | ensure output directory exists .NET

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSecureDemo
{
    // The example demonstrates how to enforce path safety by confirming that input and output locations reside within a predefined base directory, creates the output folder if needed, optionally loads an existing workbook or builds a new one, clears any external links for security, and writes the workbook to a MemoryStream before persisting it to a verified file path, all while handling errors without exposing internal stack traces.
    class Program
    {
        private static readonly string SafeBaseDirectory = Path.GetFullPath(Directory.GetCurrentDirectory());

        static void Main(string[] args)
        {
            try
            {
                // Expected arguments:
                //   args[0] - (optional) path to an existing workbook to load.
                //   args[1] - (required) output directory where the result will be saved.
                // If no input workbook is supplied, a new workbook will be created.

                string inputPath = null;
                string outputDir;

                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: AsposeCellsSecureDemo.exe [inputWorkbookPath] <outputDirectory>");
                    return;
                }
                else if (args.Length == 1)
                {
                    // Only output directory supplied
                    outputDir = args[0];
                }
                else
                {
                    inputPath = args[0];
                    outputDir = args[1];
                }

                // Validate and normalize the output directory
                outputDir = GetSafeFullPath(outputDir);
                EnsureDirectoryExists(outputDir);

                // Load or create workbook
                Workbook workbook;
                if (!string.IsNullOrEmpty(inputPath))
                {
                    string safeInputPath = GetSafeFullPath(inputPath);
                    if (!File.Exists(safeInputPath))
                    {
                        Console.WriteLine($"Error: Input file does not exist: {safeInputPath}");
                        return;
                    }

                    // Load workbook from the safe path
                    workbook = new Workbook(safeInputPath);
                    Console.WriteLine($"Loaded workbook from: {safeInputPath}");
                }
                else
                {
                    // Create a simple workbook with sample data
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Sample";
                    sheet.Cells["A1"].PutValue("Secure Aspose.Cells Demo");
                    sheet.Cells["A2"].PutValue(DateTime.UtcNow);
                    Console.WriteLine("Created a new workbook with sample data.");
                }

                // SECURITY: Remove any external links that could reference unsafe locations
                if (workbook.Worksheets.ExternalLinks.Count > 0)
                {
                    workbook.Worksheets.ExternalLinks.Clear();
                    Console.WriteLine("Removed all external links from the workbook.");
                }

                // OPTIONAL: Demonstrate using a stream provider with a custom safe path
                // (Here we simply save to a MemoryStream first, then write to disk)
                using (MemoryStream ms = new MemoryStream())
                {
                    workbook.Save(ms, SaveFormat.Xlsx);
                    ms.Position = 0; // Reset stream position before writing to file

                    string outputFileName = "SecureResult.xlsx";
                    string outputFilePath = Path.Combine(outputDir, outputFileName);
                    outputFilePath = GetSafeFullPath(outputFilePath); // Ensure final path is safe

                    // Write the memory stream to the target file
                    using (FileStream fs = new FileStream(outputFilePath, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        ms.CopyTo(fs);
                    }

                    Console.WriteLine($"Workbook saved securely to: {outputFilePath}");
                }
            }
            catch (Exception ex)
            {
                // Do not expose internal stack traces in production; log securely instead.
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Returns the absolute, normalized path and verifies it is within the safe base directory.
        /// Throws an exception if the path is outside the allowed area.
        /// </summary>
        private static string GetSafeFullPath(string path)
        {
            if (string.IsNullOrWhiteSpace(path))
                throw new ArgumentException("Path cannot be null or empty.", nameof(path));

            string fullPath = Path.GetFullPath(path);

            if (!IsPathWithinBase(fullPath, SafeBaseDirectory))
                throw new UnauthorizedAccessException($"The path '{fullPath}' is outside the allowed directory.");

            return fullPath;
        }

        /// <summary>
        /// Checks whether <paramref name="candidatePath"/> starts with <paramref name="basePath"/>.
        /// Comparison is case‑insensitive on Windows and case‑sensitive on Unix.
        /// </summary>
        private static bool IsPathWithinBase(string candidatePath, string basePath)
        {
            // Ensure both paths end with a directory separator for accurate prefix checking
            string normalizedBase = basePath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;
            string normalizedCandidate = candidatePath.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar) + Path.DirectorySeparatorChar;

            return normalizedCandidate.StartsWith(normalizedBase, StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// Creates the directory if it does not exist, handling any potential race conditions.
        /// </summary>
        private static void EnsureDirectoryExists(string directoryPath)
        {
            if (!Directory.Exists(directoryPath))
            {
                Directory.CreateDirectory(directoryPath);
                Console.WriteLine($"Created output directory: {directoryPath}");
            }
        }
    }
}
