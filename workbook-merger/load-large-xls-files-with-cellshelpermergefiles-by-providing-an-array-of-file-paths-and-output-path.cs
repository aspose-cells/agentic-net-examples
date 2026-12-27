using System;
using System.IO;
using Aspose.Cells;

namespace MergeXlsFiles
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Expected arguments:
        ///   MergeXlsFiles.exe input1.xls input2.xls ... inputN.xls output.xls
        /// The last argument is treated as the output file path, all preceding arguments are source files.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: MergeXlsFiles.exe <source1.xls> <source2.xls> ... <sourceN.xls> <output.xls>");
                return;
            }

            // The last argument is the output file; the rest are source files
            string outputPath = args[args.Length - 1];
            string[] sourcePaths = new string[args.Length - 1];
            Array.Copy(args, sourcePaths, args.Length - 1);

            // Verify that each source file exists
            bool allExist = true;
            foreach (string src in sourcePaths)
            {
                if (!File.Exists(src))
                {
                    Console.WriteLine($"Error: Source file not found -> {src}");
                    allExist = false;
                }
            }

            if (!allExist)
            {
                Console.WriteLine("One or more source files are missing. Aborting merge operation.");
                return;
            }

            // Ensure the directory for the output file exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine($"Error creating output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Determine the format string from the output file extension (e.g., "xls", "xlsx")
                string format = Path.GetExtension(outputPath).TrimStart('.').ToLowerInvariant();
                if (string.IsNullOrEmpty(format))
                {
                    Console.WriteLine("Unable to determine output file format from extension.");
                    return;
                }

                // Merge the source workbooks into the destination workbook
                // CellsHelper.MergeFiles(sourceFiles, destFile, destFileFormat)
                CellsHelper.MergeFiles(sourcePaths, outputPath, format);

                Console.WriteLine($"Successfully merged {sourcePaths.Length} file(s) into '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during merging: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}