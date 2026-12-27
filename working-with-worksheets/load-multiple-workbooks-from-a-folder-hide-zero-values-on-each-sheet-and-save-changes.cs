using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace HideZeroValuesInWorkbooks
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   HideZeroValuesInWorkbooks.exe &lt;inputFolder&gt; [outputFolder]
        /// If &lt;outputFolder&gt; is omitted, each workbook will be overwritten in place.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Invalid arguments.");
                Console.WriteLine("Usage: HideZeroValuesInWorkbooks.exe <inputFolder> [outputFolder]");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args.Length == 2 ? args[1] : null;

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            if (outputFolder != null && !Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create output folder '{outputFolder}': {ex.Message}");
                    return;
                }
            }

            // Supported Excel file extensions
            string[] extensions = new[] { "*.xlsx", "*.xls", "*.xlsm", "*.xlsb", "*.csv", "*.ods" };
            var files = new List<string>();

            foreach (var ext in extensions)
            {
                files.AddRange(Directory.GetFiles(inputFolder, ext, SearchOption.TopDirectoryOnly));
            }

            if (files.Count == 0)
            {
                Console.WriteLine("No workbook files found in the specified folder.");
                return;
            }

            Console.WriteLine($"Found {files.Count} workbook(s). Processing...");

            foreach (var filePath in files)
            {
                try
                {
                    // Ensure the file exists before attempting to load it
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found: {filePath}");
                        continue;
                    }

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Hide zero values on each worksheet by applying a custom number format:
                    // Positive;Negative;;@  -> zero values are not displayed
                    Style zeroHideStyle = workbook.CreateStyle();
                    zeroHideStyle.Custom = "0;-0;;@";

                    StyleFlag styleFlag = new StyleFlag
                    {
                        NumberFormat = true
                    };

                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        sheet.Cells.ApplyStyle(zeroHideStyle, styleFlag);
                    }

                    // Determine where to save the modified workbook
                    string savePath;
                    if (outputFolder != null)
                    {
                        string fileName = Path.GetFileName(filePath);
                        savePath = Path.Combine(outputFolder, fileName);
                    }
                    else
                    {
                        // Overwrite the original file
                        savePath = filePath;
                    }

                    // Save the workbook preserving the original format
                    workbook.Save(savePath);
                    Console.WriteLine($"Processed and saved: {savePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}