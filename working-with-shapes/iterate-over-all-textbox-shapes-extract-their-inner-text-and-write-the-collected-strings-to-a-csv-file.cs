using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace TextBoxExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   TextBoxExtractor.exe <inputExcelPath> <outputCsvPath>
        /// If arguments are omitted, defaults to "input.xlsx" and "output.csv" in the current directory.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.csv";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                List<string> collectedTexts = new List<string>();

                // Iterate through all worksheets
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    // Iterate through all TextBox shapes in the current worksheet
                    foreach (TextBox textBox in worksheet.TextBoxes)
                    {
                        // TextBox.Text may be null; treat null as empty string
                        string txt = textBox.Text ?? string.Empty;
                        collectedTexts.Add(txt);
                    }
                }

                // Write collected strings to CSV
                using (StreamWriter writer = new StreamWriter(outputPath, false, new UTF8Encoding(false)))
                {
                    foreach (string line in collectedTexts)
                    {
                        // Escape double quotes by doubling them
                        string escaped = line.Replace("\"", "\"\"");

                        // If the field contains commas, quotes, or newlines, wrap it in quotes
                        bool mustQuote = escaped.Contains(",") || escaped.Contains("\"") ||
                                         escaped.Contains("\r") || escaped.Contains("\n");

                        if (mustQuote)
                        {
                            writer.WriteLine($"\"{escaped}\"");
                        }
                        else
                        {
                            writer.WriteLine(escaped);
                        }
                    }
                }

                Console.WriteLine($"Successfully extracted {collectedTexts.Count} text box(es) to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output full exception details; do not hide failures
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }
    }
}