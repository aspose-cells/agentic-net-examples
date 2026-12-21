// Title: C# example: Infer main topic from worksheet data and set Excel workbook Subject built‑in property with Aspose.Cells
// Common Searches: C# Aspose.Cells infer most frequent word in worksheet and set Subject property | How to automatically generate Excel Subject metadata from cell values using Aspose.Cells | Update built‑in document properties of an Excel file based on worksheet content in .NET | Programmatically set Excel file Subject property after analyzing data with Aspose.Cells | Sample code to create Subject property from worksheet text frequency in C#
// Tags: infer worksheet main topic Aspose.Cells | set built‑in Subject property Excel C# | analyze cell text frequency Aspose.Cells | auto‑generate Excel metadata from data C# | update document properties programmatically Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Properties;

namespace UpdateSubjectProperty
{
    // The sample loads an Excel workbook (or creates a demo one), scans all textual cells in the first worksheet to find the most frequent non‑stop word, capitalizes it, assigns it to the workbook's built‑in Subject property, and saves the updated file.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments.
        /// args[0] – path to the input Excel file (if omitted a sample workbook is created).
        /// args[1] – path where the updated workbook will be saved (if omitted the input file is overwritten or a default name is used).
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Determine input and output file paths
                string inputPath = args.Length > 0 ? args[0] : string.Empty;
                string outputPath = args.Length > 1 ? args[1] : string.Empty;

                Workbook workbook;
                if (!string.IsNullOrWhiteSpace(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied – creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                    // If no explicit output path, use a default name in the current folder
                    if (string.IsNullOrWhiteSpace(outputPath))
                        outputPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleWithSubject.xlsx");
                }

                // Analyze worksheet content to infer a main topic
                string inferredSubject = InferMainTopic(workbook);
                Console.WriteLine($"Inferred main topic: \"{inferredSubject}\"");

                // Update the built‑in Subject property
                BuiltInDocumentPropertyCollection builtInProps = workbook.BuiltInDocumentProperties;
                builtInProps.Subject = inferredSubject;
                Console.WriteLine($"Built‑in Subject property set to: \"{builtInProps.Subject}\"");

                // Determine final output path
                if (string.IsNullOrWhiteSpace(outputPath))
                {
                    // Overwrite the original file if it existed, otherwise use a default name
                    outputPath = !string.IsNullOrWhiteSpace(inputPath) ? inputPath :
                                 Path.Combine(Directory.GetCurrentDirectory(), "UpdatedWorkbook.xlsx");
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while updating the Subject property:");
                Console.Error.WriteLine(ex.ToString());
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data for demonstration purposes.
        /// </summary>
        /// <returns>A new <see cref="Workbook"/> instance containing sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Sample header row
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Year");
            cells["C1"].PutValue("Amount");

            // Sample data rows
            string[,] data = new string[,]
            {
                { "Fruit", "2020", "50" },
                { "Fruit", "2021", "70" },
                { "Vegetable", "2020", "30" },
                { "Vegetable", "2021", "45" },
                { "Grain", "2020", "20" },
                { "Grain", "2021", "25" }
            };

            for (int r = 0; r < data.GetLength(0); r++)
            {
                for (int c = 0; c < data.GetLength(1); c++)
                {
                    cells[r + 2, c].PutValue(data[r, c]);
                }
            }

            return wb;
        }

        /// <summary>
        /// Analyzes all textual content in the first worksheet and returns the most frequent word.
        /// Simple stop‑word filtering is applied to avoid common words like "the", "and", etc.
        /// </summary>
        /// <param name="workbook">The workbook to analyze.</param>
        /// <returns>A string representing the inferred main topic.</returns>
        private static string InferMainTopic(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            Worksheet ws = workbook.Worksheets[0];
            Cells cells = ws.Cells;

            // Prepare a frequency dictionary (case‑insensitive)
            Dictionary<string, int> wordFreq = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            // Very small stop‑word list – can be expanded as needed
            HashSet<string> stopWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "the","and","or","of","in","to","a","an","for","on","by","with","at","from"
            };

            // Iterate over the used range only
            int maxRow = cells.MaxDataRow;
            int maxCol = cells.MaxDataColumn;

            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    if (cell == null) continue;

                    string text = cell.StringValue?.Trim();
                    if (string.IsNullOrEmpty(text)) continue;

                    // Split on whitespace and punctuation
                    string[] tokens = text.Split(new char[] { ' ', '\t', '\r', '\n', ',', ';', '.', ':', '-', '_' },
                                                StringSplitOptions.RemoveEmptyEntries);

                    foreach (string token in tokens)
                    {
                        string word = token.Trim();
                        if (string.IsNullOrEmpty(word)) continue;
                        if (stopWords.Contains(word)) continue;

                        if (wordFreq.ContainsKey(word))
                            wordFreq[word]++;
                        else
                            wordFreq[word] = 1;
                    }
                }
            }

            // Determine the most frequent word
            string topWord = null;
            int topCount = 0;
            foreach (var kvp in wordFreq)
            {
                if (kvp.Value > topCount)
                {
                    topWord = kvp.Key;
                    topCount = kvp.Value;
                }
            }

            // Fallback if no suitable word was found
            if (string.IsNullOrEmpty(topWord))
                topWord = "Untitled";

            // Capitalize first letter for a nicer Subject value
            return char.ToUpper(topWord[0]) + topWord.Substring(1);
        }
    }
}
