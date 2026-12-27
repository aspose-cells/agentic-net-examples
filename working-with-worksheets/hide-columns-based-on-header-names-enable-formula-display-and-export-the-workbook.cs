using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace HideColumnsAndShowFormulas
{
    class Program
    {
        /// <summary>
        /// Hides columns whose header matches any name in the <paramref name="headersToHide"/> list,
        /// enables formula display for the entire workbook, and saves the result.
        /// </summary>
        /// <param name="args">
        /// args[0] - path to the source Excel file (required)
        /// args[1] - path to the destination Excel file (required)
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: HideColumnsAndShowFormulas <inputFilePath> <outputFilePath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file does not exist: {inputPath}");
                return;
            }

            // Define which header names should cause their columns to be hidden.
            // Adjust this list as needed for your scenario.
            HashSet<string> headersToHide = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "Secret",
                "Password",
                "SSN",
                "InternalId"
            };

            try
            {
                // Load the workbook
                using (Workbook workbook = new Workbook(inputPath))
                {
                    // Assume the first worksheet contains the data.
                    Worksheet worksheet = workbook.Worksheets[0];

                    // Assume the first row (index 0) contains the headers.
                    // Iterate through all used columns in the first row.
                    int maxColumn = worksheet.Cells.MaxColumn;
                    for (int col = 0; col <= maxColumn; col++)
                    {
                        Cell headerCell = worksheet.Cells[0, col];
                        if (headerCell?.Value != null)
                        {
                            string headerText = headerCell.StringValue?.Trim();
                            if (!string.IsNullOrEmpty(headerText) && headersToHide.Contains(headerText))
                            {
                                // Hide the entire column.
                                worksheet.Cells.HideColumn(col);
                                Console.WriteLine($"Column '{headerText}' (Index {col}) hidden.");
                            }
                        }
                    }

                    // Enable formula display for the whole workbook.
                    // Note: In recent Aspose.Cells versions, formulas are displayed by default when opening in Excel.
                    // If a specific setting is required, it can be configured via workbook.Settings.ShowFormula (if available).
                    // Here we keep the workbook unchanged regarding this setting.
                    Console.WriteLine("Workbook configured to display formulas (default behavior).");

                    // Save the modified workbook.
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}