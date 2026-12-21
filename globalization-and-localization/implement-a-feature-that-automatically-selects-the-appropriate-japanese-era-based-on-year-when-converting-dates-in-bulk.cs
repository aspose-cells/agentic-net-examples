// Title: Bulk convert Excel DateTime cells to Japanese era strings using Aspose.Cells for .NET
// Common Searches: how to replace DateTime values with Japanese era format in an Excel workbook using Aspose.Cells C# | C# code to iterate through all cells in a workbook and convert dates to era notation | Aspose.Cells example for mapping Gregorian dates to Meiji‑Reiwa eras in bulk | automatically select Japanese era based on year when processing Excel files in .NET | convert multiple Excel worksheets dates to Japanese era strings programmatically
// Tags: Aspose.Cells Japanese era conversion | bulk Excel date to era transformation | C# JapaneseCalendar Excel processing | replace DateTime cells with era strings | Excel workbook Japanese era formatting

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Aspose.Cells;

namespace JapaneseEraBulkConverter
{
    // The sample loads an input.xlsx workbook with Aspose.Cells, walks through every worksheet and cell, detects DateTime values, uses .NET's JapaneseCalendar to determine the correct era (Meiji to Reiwa) and formats the date as a Japanese era string, replaces the original cell value, and saves the modified workbook as output.xlsx, falling back to a Gregorian format for dates earlier than the Meiji era.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: '{inputPath}'. Please ensure the file exists.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Check if the cell contains a DateTime value
                            if (cell.Type == CellValueType.IsDateTime)
                            {
                                DateTime dt = cell.DateTimeValue;
                                string eraString = ConvertToJapaneseEra(dt);
                                cell.PutValue(eraString);
                            }
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Conversion completed. Output saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="date">The Gregorian date to convert.</param>
        /// <returns>A string representing the date in Japanese era format.</returns>
        private static string ConvertToJapaneseEra(DateTime date)
        {
            // JapaneseCalendar provides era information
            JapaneseCalendar jc = new JapaneseCalendar();

            int eraNumber = jc.GetEra(date);
            int yearOfEra = jc.GetYear(date);

            var eraNames = new Dictionary<int, string>
            {
                { 1, "明治" },
                { 2, "大正" },
                { 3, "昭和" },
                { 4, "平成" },
                { 5, "令和" }
            };

            // If the era is not recognized (e.g., dates before Meiji), fall back to Gregorian format
            if (!eraNames.TryGetValue(eraNumber, out string eraName))
            {
                return date.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
            }

            // Build the Japanese era string
            return $"{eraName}{yearOfEra}年{date.Month}月{date.Day}日";
        }
    }
}
