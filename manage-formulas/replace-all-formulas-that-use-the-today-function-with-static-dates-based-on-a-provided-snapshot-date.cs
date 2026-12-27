using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace ReplaceTodayWithStaticDate
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        ///   1. Input workbook path (e.g., input.xlsx)
        ///   2. Output workbook path (e.g., output.xlsx)
        ///   3. Snapshot date in ISO format (yyyy-MM-dd) – the date that will replace TODAY()
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: ReplaceTodayWithStaticDate <input.xlsx> <output.xlsx> <snapshotDate(yyyy-MM-dd)>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string snapshotDateString = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            if (!DateTime.TryParseExact(snapshotDateString, "yyyy-MM-dd", null, System.Globalization.DateTimeStyles.None, out DateTime snapshotDate))
            {
                Console.WriteLine($"Error: Snapshot date \"{snapshotDateString}\" is not in the required format yyyy-MM-dd.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Regular expression to find TODAY() (case‑insensitive, allowing spaces)
                Regex todayRegex = new Regex(@"TODAY\s*\(\s*\)", RegexOptions.IgnoreCase);

                // Replacement string using the DATE(year, month, day) function – this is a static date formula
                string dateReplacement = $"DATE({snapshotDate.Year},{snapshotDate.Month},{snapshotDate.Day})";

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to avoid iterating over the entire possible grid
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            if (cell.IsFormula && !string.IsNullOrEmpty(cell.Formula))
                            {
                                // Check if the formula contains TODAY()
                                if (todayRegex.IsMatch(cell.Formula))
                                {
                                    // Replace all occurrences of TODAY() with the static DATE(...)
                                    string newFormula = todayRegex.Replace(cell.Formula, dateReplacement);

                                    // Update the cell's formula
                                    cell.Formula = newFormula;

                                    Console.WriteLine($"Updated cell {sheet.Name}!{cell.Name}: \"{cell.Formula}\"");
                                }
                            }
                        }
                    }
                }

                // Recalculate all formulas so that the replaced DATE(...) functions are evaluated
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}