// Title: C# console application to hide selected columns in an ODS workbook and export it to XLSX using Aspose.Cells
// Common Searches: c# hide specific columns in an ODS file with Aspose.Cells | aspose.cells hide multiple columns by index before converting ODS to XLSX | command line tool to load ODS, hide columns, and save as XLSX in C# | how to use Worksheet.Cells.Columns.IsHidden property in Aspose.Cells C# | parse comma‑separated column indexes for Aspose.Cells column hiding
// Tags: hide columns ODS Aspose.Cells | ODS to XLSX conversion Aspose.Cells C# | Worksheet.Cells.Columns.IsHidden usage | command line argument parsing Aspose.Cells | column index validation Aspose.Cells | save workbook as Xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace OdsColumnHider
{
    // A C# console program that loads an ODS workbook with Aspose.Cells, optionally hides a set of zero‑based columns on the first worksheet using the Columns.IsHidden property, validates column indexes, parses command‑line arguments, and saves the modified workbook as an XLSX file.
    class Program
    {
        /// <param name="worksheet">The worksheet whose columns will be hidden.</param>
        /// <param name="columnIndexes">Zero‑based column indexes to hide.</param>
        private static void HideColumns(Worksheet worksheet, int[] columnIndexes)
        {
            if (worksheet == null) throw new ArgumentNullException(nameof(worksheet));
            if (columnIndexes == null) return;

            foreach (int colIdx in columnIndexes)
            {
                // Validate column index against the worksheet's column count
                if (colIdx < 0 || colIdx >= worksheet.Cells.MaxColumn + 1)
                {
                    Console.WriteLine($"Warning: Column index {colIdx} is out of range and will be ignored.");
                    continue;
                }

                try
                {
                    // Hide the column using the ColumnCollection (use IsHidden property)
                    worksheet.Cells.Columns[colIdx].IsHidden = true;
                    Console.WriteLine($"Column {colIdx} hidden.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error hiding column {colIdx}: {ex.Message}");
                }
            }
        }

        static void Main(string[] args)
        {
            // Expected arguments:
            // 0 - input ODS file path
            // 1 - output XLSX file path
            // 2 - comma‑separated list of zero‑based column indexes to hide (optional)
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: OdsColumnHider <input.ods> <output.xlsx> [col1,col2,...]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            int[] columnsToHide = null;

            if (args.Length >= 3 && !string.IsNullOrWhiteSpace(args[2]))
            {
                try
                {
                    string[] parts = args[2].Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries);
                    columnsToHide = Array.ConvertAll(parts, p => int.Parse(p.Trim()));
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error parsing column indexes: {ex.Message}");
                    return;
                }
            }

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the ODS workbook
                Console.WriteLine($"Loading ODS workbook from \"{inputPath}\"...");
                Workbook workbook = new Workbook(inputPath);

                // Operate on the first worksheet (you can modify this to target a specific sheet)
                Worksheet sheet = workbook.Worksheets[0];
                Console.WriteLine($"Workbook loaded. Worksheet name: \"{sheet.Name}\"");

                // Hide the requested columns
                if (columnsToHide != null && columnsToHide.Length > 0)
                {
                    HideColumns(sheet, columnsToHide);
                }
                else
                {
                    Console.WriteLine("No columns specified for hiding.");
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook as XLSX
                Console.WriteLine($"Saving modified workbook as XLSX to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Save completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
