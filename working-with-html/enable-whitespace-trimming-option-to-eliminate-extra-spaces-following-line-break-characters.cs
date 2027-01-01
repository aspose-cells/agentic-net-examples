// Title: How to trim trailing whitespace from CSV cells when loading into an Aspose.Cells workbook in C#
// Common Searches: C# Aspose.Cells load CSV and remove trailing spaces from cells | Trim whitespace after line breaks using TxtLoadOptions in Aspose.Cells | Remove extra spaces from string cells after importing CSV with Aspose.Cells | Aspose.Cells CSV import whitespace cleanup example in C# | How to automatically trim trailing spaces when converting CSV to XLSX with Aspose.Cells
// Tags: Aspose.Cells CSV whitespace trimming | TxtLoadOptions remove trailing spaces | C# trim string cells Aspose.Cells | CSV to XLSX whitespace cleanup Aspose.Cells | cell string value trim end Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample creates a temporary CSV file, loads it into an Aspose.Cells Workbook using TxtLoadOptions for CSV, iterates over all string cells to trim trailing spaces with String.TrimEnd, prints the cleaned values, saves the workbook as an XLSX file, and finally deletes the temporary CSV file.
class Program
{
    static void Main()
    {
        string csvContent = "Name,Age\r\nJohn,30   \r\nAlice,25    \r\nBob,40  \r\n";
        string inputPath = "input.csv";
        string outputPath = "output.xlsx";

        try
        {
            // Write the CSV content to disk.
            File.WriteAllText(inputPath, csvContent);
            Console.WriteLine($"Created sample CSV file: {Path.GetFullPath(inputPath)}");

            // Configure load options for CSV format.
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv);

            // Ensure the input file exists before loading.
            if (!File.Exists(inputPath))
                throw new FileNotFoundException("Input CSV file not found.", inputPath);

            // Load the workbook using the configured options.
            Workbook workbook = new Workbook(inputPath, loadOptions);
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Manually trim trailing spaces from string cells.
            TrimTrailingSpaces(cells);

            // Display the loaded values after trimming.
            Console.WriteLine("\nLoaded cell values after trimming trailing spaces:");
            for (int row = 0; row <= cells.MaxDataRow; row++)
            {
                for (int col = 0; col <= cells.MaxDataColumn; col++)
                {
                    Console.Write($"{cells[row, col].StringValue}\t");
                }
                Console.WriteLine();
            }

            // Save the workbook to an XLSX file.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
        finally
        {
            // Clean up the temporary CSV file (optional).
            if (File.Exists(inputPath))
            {
                try { File.Delete(inputPath); } catch { /* ignore cleanup errors */ }
            }
        }
    }

    // Trims trailing spaces from all string cells in the given Cells collection.
    private static void TrimTrailingSpaces(Cells cells)
    {
        for (int row = 0; row <= cells.MaxDataRow; row++)
        {
            for (int col = 0; col <= cells.MaxDataColumn; col++)
            {
                Cell cell = cells[row, col];
                if (cell.Type == CellValueType.IsString)
                {
                    string trimmed = cell.StringValue.TrimEnd();
                    if (trimmed != cell.StringValue)
                    {
                        cell.PutValue(trimmed);
                    }
                }
            }
        }
    }
}
