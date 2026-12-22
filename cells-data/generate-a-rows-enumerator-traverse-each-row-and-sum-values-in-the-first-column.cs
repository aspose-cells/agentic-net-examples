using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Load workbook using the provided load rule
            Workbook workbook = LoadWorkbook("input.xlsx");

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            double sum = 0;

            // Enumerate each row in the worksheet
            foreach (Row row in cells.Rows)
            {
                // Get the cell in the first column (index 0)
                Cell cell = row[0];

                // Add numeric values to the sum
                if (cell.Type == CellValueType.IsNumeric)
                {
                    sum += cell.DoubleValue;
                }
            }

            Console.WriteLine($"Sum of first column: {sum}");

            // Save workbook using the provided save rule
            SaveWorkbook(workbook, "output.xlsx");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }

    // Loads a workbook from the specified path. If the file does not exist, creates a new empty workbook.
    static Workbook LoadWorkbook(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                return new Workbook(path);
            }
            else
            {
                Console.WriteLine($"File '{path}' not found. Creating a new workbook.");
                return CreateWorkbook();
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Failed to load workbook: {ex.Message}");
            // Return an empty workbook to allow continuation
            return CreateWorkbook();
        }
    }

    // Saves the workbook to the specified path, creating directories if needed.
    static void SaveWorkbook(Workbook wb, string path)
    {
        try
        {
            string directory = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }
            wb.Save(path);
            Console.WriteLine($"Workbook saved to '{path}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }

    // Creates a new empty workbook with a single worksheet.
    static Workbook CreateWorkbook()
    {
        Workbook wb = new Workbook();
        // Ensure at least one worksheet exists
        if (wb.Worksheets.Count == 0)
        {
            wb.Worksheets.Add();
        }
        return wb;
    }
}