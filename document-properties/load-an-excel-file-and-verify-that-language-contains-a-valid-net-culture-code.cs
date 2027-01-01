using System;
using System.Globalization;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Path to the Excel file
        string filePath = @"C:\Path\To\Your\File.xlsx";

        // Load the workbook using Aspose.Cells
        Workbook workbook = new Workbook(filePath);

        // Assume the first worksheet contains the data
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // Find the cell that contains the header "Language"
        // and read the value from the cell right next to it (same row, next column)
        string languageCode = null;
        for (int row = 0; row < cells.MaxDataRow + 1; row++)
        {
            Cell headerCell = cells[row, 0]; // check first column for header
            if (headerCell != null && headerCell.Type == CellValueType.IsString &&
                string.Equals(headerCell.StringValue.Trim(), "Language", StringComparison.OrdinalIgnoreCase))
            {
                Cell valueCell = cells[row, 1]; // adjacent cell with the language code
                if (valueCell != null && valueCell.Type == CellValueType.IsString)
                {
                    languageCode = valueCell.StringValue.Trim();
                }
                break;
            }
        }

        if (string.IsNullOrEmpty(languageCode))
        {
            Console.WriteLine("Language code not found in the worksheet.");
            return;
        }

        // Verify that the language code is a valid .NET culture identifier
        try
        {
            CultureInfo culture = new CultureInfo(languageCode);
            Console.WriteLine($"'{languageCode}' is a valid .NET culture: {culture.DisplayName}");
        }
        catch (CultureNotFoundException)
        {
            Console.WriteLine($"'{languageCode}' is NOT a valid .NET culture identifier.");
        }
    }
}