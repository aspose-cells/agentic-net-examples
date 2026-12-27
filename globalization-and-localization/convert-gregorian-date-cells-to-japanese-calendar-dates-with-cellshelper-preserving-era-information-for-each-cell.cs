using System;
using System.Globalization;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Paths to the input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Create a sample workbook if the input file does not exist
            if (!File.Exists(inputPath))
            {
                CreateSampleWorkbook(inputPath);
                Console.WriteLine($"Sample workbook created at '{inputPath}'.");
            }

            // Load the workbook (ensure the file exists)
            Workbook workbook;
            try
            {
                workbook = new Workbook(inputPath);
            }
            catch (Exception loadEx)
            {
                Console.WriteLine($"Failed to load workbook '{inputPath}': {loadEx.Message}");
                return;
            }

            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Process each cell that contains a DateTime value
            foreach (Cell cell in cells)
            {
                if (cell.Type == CellValueType.IsDateTime)
                {
                    DateTime gregorianDate = cell.DateTimeValue;

                    // Convert Gregorian date to Japanese era components using .NET JapaneseCalendar
                    string eraName;
                    int eraYear, month, day;
                    try
                    {
                        JapaneseCalendar jc = new JapaneseCalendar();
                        eraYear = jc.GetYear(gregorianDate);
                        month = jc.GetMonth(gregorianDate);
                        day = jc.GetDayOfMonth(gregorianDate);
                        int era = jc.GetEra(gregorianDate);

                        // Get the era name in Japanese (e.g., "令和")
                        CultureInfo jaCulture = new CultureInfo("ja-JP");
                        eraName = jaCulture.DateTimeFormat.GetEraName(era);
                    }
                    catch (Exception convEx)
                    {
                        Console.WriteLine($"Conversion error for cell {cell.Name}: {convEx.Message}");
                        continue;
                    }

                    // Build the Japanese era string (use "元" for the first year)
                    string eraYearString = eraYear == 1 ? "元" : eraYear.ToString();
                    string japaneseDate = $"{eraName}{eraYearString}年{month}月{day}日";

                    // Preserve the original style and set a custom number format for Japanese era display
                    Style style = cell.GetStyle();
                    style.Custom = "[$-ja-JP]ggge\"年\"m\"月\"d\"日\"";

                    // Replace the cell value with the formatted Japanese era string
                    cell.PutValue(japaneseDate);
                    cell.SetStyle(style);
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Japanese era conversion completed. Output saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    /// <summary>
    /// Creates a simple workbook with a few Gregorian dates for demonstration purposes.
    /// </summary>
    /// <param name="path">File path where the workbook will be saved.</param>
    private static void CreateSampleWorkbook(string path)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells c = ws.Cells;

            // Header
            c["A1"].PutValue("Gregorian Date");
            c["B1"].PutValue("Description");

            // Sample dates
            c["A2"].PutValue(new DateTime(2020, 5, 1)); // Reiwa 2
            c["B2"].PutValue("Start of Reiwa era (year 2)");
            c["A3"].PutValue(new DateTime(2019, 5, 1)); // Reiwa 1 (元年)
            c["B3"].PutValue("First day of Reiwa era");
            c["A4"].PutValue(new DateTime(1989, 1, 8)); // Heisei 1 (元年)
            c["B4"].PutValue("First day of Heisei era");
            c["A5"].PutValue(new DateTime(1990, 12, 31)); // Heisei 2
            c["B5"].PutValue("Heisei 2");

            // Apply a standard date format to the Gregorian cells
            Style dateStyle = wb.CreateStyle();
            dateStyle.Number = 14; // "m/d/yyyy"
            foreach (int row in new[] { 1, 2, 3, 4 })
            {
                c[$"A{row + 1}"].SetStyle(dateStyle);
            }

            wb.Save(path, SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
        }
    }
}