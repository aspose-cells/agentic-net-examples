// Title: How to format a Gregorian DateTime as a Japanese era string using Aspose.Cells in C#
// Common Searches: C# convert Gregorian DateTime to Japanese era format with Aspose.Cells without saving workbook | Aspose.Cells custom number format for Japanese era (ggge) in C# | Retrieve Japanese era date string like 令和3年5月12日 from DateTime using Aspose.Cells | Apply Japanese locale number format to an in‑memory Excel cell with Aspose.Cells | Display Japanese era dates in an Aspose.Cells worksheet programmatically
// Tags: Aspose.Cells Japanese era custom format | C# in‑memory workbook date formatting | ja-JP locale ggge number format | Excel cell style for era display | Gregorian to Japanese era conversion using Aspose

using System;
using Aspose.Cells;

namespace JapaneseEraDateFormatter
{
    // The example shows a C# method that creates an in‑memory Aspose.Cells workbook, writes a Gregorian DateTime to a cell, applies a custom number format using the Japanese locale ([$-ja-JP]ggge"年"m"月"d"日"), reads the formatted value via Cell.StringValue, disposes the workbook, and returns the Japanese era representation such as “令和3年5月12日”.
    class Program
    {
        /// <param name="date">Gregorian date to convert.</param>
        /// <returns>Formatted Japanese era date string (e.g., "令和3年5月12日").</returns>
        static string ToJapaneseEraString(DateTime date)
        {
            // Create a new workbook (in memory, no file I/O required)
            Workbook workbook = new Workbook();

            // Access the first worksheet and its cells collection
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Put the Gregorian date into cell A1
            Cell cell = cells["A1"];
            cell.PutValue(date);

            // Create a style with a custom number format for Japanese era.
            // The format string uses the locale identifier for Japanese (ja-JP) and the era pattern "ggge".
            // Example format: 令和3年5月12日
            Style eraStyle = workbook.CreateStyle();
            eraStyle.Custom = "[$-ja-JP]ggge\"年\"m\"月\"d\"日\"";

            // Apply the style to the cell
            cell.SetStyle(eraStyle);

            // Retrieve the formatted string as Excel would display it.
            // StringValue returns the formatted representation based on the cell's style.
            string formatted = cell.StringValue;

            // Clean up (optional, as .NET GC will handle it)
            workbook.Dispose();

            return formatted;
        }

        static void Main(string[] args)
        {
            // Example dates
            DateTime[] dates = new DateTime[]
            {
                new DateTime(2021, 5, 12),   // Reiwa 3
                new DateTime(1995, 12, 31), // Heisei 7
                new DateTime(1989, 1, 8),   // Showa 64 (last day of Showa)
                new DateTime(1989, 1, 9),   // Heisei 1 (first day of Heisei)
                new DateTime(1926, 12, 24)  // Showa 1 (first day of Showa)
            };

            Console.WriteLine("Gregorian Date -> Japanese Era Format");
            Console.WriteLine("--------------------------------------");

            foreach (var dt in dates)
            {
                string eraString = ToJapaneseEraString(dt);
                Console.WriteLine($"{dt:yyyy-MM-dd} -> {eraString}");
            }

            // Keep console window open when run outside of IDE
            Console.WriteLine("\nPress any key to exit...");
            Console.ReadKey();
        }
    }
}
