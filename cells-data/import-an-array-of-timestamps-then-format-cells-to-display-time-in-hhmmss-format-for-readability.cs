// Title: Import a DateTime[] into an Excel worksheet and display only the time (HH:mm:ss) with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells import DateTime array into Excel column | how to show only time hh:mm:ss in Excel cells using Aspose.Cells | apply custom time style to a range of cells Aspose.Cells .NET | format imported timestamps as HH:mm:ss and save workbook with Aspose.Cells | create and apply StyleFlag for time format in Aspose.Cells C# example
// Tags: import datetime array Aspose.Cells | custom time format hh:mm:ss style | style range cells for time format Aspose.Cells | save workbook with formatted timestamps | create style with custom format Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, imports a DateTime[] into column A, defines a style with the custom format "hh:mm:ss", applies this style to the entire range of timestamps, and saves the workbook as TimestampsFormatted.xlsx.
class Program
{
    static void Main()
    {
        // 1. Prepare an array of timestamps
        DateTime[] timestamps = new DateTime[]
        {
            new DateTime(2023, 1, 1, 8, 30, 15),
            new DateTime(2023, 1, 1, 12, 45, 0),
            new DateTime(2023, 1, 1, 16, 5, 30),
            new DateTime(2023, 1, 1, 23, 59, 59)
        };

        // 2. Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // 3. Import timestamps into column A (zero‑based index)
        for (int i = 0; i < timestamps.Length; i++)
        {
            sheet.Cells[i, 0].PutValue(timestamps[i]); // native Excel datetime
        }

        // 4. Define a style that displays only the time part (HH:mm:ss)
        Style timeStyle = workbook.CreateStyle();
        timeStyle.Custom = "hh:mm:ss";

        // 5. Apply the style to the range that holds the timestamps
        try
        {
            // Create a range covering the inserted timestamps (rows 0‑N‑1, column A)
            Aspose.Cells.Range range = sheet.Cells.CreateRange(0, 0, timestamps.Length, 1);

            // Apply the style to the entire range
            StyleFlag flag = new StyleFlag { All = true };
            range.ApplyStyle(timeStyle, flag);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error applying style: {ex.Message}");
        }

        // 6. Save the workbook
        string outputPath = "TimestampsFormatted.xlsx";
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
