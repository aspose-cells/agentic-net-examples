// Title: Apply a custom 24‑hour time format (hh:mm:ss) to an Excel cell with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set cell number format to hh:mm:ss | How to display time in 24‑hour format in Excel using Aspose.Cells | C# Aspose.Cells custom number format for DateTime values | Apply only number format style flag to a cell in Aspose.Cells | Save workbook with time formatted as hh:mm:ss using Aspose.Cells .NET
// Tags: Aspose.Cells custom time number format | C# set cell style number format Aspose.Cells | StyleFlag NumberFormat usage Aspose.Cells | Save workbook Xlsx format Aspose.Cells | format DateTime cell Aspose.Cells .NET

using System;
using Aspose.Cells;

// The example creates a new workbook, writes the current system time to cell A1, defines a style with the custom number format "hh:mm:ss", applies only the number‑format part to the cell using a StyleFlag, and saves the workbook as CustomTimeFormat.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Put a DateTime value into cell A1 (current time)
            Cell timeCell = cells["A1"];
            timeCell.PutValue(DateTime.Now);

            // Create a style with the custom number format "hh:mm:ss"
            Style timeStyle = workbook.CreateStyle();
            timeStyle.Custom = "hh:mm:ss";

            // Apply the style to the cell (only number format part)
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true;
            timeCell.SetStyle(timeStyle, flag);

            // Save the workbook to a file
            string outputFile = "CustomTimeFormat.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to \"{outputFile}\" with custom time format applied to A1.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
