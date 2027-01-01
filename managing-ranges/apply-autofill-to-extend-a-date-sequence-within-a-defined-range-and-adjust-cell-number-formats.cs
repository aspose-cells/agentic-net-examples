// Title: How to autofill a date series and apply a custom date format to a range using Aspose.Cells for .NET
// Common Searches: asp.net autofill date series from A1 to A10 using Aspose.Cells | set mm/dd/yyyy number format for a cell range with Aspose.Cells C# | use AutoFillType.Series to extend dates in an Excel workbook via Aspose.Cells | apply StyleFlag to change only the number format in an Aspose.Cells worksheet | programmatically create a date range and format it in Excel with Aspose.Cells .NET
// Tags: AutoFill date series Aspose.Cells .NET | StyleFlag number format Aspose.Cells example | Create range and set custom date format Excel .NET | Aspose.Cells AutoFillType.Series usage | Excel date formatting with Aspose.Cells C#

using System;
using Aspose.Cells;

namespace AsposeCellsAutoFillDateSequence
{
    // The example creates a new workbook, writes a start date and the next day into cells A1 and A2, uses Aspose.Cells' AutoFill with AutoFillType.Series to extend the date series through A3:A10, then applies a custom "mm/dd/yyyy" number format to the entire A1:A10 range using a StyleFlag that targets only the number format, and finally saves the file as DateSequenceAutoFill.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output file path
            string outputPath = "DateSequenceAutoFill.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Initialize a date sequence in the source range (A1:A2)
                DateTime startDate = new DateTime(2023, 1, 1);
                cells["A1"].PutValue(startDate);
                cells["A2"].PutValue(startDate.AddDays(1));

                // Create source and target ranges
                Aspose.Cells.Range sourceRange = cells.CreateRange("A1:A2");
                Aspose.Cells.Range targetRange = cells.CreateRange("A3:A10");

                // Apply autofill using the Series type to continue the date pattern
                sourceRange.AutoFill(targetRange, AutoFillType.Series);

                // Combine source and target into a single range for formatting (A1:A10)
                Aspose.Cells.Range fullRange = cells.CreateRange("A1:A10");

                // Set the number format to a standard date format (mm/dd/yyyy)
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "mm/dd/yyyy";
                StyleFlag styleFlag = new StyleFlag
                {
                    NumberFormat = true // Apply only the number format part of the style
                };
                fullRange.ApplyStyle(dateStyle, styleFlag);

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Date sequence has been autofilled from A1:A2 to A3:A10 and formatted as 'mm/dd/yyyy'.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
