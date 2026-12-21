// Title: Apply a custom number format to show percentages with one decimal place using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom number format to 0.0% for percentage values | How to display one decimal place percentages in an Excel file with Aspose.Cells | C# code to apply custom percentage style to cells using Aspose.Cells | Formatting decimal values as percentages with one decimal using Aspose.Cells .NET | Create and apply a custom percentage format string in Aspose.Cells workbook
// Tags: custom percentage format Aspose.Cells | set cell style custom format C# | percentage one decimal place Excel .NET | apply custom number format to cells Aspose | format decimal as percentage Aspose.Cells | custom number format string 0.0% C#

using System;
using Aspose.Cells;

namespace CustomPercentageFormatDemo
{
    // The example creates a workbook, writes decimal values, defines a custom style with the format string "0.0%" to display percentages with one decimal place, applies the style to the cells, and saves the file as CustomPercentageFormat.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook.
                Workbook workbook = new Workbook();

                // Access the first worksheet.
                Worksheet worksheet = workbook.Worksheets[0];

                // Access the cells collection.
                Cells cells = worksheet.Cells;

                // Add a header.
                cells["A1"].PutValue("Value");

                // Add sample decimal values (e.g., 0.1234 = 12.34%).
                cells["A2"].PutValue(0.1234);
                cells["A3"].PutValue(0.5678);
                cells["A4"].PutValue(0.9);

                // Define a custom number format for percentages with one decimal place.
                // The format string "0.0%" displays one decimal place.
                Style percentStyle = workbook.CreateStyle();
                percentStyle.Custom = "0.0%";

                // Apply the custom style to the numeric cells.
                cells["A2"].SetStyle(percentStyle);
                cells["A3"].SetStyle(percentStyle);
                cells["A4"].SetStyle(percentStyle);

                // Save the workbook.
                string outputPath = "CustomPercentageFormat.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while applying the custom percentage format:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
