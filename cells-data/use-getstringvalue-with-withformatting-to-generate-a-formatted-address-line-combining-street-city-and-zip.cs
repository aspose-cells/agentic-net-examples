using System;
using Aspose.Cells;

namespace AsposeCellsAddressExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            const string outputPath = "FormattedAddress.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample address data
            // A1: Street, B1: City, C1: Zip
            sheet.Cells["A1"].PutValue("123 Main St.");
            sheet.Cells["B1"].PutValue("Springfield");
            sheet.Cells["C1"].PutValue(12345); // Zip as a number to demonstrate formatting

            // Apply a custom number format to the Zip cell to keep leading zeros if needed
            Style zipStyle = sheet.Cells["C1"].GetStyle();
            zipStyle.Custom = "00000"; // Force 5‑digit zip code with leading zeros
            sheet.Cells["C1"].SetStyle(zipStyle);

            // -----------------------------------------------------------------
            // Use GetStringValue with formatting (DisplayString) to obtain the
            // formatted string representation of each cell.
            // -----------------------------------------------------------------
            // The CellValueFormatStrategy enum defines how the value is retrieved:
            //   - None            : raw value without any formatting
            //   - CellStyle       : formatted using the cell's style only
            //   - DisplayStyle    : formatted using the displayed style (includes
            //                       conditional formatting, etc.)
            //   - DisplayString   : formatted string as shown in Excel (takes column
            //                       width into account). This is the "WithFormatting"
            //                       mode required by the task.
            // -----------------------------------------------------------------
            string street = sheet.Cells["A1"].GetStringValue(CellValueFormatStrategy.DisplayString);
            string city   = sheet.Cells["B1"].GetStringValue(CellValueFormatStrategy.DisplayString);
            string zip    = sheet.Cells["C1"].GetStringValue(CellValueFormatStrategy.DisplayString);

            // Combine the parts into a single formatted address line
            string formattedAddress = $"{street}, {city} {zip}";

            // Output the result to the console
            Console.WriteLine("Formatted Address:");
            Console.WriteLine(formattedAddress);

            // Write the address back to the worksheet for visual verification
            sheet.Cells["A3"].PutValue("Formatted Address:");
            sheet.Cells["B3"].PutValue(formattedAddress);

            // Save the workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
    }
}