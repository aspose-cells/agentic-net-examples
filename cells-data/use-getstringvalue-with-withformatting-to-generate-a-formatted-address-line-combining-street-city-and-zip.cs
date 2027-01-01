using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            var workbook = new Workbook();
            var sheet = workbook.Worksheets[0];

            // Populate address components
            sheet.Cells["A1"].PutValue("123 Main St");
            sheet.Cells["A2"].PutValue("Springfield");
            sheet.Cells["A3"].PutValue("12345");

            // Retrieve string values directly from the cells
            string street = sheet.Cells["A1"].StringValue;
            string city   = sheet.Cells["A2"].StringValue;
            string zip    = sheet.Cells["A3"].StringValue;

            // Combine into a single formatted address line
            string addressLine = $"{street}, {city} {zip}";

            // Output the result
            Console.WriteLine(addressLine);

            // Save the workbook (optional)
            workbook.Save("Address.xlsx");
        }
        catch (Exception ex)
        {
            // Log or display any unexpected errors
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}