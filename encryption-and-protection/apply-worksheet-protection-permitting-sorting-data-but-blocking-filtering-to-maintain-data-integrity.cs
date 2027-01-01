using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet and rename it
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Add some sample data
            sheet.Cells["A1"].PutValue("ID");
            sheet.Cells["B1"].PutValue("Name");
            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["B2"].PutValue("Alice");
            sheet.Cells["A3"].PutValue(2);
            sheet.Cells["B3"].PutValue("Bob");

            // Configure protection: allow sorting, block filtering
            sheet.Protection.AllowSorting = true;
            sheet.Protection.AllowFiltering = false;

            // Apply protection to the worksheet with a password (protect all aspects)
            // The third parameter (oldPassword) is required; pass null when there is no existing password.
            sheet.Protect(ProtectionType.All, "pwd123", null);

            // Save the workbook
            workbook.Save("ProtectedSheet.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}