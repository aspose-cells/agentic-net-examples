// Title: Export an Excel workbook to JSON with camelCase property names using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet to JSON with camelCase keys | How to generate camelCase JSON from an Excel file using Aspose.Cells .NET | Save Excel workbook as JSON using JsonSaveOptions in C# | Convert Excel data to JSON with lowerCamelCase property names in .NET | Aspose.Cells JSON export without built‑in camelCase support
// Tags: Aspose.Cells JsonSaveOptions usage | export Excel workbook to JSON .NET | camelCase keys in JSON generated from Excel | C# Aspose.Cells workbook to JSON conversion | JSON export without native camelCase support Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Json;

// The example creates a sample workbook, populates an "Employees" sheet, configures JsonSaveOptions, and saves the workbook as a JSON file (employees.json) using Aspose.Cells for .NET, noting that the library does not provide a built‑in camelCase naming option.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a sample workbook (or load an existing one)
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();

            // Add some data to the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Employees";

            // Header row
            sheet.Cells["A1"].PutValue("Id");
            sheet.Cells["B1"].PutValue("FirstName");
            sheet.Cells["C1"].PutValue("LastName");

            // Data rows
            sheet.Cells["A2"].PutValue(1);
            sheet.Cells["B2"].PutValue("John");
            sheet.Cells["C2"].PutValue("Doe");

            sheet.Cells["A3"].PutValue(2);
            sheet.Cells["B3"].PutValue("Jane");
            sheet.Cells["C3"].PutValue("Smith");

            // ------------------------------------------------------------
            // 2. Configure JSON export options
            // ------------------------------------------------------------
            JsonSaveOptions jsonOptions = new JsonSaveOptions
            {
                // Additional options can be set here, e.g., ExportHyperlinkType
                // Note: Aspose.Cells does not provide a direct CamelCase option.
            };

            // ------------------------------------------------------------
            // 3. Export the workbook to a JSON file
            // ------------------------------------------------------------
            string jsonFilePath = "employees.json";

            // Save the workbook as JSON using the configured options
            workbook.Save(jsonFilePath, jsonOptions);

            Console.WriteLine($"Workbook successfully exported to JSON at '{jsonFilePath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during JSON export:");
            Console.WriteLine(ex.Message);
        }
    }
}
