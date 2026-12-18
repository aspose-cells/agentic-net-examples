// Title: Create sequential invoice numbers with a custom prefix and leading zeros using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add literal prefix to numeric cell values | format Excel cells with custom number format INV-0000 using Aspose.Cells | generate sequential invoice IDs with leading zeros in a .xlsx file via Aspose.Cells | apply custom style to a range of cells in Aspose.Cells .NET | C# Aspose.Cells create invoice number column with prefix and zero padding
// Tags: custom number format with prefix Aspose.Cells | sequential invoice ID generation .NET | apply style to cell range Aspose.Cells | leading zero padding Excel C# | auto‑increment index to formatted invoice number

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace InvoiceNumberGenerator
{
    // Generates sequential invoice numbers prefixed with "INV-" and padded with leading zeros, writes them to an Excel workbook, applies a custom style to the range, auto‑fits columns, saves the file, and prints the formatted IDs to the console using Aspose.Cells for .NET (C#).
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define the number of invoices to generate
                int invoiceCount = 20;

                // Prefix for the invoice numbers
                string prefix = "INV-";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Fill the first column with sequential numeric values (1, 2, 3, ...)
                for (int i = 0; i < invoiceCount; i++)
                {
                    // Row index i, column 0 (A)
                    cells[i, 0].PutValue(i + 1);
                }

                // Create a custom style that adds the prefix and formats the number with leading zeros
                // Example format: "INV-0000" will display 1 as "INV-0001"
                Style customStyle = workbook.CreateStyle();
                // The custom number format string consists of the literal prefix in quotes followed by the numeric pattern
                customStyle.Custom = $"\"{prefix}\"0000";

                // Apply the custom style to the range that contains the invoice numbers
                // Range from A1 to A{invoiceCount}
                AsposeRange invoiceRange = cells.CreateRange(0, 0, invoiceCount, 1);
                invoiceRange.ApplyStyle(customStyle, new StyleFlag { NumberFormat = true });

                // Optionally, add a header label
                cells[0, 1].PutValue("Invoice Number");
                cells[0, 0].PutValue("Index"); // keep the raw index for reference

                // Auto-fit columns for better appearance
                sheet.AutoFitColumns();

                // Save the workbook to a file
                string outputPath = "InvoiceNumbers.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Generated invoice numbers:");

                // Display the generated invoice numbers in the console
                for (int i = 0; i < invoiceCount; i++)
                {
                    // The formatted value is obtained via the cell's StringValue after applying the style
                    string formattedInvoice = cells[i, 0].StringValue;
                    Console.WriteLine(formattedInvoice);
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating invoice numbers:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
