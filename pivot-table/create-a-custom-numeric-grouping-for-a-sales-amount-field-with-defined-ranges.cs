// Title: Create an Excel workbook in C# with Aspose.Cells and apply a custom numeric format that groups sales amounts into Low, Medium, and High ranges
// Common Searches: how to set a conditional numeric format for sales ranges using Aspose.Cells in C# | Aspose.Cells custom number format string to display Low Medium High labels | C# example for applying a custom numeric grouping to a column in an Excel file | apply custom number format to a cell range with Aspose.Cells .NET | define numeric ranges with brackets in Aspose.Cells custom format | group sales amount values into categories in Excel using Aspose.Cells API
// Tags: apply custom numeric format Aspose.Cells | conditional number format string .NET | sales amount range grouping Excel | style number format range C# | create workbook with custom format Aspose.Cells | custom format brackets conditional Aspose.Cells

using System;
using Aspose.Cells;

namespace CustomNumericGroupingDemo
{
    // The C# program creates a new workbook, writes sample sales amounts to column A, defines a conditional custom number format "[<1000]\"Low\";[<10000]\"Medium\";\"High\"" to label values as Low, Medium, or High, applies this style to the data range, auto‑fits the column, and saves the file as CustomNumericGroupingDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Sample sales amounts
                double[] salesAmounts = { 250, 750, 1500, 4500, 8000, 12000, 25000 };

                // Populate the worksheet with sample data
                // Header
                cells["A1"].PutValue("Sales Amount");
                // Data
                for (int i = 0; i < salesAmounts.Length; i++)
                {
                    cells[i + 2, 0].PutValue(salesAmounts[i]); // Column A (zero‑based index 0)
                }

                // Define a custom numeric format that groups values into ranges:
                //   < 1,000   => "Low"
                //   < 10,000  => "Medium"
                //   >=10,000  => "High"
                // The format string uses conditional sections separated by semicolons.
                // Each section can contain a literal string in double quotes.
                string customFormat = "[<1000]\"Low\";[<10000]\"Medium\";\"High\"";

                // Create a style and assign the custom format
                Style style = workbook.CreateStyle();
                style.Custom = customFormat;

                // Apply the style to the range containing the sales amounts (A2:A{n})
                // Use fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range
                Aspose.Cells.Range range = worksheet.Cells.CreateRange(1, 0, salesAmounts.Length, 1);
                range.ApplyStyle(style, new StyleFlag() { NumberFormat = true });

                // Auto‑fit the column for better visibility
                worksheet.AutoFitColumn(0);

                // Save the workbook
                string outputPath = "CustomNumericGroupingDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the file to see the sales amounts displayed as Low, Medium, or High based on the defined ranges.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
