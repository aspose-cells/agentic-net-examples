// Title: How to change an Excel table's style to TableStyleLight10 using Aspose.Cells for .NET
// Common Searches: apply TableStyleLight10 to an Excel ListObject with Aspose.Cells in C# | programmatically set table style in Aspose.Cells .NET | check for built‑in table style and add if missing using Aspose.Cells | change Excel table formatting to TableStyleLight10 via Aspose.Cells API | create sample worksheet table and assign TableStyleLight10 in C#
// Tags: Aspose.Cells table style assignment | TableStyleLight10 built‑in style usage | ListObject TableStyleName property C# | verify table style existence Aspose.Cells | add placeholder custom table style Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableStyleChanger
{
    // The example loads or creates an Excel workbook, ensures a worksheet exists, locates the first table or creates a sample one, checks whether the built‑in style 'TableStyleLight10' is present (adding a placeholder style if it is missing), assigns that style to the table via the TableStyleName property, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if the file exists; otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Workbook loaded from '{inputPath}'.");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine($"Input file '{inputPath}' not found. Created a new workbook.");
                }

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    workbook.Worksheets.Add();
                    Console.WriteLine("Added a default worksheet.");
                }

                // Use the first worksheet for demonstration
                Worksheet worksheet = workbook.Worksheets[0];

                // Try to locate an existing table (ListObject) in the worksheet
                ListObject table = null;
                if (worksheet.ListObjects.Count > 0)
                {
                    table = worksheet.ListObjects[0];
                    Console.WriteLine($"Found existing table with display name '{table.DisplayName}'.");
                }
                else
                {
                    // No table exists – create a simple one for the purpose of this demo
                    Console.WriteLine("No table found. Creating a sample table.");

                    // Populate some sample data (A1:C5)
                    for (int row = 0; row < 5; row++)
                    {
                        for (int col = 0; col < 3; col++)
                        {
                            worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                        }
                    }

                    // Add a table covering the data range
                    int tableIndex = worksheet.ListObjects.Add(0, 0, 4, 2, true);
                    table = worksheet.ListObjects[tableIndex];
                    table.DisplayName = "SampleTable";
                    Console.WriteLine($"Created table with display name '{table.DisplayName}'.");
                }

                // Desired built‑in style name
                const string desiredStyleName = "TableStyleLight10";

                // Verify that the style exists in the built‑in collection.
                bool styleExists = false;
                TableStyleCollection styleCollection = workbook.Worksheets.TableStyles;
                foreach (TableStyle ts in styleCollection)
                {
                    if (string.Equals(ts.Name, desiredStyleName, StringComparison.OrdinalIgnoreCase))
                    {
                        styleExists = true;
                        break;
                    }
                }

                if (!styleExists)
                {
                    // Add a placeholder custom style if the built‑in style is somehow missing
                    Console.WriteLine($"Built‑in style '{desiredStyleName}' not found. Adding a custom placeholder style.");
                    int idx = styleCollection.AddTableStyle(desiredStyleName);
                    // No further customization needed; the name now exists.
                }

                // Apply the style to the table
                table.TableStyleName = desiredStyleName;
                Console.WriteLine($"Table '{table.DisplayName}' style set to '{desiredStyleName}'.");

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
