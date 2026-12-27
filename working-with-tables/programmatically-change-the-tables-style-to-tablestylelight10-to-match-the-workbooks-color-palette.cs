using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        Workbook workbook = null;

        try
        {
            // Load an existing workbook if it exists; otherwise create a new one with sample data.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input file not found – created a new workbook with sample data.");

                Worksheet ws = workbook.Worksheets[0];

                // Populate some data (5 columns × 10 rows)
                for (int r = 0; r < 10; r++)
                {
                    for (int c = 0; c < 5; c++)
                    {
                        ws.Cells[r, c].PutValue($"R{r}C{c}");
                    }
                }

                // Add a table covering the data range
                int tableIdx = ws.ListObjects.Add(0, 0, 9, 4, true);
                ListObject tbl = ws.ListObjects[tableIdx];
                Console.WriteLine($"Created sample table \"{tbl.DisplayName}\".");
            }

            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure at least one table exists; if not, create a minimal one.
            if (worksheet.ListObjects.Count == 0)
            {
                int tblIdx = worksheet.ListObjects.Add(0, 0, 4, 2, true);
                Console.WriteLine($"Added a new table \"{worksheet.ListObjects[tblIdx].DisplayName}\" because none existed.");
            }

            // Apply the built‑in style "TableStyleLight10" to every table on the first worksheet.
            foreach (ListObject table in worksheet.ListObjects)
            {
                try
                {
                    // Verify that the style exists in the workbook's TableStyles collection.
                    bool styleExists = false;
                    foreach (TableStyle ts in workbook.Worksheets.TableStyles)
                    {
                        if (string.Equals(ts.Name, "TableStyleLight10", StringComparison.OrdinalIgnoreCase))
                        {
                            styleExists = true;
                            break;
                        }
                    }

                    // If the style is missing, add it (unlikely for built‑in styles).
                    if (!styleExists)
                    {
                        int addedIdx = workbook.Worksheets.TableStyles.AddTableStyle("TableStyleLight10");
                        Console.WriteLine($"Added missing style \"TableStyleLight10\" at index {addedIdx}.");
                    }

                    // Set the style.
                    table.TableStyleName = "TableStyleLight10";
                    Console.WriteLine($"Table \"{table.DisplayName}\" style set to \"TableStyleLight10\".");
                }
                catch (Exception exTable)
                {
                    Console.Error.WriteLine($"Error applying style to table \"{table.DisplayName}\": {exTable.Message}");
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}