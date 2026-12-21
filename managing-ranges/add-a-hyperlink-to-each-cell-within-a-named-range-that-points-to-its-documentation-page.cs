// Title: Add hyperlinks to every cell of a named range in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to add a hyperlink to each cell of a named range using Aspose.Cells C# | Aspose.Cells .NET example for inserting hyperlinks into a defined name in Excel | C# code to iterate a named range and attach documentation URLs with Aspose.Cells | adding hyperlinks to all cells in an existing workbook's named range via Aspose.Cells | Aspose.Cells GetRangeByName usage for hyperlink insertion in Excel sheets
// Tags: cell-level hyperlink addition Aspose.Cells | named range hyperlink automation Aspose.Cells | Aspose.Cells GetRangeByName example | Excel hyperlink insertion C# Aspose.Cells | documentation URL linking Excel cells Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AddHyperlinksToNamedRange
{
    // The sample loads or creates an Excel workbook, defines a named range, resolves each user‑defined name to a cell range, builds a documentation URL from the range name, and adds a 1x1 hyperlink pointing to that URL for every cell within the range before saving the file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook file. Change as needed.
            string workbookPath = "SampleWorkbook.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one.
            if (File.Exists(workbookPath))
            {
                try
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with sample data and a named range.
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate a 5x5 block with sample values.
                for (int row = 0; row < 5; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Define a named range that covers the block A1:E5.
                int nameIndex = workbook.Worksheets.Names.Add("DemoRange");
                Aspose.Cells.Name demoRange = workbook.Worksheets.Names[nameIndex];
                demoRange.RefersTo = "=DemoSheet!$A$1:$E$5";

                Console.WriteLine("Created new workbook with a sample named range \"DemoRange\".");
            }

            // Process each named range in the workbook.
            foreach (Aspose.Cells.Name namedRange in workbook.Worksheets.Names)
            {
                // Skip built‑in names (they start with an underscore).
                string rangeName = namedRange.Text; // 'Text' holds the defined name.
                if (string.IsNullOrEmpty(rangeName) || rangeName.StartsWith("_"))
                {
                    continue;
                }

                // Resolve the range object.
                Aspose.Cells.Range range = null;
                try
                {
                    range = workbook.Worksheets.GetRangeByName(rangeName);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Unable to resolve range \"{rangeName}\": {ex.Message}");
                    continue;
                }

                // If the name does not refer to a cell range, skip it.
                if (range == null)
                {
                    Console.WriteLine($"Name \"{rangeName}\" does not refer to a cell range. Skipping.");
                    continue;
                }

                // Build documentation URL for the named range.
                string docUrl = $"https://reference.aspose.com/cells/net/{rangeName}/";

                Console.WriteLine($"Adding hyperlinks for range \"{rangeName}\" pointing to \"{docUrl}\".");

                // Add a hyperlink to each cell inside the range.
                for (int r = range.FirstRow; r <= range.FirstRow + range.RowCount - 1; r++)
                {
                    for (int c = range.FirstColumn; c <= range.FirstColumn + range.ColumnCount - 1; c++)
                    {
                        try
                        {
                            // Add a 1x1 hyperlink for the individual cell.
                            range.Worksheet.Hyperlinks.Add(r, c, 1, 1, docUrl);
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to add hyperlink at {r},{c}: {ex.Message}");
                        }
                    }
                }
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{workbookPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
