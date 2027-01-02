using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsSummaryDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // List of source Excel files that contain tables to be imported.
            // Ensure these files exist in the same directory as the executable or provide full paths.
            string[] sourceFiles = { "Table1.xlsx", "Table2.xlsx", "Table3.xlsx" };

            // Create a new workbook that will hold all imported tables and the summary sheet.
            using (Workbook masterWorkbook = new Workbook())
            {
                // The first worksheet is used as the summary sheet.
                Worksheet summarySheet = masterWorkbook.Worksheets[0];
                summarySheet.Name = "Summary";

                // Write headers for the summary table.
                summarySheet.Cells[0, 0].PutValue("Source Table");
                summarySheet.Cells[0, 1].PutValue("Total Amount");

                int summaryRow = 1; // Start writing summary data from the second row.

                foreach (string filePath in sourceFiles)
                {
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"[Warning] File not found: {filePath}. Skipping.");
                        continue;
                    }

                    try
                    {
                        // Load the source workbook.
                        using (Workbook sourceWorkbook = new Workbook(filePath))
                        {
                            // Assume the data we need is on the first worksheet.
                            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
                            Cells sourceCells = sourceSheet.Cells;

                            // Copy the entire worksheet into the master workbook.
                            int copiedIndex;
                            try
                            {
                                // AddCopy expects the source sheet name, not the Worksheet object.
                                copiedIndex = masterWorkbook.Worksheets.AddCopy(sourceSheet.Name);
                            }
                            catch (Exception copyEx)
                            {
                                Console.WriteLine($"[Error] Failed to copy worksheet from {filePath}: {copyEx.Message}");
                                continue;
                            }

                            Worksheet copiedSheet = masterWorkbook.Worksheets[copiedIndex];
                            copiedSheet.Name = Path.GetFileNameWithoutExtension(filePath);

                            // Determine the column index that contains the numeric values to total.
                            // This example expects a header named "Amount" (case‑insensitive) in the first row.
                            int amountColumnIndex = -1;
                            int maxDataColumn = sourceCells.MaxDataColumn;
                            for (int col = 0; col <= maxDataColumn; col++)
                            {
                                string header = sourceCells[0, col].StringValue;
                                if (header.Equals("Amount", StringComparison.OrdinalIgnoreCase))
                                {
                                    amountColumnIndex = col;
                                    break;
                                }
                            }

                            if (amountColumnIndex == -1)
                            {
                                Console.WriteLine($"[Warning] Column 'Amount' not found in {filePath}. Skipping total calculation.");
                                continue;
                            }

                            // Calculate the total of the Amount column (excluding the header row).
                            double totalAmount = 0.0;
                            int maxDataRow = sourceCells.MaxDataRow;
                            for (int row = 1; row <= maxDataRow; row++)
                            {
                                object cellValue = sourceCells[row, amountColumnIndex].Value;
                                if (cellValue != null && double.TryParse(cellValue.ToString(), out double numeric))
                                {
                                    totalAmount += numeric;
                                }
                            }

                            // Record the result in the summary sheet.
                            summarySheet.Cells[summaryRow, 0].PutValue(Path.GetFileNameWithoutExtension(filePath));
                            summarySheet.Cells[summaryRow, 1].PutValue(totalAmount);
                            summaryRow++;
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[Error] Failed to process {filePath}: {ex.Message}");
                    }
                }

                // Add a grand total row if at least one table was processed.
                if (summaryRow > 1)
                {
                    summarySheet.Cells[summaryRow, 0].PutValue("Grand Total");
                    // Formula sums all totals above (B2 to the row before the grand total).
                    summarySheet.Cells[summaryRow, 1].Formula = $"=SUM(B2:B{summaryRow})";
                }

                // Auto‑fit columns for better readability.
                summarySheet.AutoFitColumns();

                // Save the final workbook.
                string outputPath = "SummaryReport.xlsx";
                try
                {
                    masterWorkbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Summary workbook saved successfully to '{outputPath}'.");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"[Error] Unable to save summary workbook: {saveEx.Message}");
                }
            }

            // Keep console window open when run outside of an IDE.
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}