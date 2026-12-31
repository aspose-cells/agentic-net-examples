using System;
using System.IO;
using Aspose.Cells;

namespace CopyRowsWithConditionalFormatting
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Define source and destination row indices (zero‑based)
                int sourceRowIndex = 2;        // third row
                int destinationRowIndex = 5;   // sixth row

                // -----------------------------------------------------------------
                // 1. Copy the row data and cell formatting using Cells.CopyRow
                // -----------------------------------------------------------------
                sheet.Cells.CopyRow(sheet.Cells, sourceRowIndex, destinationRowIndex);

                // -----------------------------------------------------------------
                // 2. Replicate conditional formatting rules that involve the source row
                // -----------------------------------------------------------------
                ConditionalFormattingCollection cfCollection = sheet.ConditionalFormattings;

                // Snapshot of current count to avoid modifying collection while iterating
                int cfCount = cfCollection.Count;
                for (int i = 0; i < cfCount; i++)
                {
                    try
                    {
                        // Use dynamic to avoid compile‑time dependency on ConditionalFormatting type
                        dynamic sourceCf = cfCollection[i];

                        foreach (CellArea area in sourceCf.Areas)
                        {
                            // Does the source row lie within this area?
                            if (sourceRowIndex >= area.StartRow && sourceRowIndex <= area.EndRow)
                            {
                                // Shift the area to the destination row
                                CellArea destArea = area;
                                int rowOffset = destinationRowIndex - sourceRowIndex;
                                destArea.StartRow += rowOffset;
                                destArea.EndRow += rowOffset;

                                // Create a new ConditionalFormatting for the destination area
                                int newCfIndex = cfCollection.Add();               // add empty CF
                                dynamic destCf = cfCollection[newCfIndex];
                                destCf.AddArea(destArea);                         // assign the shifted area

                                // Copy each condition from source to destination
                                foreach (FormatCondition srcCondition in sourceCf)
                                {
                                    FormatCondition destCondition = destCf.AddCondition(srcCondition.Type);
                                    // Copy style (direct assignment works for Style objects)
                                    destCondition.Style = srcCondition.Style;
                                    // Copy formulas if they exist
                                    if (!string.IsNullOrEmpty(srcCondition.Formula1))
                                        destCondition.Formula1 = srcCondition.Formula1;
                                    if (!string.IsNullOrEmpty(srcCondition.Formula2))
                                        destCondition.Formula2 = srcCondition.Formula2;
                                }
                            }
                        }
                    }
                    catch (Exception exInner)
                    {
                        Console.WriteLine($"Warning: Failed to process a conditional formatting rule. Details: {exInner.Message}");
                    }
                }

                // -----------------------------------------------------------------
                // 3. Save the modified workbook
                // -----------------------------------------------------------------
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Rows copied successfully. Output saved to \"{outputPath}\".");
                }
                catch (Exception exSave)
                {
                    Console.WriteLine($"Error saving workbook: {exSave.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}