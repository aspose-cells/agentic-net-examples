using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace LightCellsMergedRangesDemo
{
    // Simple container for merged range coordinates
    public class MergedRangeInfo
    {
        public int StartRow { get; set; }
        public int StartColumn { get; set; }
        public int EndRow { get; set; }
        public int EndColumn { get; set; }

        public override string ToString()
        {
            // Convert zero‑based indexes to Excel style (e.g., A1)
            string startAddress = CellsHelper.CellIndexToName(StartRow, StartColumn);
            string endAddress = CellsHelper.CellIndexToName(EndRow, EndColumn);
            return $"{startAddress}:{endAddress}";
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Determine the input file path.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File not found – {inputPath}");
                return;
            }

            // List that will receive merged range information.
            var mergedRanges = new List<MergedRangeInfo>();

            try
            {
                // Load the workbook (standard mode – LightCells not available in this version).
                var workbook = new Workbook(inputPath);

                // Collect merged ranges from each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (CellArea area in sheet.Cells.MergedCells)
                    {
                        mergedRanges.Add(new MergedRangeInfo
                        {
                            StartRow = area.StartRow,
                            StartColumn = area.StartColumn,
                            EndRow = area.EndRow,
                            EndColumn = area.EndColumn
                        });
                    }
                }

                // Output merged ranges.
                Console.WriteLine($"Merged ranges found in \"{inputPath}\":");
                if (mergedRanges.Count == 0)
                {
                    Console.WriteLine("  (none)");
                }
                else
                {
                    foreach (var range in mergedRanges)
                    {
                        Console.WriteLine($"  {range}");
                    }
                }

                // Demonstrate that the workbook is fully usable after loading.
                Worksheet ws = workbook.Worksheets[0];
                ws.Cells["A1"].PutValue($"Merged ranges: {mergedRanges.Count}");

                string outputPath = "output_with_info.xlsx";

                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"Workbook saved with info to \"{outputPath}\".");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving workbook:");
                    Console.WriteLine(saveEx.Message);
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