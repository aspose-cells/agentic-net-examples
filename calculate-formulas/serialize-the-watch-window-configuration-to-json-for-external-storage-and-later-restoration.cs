using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using Aspose.Cells;

namespace WatchWindowJsonDemo
{
    // Simple POCO to hold watch information
    public class WatchInfo
    {
        public string CellName { get; set; } = string.Empty;
        public int Row { get; set; }
        public int Column { get; set; }
    }

    class Program
    {
        // Path for the temporary workbook and JSON configuration
        private const string WorkbookPath = "WatchDemo.xlsx";
        private const string JsonConfigPath = "watchConfig.json";

        static void Main(string[] args)
        {
            Workbook workbook = null;
            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and add some sample data
                // -------------------------------------------------
                workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate a few cells
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(2.5);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(1.8);

                // -------------------------------------------------
                // 2. Add watches to the watch window
                // -------------------------------------------------
                int watchIndex1 = sheet.CellWatches.Add("B2");
                int watchIndex2 = sheet.CellWatches.Add("A3");

                Console.WriteLine("Added watches:");
                PrintWatchInfo(sheet.CellWatches[watchIndex1]);
                PrintWatchInfo(sheet.CellWatches[watchIndex2]);

                // -------------------------------------------------
                // 3. Serialize the watch configuration to JSON
                // -------------------------------------------------
                var watchInfos = new List<WatchInfo>();
                foreach (CellWatch cw in sheet.CellWatches)
                {
                    watchInfos.Add(new WatchInfo
                    {
                        CellName = cw.CellName,
                        Row = cw.Row,
                        Column = cw.Column
                    });
                }

                string json = JsonSerializer.Serialize(watchInfos, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(JsonConfigPath, json);
                Console.WriteLine($"\nWatch configuration serialized to '{JsonConfigPath}'.");
                Console.WriteLine(json);

                // -------------------------------------------------
                // 4. Save the workbook (optional, just to have a file)
                // -------------------------------------------------
                workbook.Save(WorkbookPath);
                Console.WriteLine($"\nWorkbook saved to '{WorkbookPath}'.");

                // -------------------------------------------------
                // 5. Demonstrate restoration: clear existing watches and reload from JSON
                // -------------------------------------------------
                sheet.CellWatches.Clear();

                if (File.Exists(JsonConfigPath))
                {
                    string loadedJson = File.ReadAllText(JsonConfigPath);
                    var loadedWatches = JsonSerializer.Deserialize<List<WatchInfo>>(loadedJson);
                    if (loadedWatches != null)
                    {
                        foreach (WatchInfo wi in loadedWatches)
                        {
                            sheet.CellWatches.Add(wi.CellName);
                        }

                        Console.WriteLine("\nWatches restored from JSON:");
                        foreach (CellWatch cw in sheet.CellWatches)
                        {
                            PrintWatchInfo(cw);
                        }
                    }
                }

                // -------------------------------------------------
                // 6. Save the workbook again to verify restored watches persist
                // -------------------------------------------------
                const string restoredWorkbookPath = "WatchDemo_Restored.xlsx";
                workbook.Save(restoredWorkbookPath);
                Console.WriteLine($"\nWorkbook with restored watches saved to '{restoredWorkbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
            finally
            {
                workbook?.Dispose();
            }
        }

        // Helper method to display watch details
        private static void PrintWatchInfo(CellWatch watch)
        {
            // CellWatch does not expose an Index property; display available information
            Console.WriteLine($"  CellName: {watch.CellName}, Row: {watch.Row}, Column: {watch.Column}");
        }
    }
}