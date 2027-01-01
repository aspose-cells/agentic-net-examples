using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotRawPercentageExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the source Excel file that contains a pivot table.
        ///   2. (Optional) Path to the output CSV file where raw percentage strings will be saved.
        /// </summary>
        static void Main(string[] args)
        {
            Console.OutputEncoding = System.Text.Encoding.UTF8;

            if (args.Length == 0)
            {
                Console.WriteLine("Usage: PivotRawPercentageExtractor <input.xlsx> [output.csv]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : null;

            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (you can adapt this to a specific sheet name if required)
                Worksheet worksheet = workbook.Worksheets[0];
                if (worksheet == null)
                {
                    Console.Error.WriteLine("Error: No worksheets found in the workbook.");
                    return;
                }

                // Ensure the worksheet contains at least one pivot table
                if (worksheet.PivotTables == null || worksheet.PivotTables.Count == 0)
                {
                    Console.Error.WriteLine("Error: No pivot tables found in the first worksheet.");
                    return;
                }

                // Use the first pivot table for demonstration
                PivotTable pivotTable = worksheet.PivotTables[0];
                Console.WriteLine($"Processing PivotTable \"{pivotTable.Name}\" on worksheet \"{worksheet.Name}\".");

                // Prepare a list to hold extracted raw values
                var extractedItems = new List<ExtractedItem>();

                // Iterate over RowFields
                foreach (PivotField rowField in pivotTable.RowFields)
                {
                    ExtractItemsFromField(rowField, "Row", extractedItems);
                }

                // Iterate over ColumnFields (if any)
                foreach (PivotField columnField in pivotTable.ColumnFields)
                {
                    ExtractItemsFromField(columnField, "Column", extractedItems);
                }

                // Output to console
                Console.WriteLine("\n--- Extracted Raw Percentage Strings ---");
                foreach (var item in extractedItems)
                {
                    Console.WriteLine($"{item.FieldType} Field \"{item.FieldName}\" - Item #{item.ItemIndex}: \"{item.RawValue}\"");
                }

                // Optionally write to CSV
                if (!string.IsNullOrWhiteSpace(outputPath))
                {
                    WriteCsv(outputPath, extractedItems);
                    Console.WriteLine($"\nRaw values have been written to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Extracts raw string values from all pivot items of a given field using GetStringValue().
        /// </summary>
        /// <param name="field">The pivot field (row or column).</param>
        /// <param name="fieldType">A string indicating whether the field is a Row or Column field.</param>
        /// <param name="collector">The collection that will receive the extracted items.</param>
        private static void ExtractItemsFromField(PivotField field, string fieldType, List<ExtractedItem> collector)
        {
            if (field == null)
                return;

            PivotItemCollection items = field.PivotItems;
            if (items == null || items.Count == 0)
                return;

            for (int i = 0; i < items.Count; i++)
            {
                // GetStringValue returns the raw string representation of the item (no additional formatting)
                string rawValue = items[i].GetStringValue();

                // Preserve the raw value exactly as returned (including any % sign)
                collector.Add(new ExtractedItem
                {
                    FieldType = fieldType,
                    FieldName = field.Name,
                    ItemIndex = i,
                    RawValue = rawValue
                });
            }
        }

        /// <summary>
        /// Writes the extracted items to a CSV file.
        /// Columns: FieldType,FieldName,ItemIndex,RawValue
        /// </summary>
        private static void WriteCsv(string path, List<ExtractedItem> items)
        {
            using (var writer = new StreamWriter(path, false, System.Text.Encoding.UTF8))
            {
                writer.WriteLine("FieldType,FieldName,ItemIndex,RawValue");
                foreach (var item in items)
                {
                    // Escape double quotes by doubling them and wrap the field in quotes if it contains a comma or quote
                    string escapedValue = EscapeCsv(item.RawValue);
                    string escapedFieldName = EscapeCsv(item.FieldName);
                    writer.WriteLine($"{item.FieldType},{escapedFieldName},{item.ItemIndex},{escapedValue}");
                }
            }
        }

        /// <summary>
        /// Escapes a string for CSV output according to RFC 4180.
        /// </summary>
        private static string EscapeCsv(string value)
        {
            if (value == null)
                return "";

            bool mustQuote = value.Contains(",") || value.Contains("\"") || value.Contains("\n") || value.Contains("\r");
            if (mustQuote)
            {
                string escaped = value.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            else
            {
                return value;
            }
        }

        /// <summary>
        /// Simple DTO to hold extracted information.
        /// </summary>
        private class ExtractedItem
        {
            public string FieldType { get; set; }   // "Row" or "Column"
            public string FieldName { get; set; }
            public int ItemIndex { get; set; }
            public string RawValue { get; set; }
        }
    }
}