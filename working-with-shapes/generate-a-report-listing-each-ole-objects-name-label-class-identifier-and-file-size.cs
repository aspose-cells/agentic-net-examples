using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace OleObjectReport
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Usage: OleObjectReport.exe <inputWorkbookPath> [outputReportPath]
        /// If outputReportPath is omitted, the report is written to the console.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                if (args.Length < 1 || args.Length > 2)
                {
                    Console.WriteLine("Usage: OleObjectReport.exe <inputWorkbookPath> [outputReportPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath = args.Length == 2 ? args[1] : null;
                TextWriter writer = outputPath != null ? new StreamWriter(outputPath, false, Encoding.UTF8) : Console.Out;

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Write header
                writer.WriteLine("Worksheet,OleObjectId,Name,Label,ClassIdentifier,FileSizeBytes");

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    OleObjectCollection oleObjects = sheet.OleObjects;
                    for (int i = 0; i < oleObjects.Count; i++)
                    {
                        OleObject ole = oleObjects[i];

                        // Name (property from Shape base class)
                        string name = ole.Name ?? string.Empty;

                        // Label (display label)
                        string label = ole.Label ?? string.Empty;

                        // ClassIdentifier (byte array) – convert to hex string for readability
                        string classIdHex = ByteArrayToHex(ole.ClassIdentifier);

                        // File size – size of the embedded object data (ObjectData)
                        long fileSize = ole.ObjectData != null ? ole.ObjectData.Length : 0;

                        // Write a CSV line
                        writer.WriteLine($"{EscapeCsv(sheet.Name)},{i},{EscapeCsv(name)},{EscapeCsv(label)},{classIdHex},{fileSize}");
                    }
                }

                if (outputPath != null)
                {
                    writer.Flush();
                    writer.Close();
                    Console.WriteLine($"Report successfully written to \"{outputPath}\".");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Converts a byte array to a hexadecimal string (e.g., "01AB23...").
        /// Returns an empty string if the array is null or empty.
        /// </summary>
        private static string ByteArrayToHex(byte[] bytes)
        {
            if (bytes == null || bytes.Length == 0)
                return string.Empty;

            StringBuilder sb = new StringBuilder(bytes.Length * 2);
            foreach (byte b in bytes)
                sb.AppendFormat("{0:X2}", b);
            return sb.ToString();
        }

        /// <summary>
        /// Escapes a CSV field by surrounding it with double quotes if it contains
        /// a comma, double quote, or line break. Double quotes inside the field are escaped.
        /// </summary>
        private static string EscapeCsv(string field)
        {
            if (field == null)
                return string.Empty;

            bool mustQuote = field.Contains(",") || field.Contains("\"") || field.Contains("\r") || field.Contains("\n");
            if (mustQuote)
            {
                string escaped = field.Replace("\"", "\"\"");
                return $"\"{escaped}\"";
            }
            return field;
        }
    }
}