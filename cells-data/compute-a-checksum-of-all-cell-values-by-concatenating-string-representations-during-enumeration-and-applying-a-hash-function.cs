// Title: Calculate a SHA-256 checksum of all cell values in an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# code to hash all cell values in an Excel file with Aspose.Cells | How to generate a SHA256 checksum of worksheet data using Aspose.Cells .NET | Concatenate Excel cell StringValue and compute hash in C# Aspose.Cells | Compute data checksum for an Excel workbook after formula calculation with Aspose.Cells | Aspose.Cells example for creating a checksum of all populated cells
// Tags: SHA256 hash of Excel cell values using Aspose.Cells | concatenate cell StringValue across worksheets Aspose.Cells | iterate all cells workbook Aspose.Cells C# | calculate workbook checksum after formula evaluation | hash concatenated cell data Aspose.Cells .NET

using System;
using System.IO;
using System.Text;
using System.Security.Cryptography;
using Aspose.Cells;

// The program loads an Excel workbook with Aspose.Cells, forces formula recalculation, concatenates the StringValue of every populated cell from all worksheets, computes a SHA-256 hash of the resulting string, and prints the checksum as a hexadecimal string.
class Program
{
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <excel-file-path>");
            return;
        }

        string filePath = args[0];

        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found - {filePath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(filePath);

            // Ensure all formulas are calculated
            workbook.CalculateFormula();

            // Build a concatenated string of all cell values
            StringBuilder concatenatedValues = new StringBuilder();

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Iterate through all cells that contain data
                foreach (Cell cell in sheet.Cells)
                {
                    // Use the string representation of the cell's value
                    // StringValue returns the displayed string (including formatted numbers)
                    concatenatedValues.Append(cell.StringValue);
                }
            }

            // Compute SHA-256 hash of the concatenated string
            byte[] hashBytes;
            using (SHA256 sha256 = SHA256.Create())
            {
                byte[] inputBytes = Encoding.UTF8.GetBytes(concatenatedValues.ToString());
                hashBytes = sha256.ComputeHash(inputBytes);
            }

            // Convert hash to hexadecimal string
            StringBuilder hex = new StringBuilder(hashBytes.Length * 2);
            foreach (byte b in hashBytes)
                hex.AppendFormat("{0:x2}", b);

            Console.WriteLine($"Checksum (SHA-256) of all cell values: {hex}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
