using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace ExternalConnectionValidator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Validate external connections
                if (ValidateExternalConnections(workbook))
                {
                    // All connections have non‑empty credentials – save the workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("Workbook was NOT saved because one or more external connections have missing or empty credentials.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }

        /// <summary>
        /// Checks every external connection in the workbook to ensure that required credential
        /// parameters (User ID and Password) are present and contain non‑empty values.
        /// </summary>
        /// <param name="workbook">The workbook to validate.</param>
        /// <returns>True if all connections have valid credentials; otherwise false.</returns>
        private static bool ValidateExternalConnections(Workbook workbook)
        {
            bool allValid = true;

            // The DataConnections collection holds all external connections for the workbook
            foreach (ExternalConnection connection in workbook.DataConnections)
            {
                // Some versions expose ConnectionParameters; if unavailable, fall back to parsing the connection string
                string connectionString = connection.ConnectionString ?? string.Empty;

                bool hasUserId = false;
                bool hasPassword = false;

                // Simple parsing for "User ID" and "Password" key/value pairs
                string[] parts = connectionString.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (string part in parts)
                {
                    string[] kv = part.Split(new[] { '=' }, 2);
                    if (kv.Length != 2) continue;

                    string key = kv[0].Trim();
                    string value = kv[1].Trim();

                    if (key.Equals("User ID", StringComparison.OrdinalIgnoreCase))
                    {
                        hasUserId = true;
                        if (string.IsNullOrWhiteSpace(value))
                        {
                            Console.WriteLine($"Connection \"{connection.Name}\" has an empty User ID.");
                            allValid = false;
                        }
                    }
                    else if (key.Equals("Password", StringComparison.OrdinalIgnoreCase))
                    {
                        hasPassword = true;
                        if (string.IsNullOrWhiteSpace(value))
                        {
                            Console.WriteLine($"Connection \"{connection.Name}\" has an empty Password.");
                            allValid = false;
                        }
                    }
                }

                if (!hasUserId)
                {
                    Console.WriteLine($"Connection \"{connection.Name}\" is missing the User ID parameter.");
                    allValid = false;
                }

                if (!hasPassword)
                {
                    Console.WriteLine($"Connection \"{connection.Name}\" is missing the Password parameter.");
                    allValid = false;
                }
            }

            if (workbook.DataConnections.Count == 0)
            {
                Console.WriteLine("No external connections found in the workbook.");
            }

            return allValid;
        }
    }
}