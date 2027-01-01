// Title: How to programmatically change the User ID and Password of a DBConnection in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to change DBConnection User ID and Password in an existing Excel file with Aspose.Cells | Update external data connection credentials in a workbook using Aspose.Cells .NET API | Replace User ID and Password in a DBConnection connection string programmatically | Aspose.Cells modify DataConnections collection to set new login details | Save Excel workbook after editing DBConnection connection string in C#
// Tags: update DBConnection connectionstring Aspose.Cells | modify Excel external data connections C# | set User ID and Password in DBConnection | save workbook after changing data connection Aspose.Cells | replace credentials in connection string C#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.ExternalConnections;

namespace UpdateDbConnectionCredentials
{
    // The program loads an Excel workbook, locates the DBConnection with the specified name, rebuilds its ConnectionString to include the new User ID and Password (adding them if missing), assigns the updated string back to the connection, and saves the workbook to the designated output path.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 5)
            {
                Console.WriteLine("Invalid number of arguments.");
                Console.WriteLine("Usage: <inputWorkbookPath> <connectionName> <newUserName> <newPassword> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string connectionName = args[1];
            string newUserName = args[2];
            string newPassword = args[3];
            string outputPath = args[4];

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Access the collection of external data connections
                ExternalConnectionCollection connections = workbook.DataConnections;

                // Find the DBConnection with the specified name
                DBConnection targetConnection = null;
                foreach (ExternalConnection conn in connections)
                {
                    if (string.Equals(conn.Name, connectionName, StringComparison.OrdinalIgnoreCase) &&
                        conn is DBConnection dbConn)
                    {
                        targetConnection = dbConn;
                        break;
                    }
                }

                if (targetConnection == null)
                {
                    Console.WriteLine($"DBConnection named \"{connectionName}\" was not found in the workbook.");
                    return;
                }

                // -----------------------------------------------------------------
                // Update credentials by modifying the ConnectionString
                // -----------------------------------------------------------------
                string originalConnStr = targetConnection.ConnectionString ?? string.Empty;
                string updatedConnStr = AppendOrReplaceCredentials(originalConnStr, newUserName, newPassword);
                targetConnection.ConnectionString = updatedConnStr;
                Console.WriteLine("ConnectionString property updated with new credentials.");

                // Save the workbook with updated connection information
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string AppendOrReplaceCredentials(string connectionString, string userName, string password)
        {
            var parts = connectionString.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
            bool hasUser = false, hasPwd = false;

            for (int i = 0; i < parts.Length; i++)
            {
                string part = parts[i].Trim();
                if (part.StartsWith("User ID=", StringComparison.OrdinalIgnoreCase) ||
                    part.StartsWith("User=", StringComparison.OrdinalIgnoreCase))
                {
                    parts[i] = $"User ID={userName}";
                    hasUser = true;
                }
                else if (part.StartsWith("Password=", StringComparison.OrdinalIgnoreCase))
                {
                    parts[i] = $"Password={password}";
                    hasPwd = true;
                }
            }

            var list = new System.Collections.Generic.List<string>(parts);
            if (!hasUser) list.Add($"User ID={userName}");
            if (!hasPwd) list.Add($"Password={password}");

            return string.Join(";", list) + ";";
        }
    }
}
