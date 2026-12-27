using System;
using System.IO;
using System.Text;

namespace AsposeCellsPowerShellGenerator
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine where to write the PowerShell script.
            // If a path is supplied as the first argument, use it; otherwise, create a default file in the current directory.
            string scriptPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                scriptPath = args[0];
            }
            else
            {
                scriptPath = Path.Combine(Directory.GetCurrentDirectory(), "ConvertExcelToHtml.ps1");
            }

            // Build the PowerShell script content.
            // The script expects three mandatory parameters:
            //   -AssemblyPath : full path to Aspose.Cells.dll
            //   -InputFolder  : folder containing Excel files to convert
            //   -OutputFolder : folder where HTML files will be written
            var sb = new StringBuilder();

            sb.AppendLine("param(");
            sb.AppendLine("    [Parameter(Mandatory=$true)][string]$AssemblyPath,");
            sb.AppendLine("    [Parameter(Mandatory=$true)][string]$InputFolder,");
            sb.AppendLine("    [Parameter(Mandatory=$true)][string]$OutputFolder");
            sb.AppendLine(")");
            sb.AppendLine();
            sb.AppendLine("# Validate the Aspose.Cells assembly");
            sb.AppendLine("if (-not (Test-Path $AssemblyPath)) {");
            sb.AppendLine("    Write-Error \"Aspose.Cells assembly not found at path: $AssemblyPath\"");
            sb.AppendLine("    exit 1");
            sb.AppendLine("}");
            sb.AppendLine();
            sb.AppendLine("# Load the Aspose.Cells .NET assembly");
            sb.AppendLine("Add-Type -Path $AssemblyPath");
            sb.AppendLine();
            sb.AppendLine("# Validate input folder");
            sb.AppendLine("if (-not (Test-Path $InputFolder)) {");
            sb.AppendLine("    Write-Error \"Input folder does not exist: $InputFolder\"");
            sb.AppendLine("    exit 1");
            sb.AppendLine("}");
            sb.AppendLine();
            sb.AppendLine("# Ensure output folder exists");
            sb.AppendLine("if (-not (Test-Path $OutputFolder)) {");
            sb.AppendLine("    New-Item -ItemType Directory -Path $OutputFolder | Out-Null");
            sb.AppendLine("}");
            sb.AppendLine();
            sb.AppendLine("# Retrieve all Excel files (xls and xlsx) recursively");
            sb.AppendLine("$excelFiles = Get-ChildItem -Path $InputFolder -Recurse -Include *.xls, *.xlsx");
            sb.AppendLine();
            sb.AppendLine("foreach ($file in $excelFiles) {");
            sb.AppendLine("    try {");
            sb.AppendLine("        $excelPath = $file.FullName");
            sb.AppendLine("        $htmlPath = Join-Path $OutputFolder ($file.BaseName + \".html\")");
            sb.AppendLine();
            sb.AppendLine("        # Create a Workbook instance from the Excel file");
            sb.AppendLine("        $workbook = New-Object Aspose.Cells.Workbook $excelPath");
            sb.AppendLine();
            sb.AppendLine("        # Save the workbook as HTML");
            sb.AppendLine("        $workbook.Save($htmlPath, [Aspose.Cells.SaveFormat]::Html)");
            sb.AppendLine();
            sb.AppendLine("        Write-Host \"Converted: $excelPath -> $htmlPath\"");
            sb.AppendLine("    } catch {");
            sb.AppendLine("        Write-Error \"Failed to convert $($file.FullName): $_\"");
            sb.AppendLine("    }");
            sb.AppendLine("}");
            sb.AppendLine();

            // Write the script to the file system.
            try
            {
                File.WriteAllText(scriptPath, sb.ToString(), Encoding.UTF8);
                Console.WriteLine($"PowerShell script successfully generated at: {scriptPath}");
                Console.WriteLine("Usage example:");
                Console.WriteLine($"  powershell -ExecutionPolicy Bypass -File \"{scriptPath}\" -AssemblyPath \"C:\\Path\\To\\Aspose.Cells.dll\" -InputFolder \"C:\\ExcelFiles\" -OutputFolder \"C:\\HtmlOutput\"");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error writing PowerShell script to '{scriptPath}': {ex.Message}");
                Environment.Exit(1);
            }
        }
    }
}