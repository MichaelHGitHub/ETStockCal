using StockGainCal.Services;

if (args.Length < 1)
{
    Console.Error.WriteLine("Usage: SmokeImport <path-to.xlsx>");
    return 2;
}

var path = args[0];
if (!File.Exists(path))
{
    Console.Error.WriteLine($"File not found: {path}");
    return 1;
}

var import = new ExcelImportService().Import(path);
if (!import.Success)
{
    Console.Error.WriteLine(import.ErrorMessage);
    return 1;
}

Console.WriteLine($"OK: {import.Rows!.Count} row(s) imported.");
return 0;
