using OfficeOpenXml;
using OfficeOpenXml.Drawing.Chart;
using OfficeOpenXml.Style;

ExcelPackage.License.SetNonCommercialPersonal("Adam Siehen");

if (args.Length < 2)
{
	Console.WriteLine("Uzycie: Krok2bConsoleApp <sciezka_katalogu> <glebokosc> [rozszerzenie]");
	return;
}

var rootPath = args[0];
if (!int.TryParse(args[1], out var maxDepth) || maxDepth < 0)
{
	Console.WriteLine("Drugi parametr (glebokosc) musi byc liczba calkowita >= 0.");
	return;
}

if (!Directory.Exists(rootPath))
{
	Console.WriteLine($"Katalog nie istnieje: {rootPath}");
	return;
}

var targetExtension = args.Length >= 3 ? NormalizeExtension(args[2]) : ".cs";

var outputPath = Path.Combine(rootPath, "krok2i_struktura_katalogu.xlsx");

try
{
	CreateDirectoryStructureReport(rootPath, maxDepth, targetExtension, outputPath);
	Console.WriteLine($"Utworzono plik: {outputPath}");
}
catch (UnauthorizedAccessException)
{
	Console.WriteLine($"Brak dostepu do zapisu pliku: {outputPath}");
}
catch (DirectoryNotFoundException)
{
	Console.WriteLine($"Nie znaleziono katalogu zapisu pliku: {Path.GetDirectoryName(outputPath)}");
}
catch (FileNotFoundException)
{
	Console.WriteLine("Nie odnaleziono pliku wymaganego podczas generowania raportu.");
}
catch (IOException ioEx)
{
	Console.WriteLine($"Blad wejscia/wyjscia podczas zapisu raportu: {ioEx.Message}");
}
catch (NotSupportedException)
{
	Console.WriteLine("Podana sciezka jest w nieobslugiwanym formacie.");
}
catch (ArgumentException)
{
	Console.WriteLine("Podana sciezka zawiera nieprawidlowe znaki.");
}

static string NormalizeExtension(string extension)
{
	var normalized = extension.Trim();
	if (string.IsNullOrEmpty(normalized))
	{
		return ".cs";
	}

	if (!normalized.StartsWith('.'))
	{
		normalized = "." + normalized;
	}

	return normalized.ToLowerInvariant();
}

static void CreateDirectoryStructureReport(string rootPath, int maxDepth, string targetExtension, string outputPath)
{
	using var package = new ExcelPackage();
	var worksheet = package.Workbook.Worksheets.Add("Struktura katalogu");

	worksheet.Cells[1, 1].Value = "Raport struktury katalogu";
	worksheet.Cells[1, 1, 1, 4].Merge = true;
	worksheet.Cells[1, 1, 1, 4].Style.Font.Bold = true;
	worksheet.Cells[1, 1, 1, 4].Style.Font.Color.SetColor(System.Drawing.Color.White);
	worksheet.Cells[1, 1, 1, 4].Style.Fill.PatternType = ExcelFillStyle.Solid;
	worksheet.Cells[1, 1, 1, 4].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(47, 84, 150));
	worksheet.Cells[1, 1, 1, 4].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

	var row = 2;
	worksheet.Cells[row, 1].Value = "Element";
	worksheet.Cells[row, 2].Value = "Rozszerzenie";
	worksheet.Cells[row, 3].Value = "Rozmiar [B]";
	worksheet.Cells[row, 4].Value = "Atrybuty";
	worksheet.Cells[row, 1, row, 4].Style.Font.Bold = true;
	worksheet.Cells[row, 1, row, 4].Style.Fill.PatternType = ExcelFillStyle.Solid;
	worksheet.Cells[row, 1, row, 4].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(221, 235, 247));
	row++;

	WriteRow($"[DIR] {rootPath}", string.Empty, string.Empty, GetAttributesText(rootPath), isDirectory: true);

	WriteEntries(rootPath, currentDepth: 0);
	var lastDataRow = row - 1;
	if (lastDataRow >= 2)
	{
		worksheet.Cells[2, 1, lastDataRow, 4].AutoFilter = true;
		worksheet.Cells[2, 1, lastDataRow, 4].Style.Border.Top.Style = ExcelBorderStyle.Thin;
		worksheet.Cells[2, 1, lastDataRow, 4].Style.Border.Left.Style = ExcelBorderStyle.Thin;
		worksheet.Cells[2, 1, lastDataRow, 4].Style.Border.Right.Style = ExcelBorderStyle.Thin;
		worksheet.Cells[2, 1, lastDataRow, 4].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
	}
	worksheet.View.FreezePanes(3, 1);
	worksheet.Column(1).AutoFit();
	worksheet.Column(2).AutoFit();
	worksheet.Column(3).AutoFit();
	worksheet.Column(4).AutoFit();

	var statisticsWorksheet = package.Workbook.Worksheets.Add("Statystyki");
	CreateStatisticsWorksheet(statisticsWorksheet, targetExtension);
	package.SaveAs(new FileInfo(outputPath));

	void WriteEntries(string currentPath, int currentDepth)
	{
		if (currentDepth > maxDepth)
		{
			return;
		}

		foreach (var dir in GetDirectoriesSafe(currentPath).OrderBy(d => d, StringComparer.OrdinalIgnoreCase))
		{
			var indent = new string(' ', (currentDepth + 1) * 2);
			var dirRow = row;
			WriteRow(
				$"{indent}[DIR] {Path.GetFileName(dir)}",
				string.Empty,
				string.Empty,
				GetAttributesText(dir),
				isDirectory: true);
			WriteEntries(dir, currentDepth + 1);

			var childStartRow = dirRow + 1;
			var childEndRow = row - 1;
			if (childStartRow <= childEndRow)
			{
				var outlineLevel = Math.Min(currentDepth + 1, 8);
				for (var groupedRow = childStartRow; groupedRow <= childEndRow; groupedRow++)
				{
					var groupedExcelRow = worksheet.Row(groupedRow);
					groupedExcelRow.OutlineLevel = outlineLevel;
					groupedExcelRow.Hidden = true;
				}

				worksheet.Row(dirRow).Collapsed = true;
			}
		}

		foreach (var file in GetFilesSafe(currentPath).OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
		{
			var indent = new string(' ', (currentDepth + 1) * 2);
			if (!TryGetFileInfo(file, out var fileInfo))
			{
				continue;
			}

			WriteRow(
				$"{indent}[FILE] {Path.GetFileName(file)}",
				fileInfo.Extension,
				fileInfo.Length.ToString(),
				fileInfo.Attributes.ToString(),
				isDirectory: false);
		}
	}

	void WriteRow(string element, string extension, string size, string attributes, bool isDirectory)
	{
		worksheet.Cells[row, 1].Value = element;
		worksheet.Cells[row, 2].Value = extension;
		worksheet.Cells[row, 3].Value = size;
		worksheet.Cells[row, 4].Value = attributes;

		if (isDirectory)
		{
			var rowRange = worksheet.Cells[row, 1, row, 4];
			rowRange.Style.Font.Bold = true;
			rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid;
			rowRange.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(242, 242, 242));
		}

		row++;
	}

	void CreateStatisticsWorksheet(ExcelWorksheet statistics, string selectedExtension)
	{
		statistics.Cells[1, 1].Value = "Statystyki plikow";
		statistics.Cells[1, 1, 1, 8].Merge = true;
		statistics.Cells[1, 1, 1, 8].Style.Font.Bold = true;
		statistics.Cells[1, 1, 1, 8].Style.Font.Color.SetColor(System.Drawing.Color.White);
		statistics.Cells[1, 1, 1, 8].Style.Fill.PatternType = ExcelFillStyle.Solid;
		statistics.Cells[1, 1, 1, 8].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(47, 84, 150));
		statistics.Cells[1, 1, 1, 8].Style.HorizontalAlignment = ExcelHorizontalAlignment.Center;

		statistics.Cells[2, 1].Value = "Rozszerzenie analizowane:";
		statistics.Cells[2, 2].Value = selectedExtension;
		statistics.Cells[2, 1].Style.Font.Bold = true;

		statistics.Cells[4, 1].Value = "TOP 10 najwiekszych plikow";
		statistics.Cells[4, 1].Style.Font.Bold = true;

		statistics.Cells[5, 1].Value = "Lp.";
		statistics.Cells[5, 2].Value = "Nazwa pliku";
		statistics.Cells[5, 3].Value = "Sciezka";
		statistics.Cells[5, 4].Value = "Rozmiar [B]";
		statistics.Cells[5, 1, 5, 4].Style.Font.Bold = true;
		statistics.Cells[5, 1, 5, 4].Style.Fill.PatternType = ExcelFillStyle.Solid;
		statistics.Cells[5, 1, 5, 4].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(221, 235, 247));

		var allFiles = new List<FileInfo>();
		CollectFiles(rootPath, currentDepth: 0, allFiles);
		var topFiles = allFiles
			.OrderByDescending(file => file.Length)
			.ThenBy(file => file.FullName, StringComparer.OrdinalIgnoreCase)
			.Take(10)
			.ToList();

		var statisticsRow = 6;
		for (var index = 0; index < topFiles.Count; index++)
		{
			var file = topFiles[index];
			statistics.Cells[statisticsRow, 1].Value = index + 1;
			statistics.Cells[statisticsRow, 2].Value = file.Name;
			statistics.Cells[statisticsRow, 3].Value = file.FullName;
			statistics.Cells[statisticsRow, 4].Value = file.Length;
			statisticsRow++;
		}
		var lastTopRow = Math.Max(5, statisticsRow - 1);
		if (lastTopRow >= 5)
		{
			statistics.Cells[5, 1, lastTopRow, 4].AutoFilter = true;
			statistics.Cells[5, 1, lastTopRow, 4].Style.Border.Top.Style = ExcelBorderStyle.Thin;
			statistics.Cells[5, 1, lastTopRow, 4].Style.Border.Left.Style = ExcelBorderStyle.Thin;
			statistics.Cells[5, 1, lastTopRow, 4].Style.Border.Right.Style = ExcelBorderStyle.Thin;
			statistics.Cells[5, 1, lastTopRow, 4].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
		}
		statistics.Cells[6, 4, lastTopRow, 4].Style.Numberformat.Format = "#,##0";

		statistics.Column(1).AutoFit();
		statistics.Column(2).AutoFit();
		statistics.Column(3).Width = 80;
		statistics.Column(4).AutoFit();

		var selectedFiles = allFiles
			.Where(file => string.Equals(file.Extension, selectedExtension, StringComparison.OrdinalIgnoreCase))
			.ToList();
		var selectedCount = selectedFiles.Count;
		var selectedSize = selectedFiles.Sum(file => file.Length);
		var totalCount = allFiles.Count;
		var totalSize = allFiles.Sum(file => file.Length);

		var otherCount = Math.Max(0, totalCount - selectedCount);
		var otherSize = Math.Max(0L, totalSize - selectedSize);

		statistics.Cells[13, 1].Value = $"Udzial rozszerzenia {selectedExtension}";
		statistics.Cells[13, 1].Style.Font.Bold = true;
		statistics.Cells[14, 1].Value = "Kategoria";
		statistics.Cells[14, 2].Value = "Liczba plikow";
		statistics.Cells[14, 3].Value = "Rozmiar [B]";
		statistics.Cells[14, 4].Value = "Udzial ilosciowy";
		statistics.Cells[14, 5].Value = "Udzial powierzchni";
		statistics.Cells[14, 1, 14, 5].Style.Font.Bold = true;
		statistics.Cells[14, 1, 14, 5].Style.Fill.PatternType = ExcelFillStyle.Solid;
		statistics.Cells[14, 1, 14, 5].Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.FromArgb(221, 235, 247));
		statistics.Cells[15, 1].Value = $"Pliki {selectedExtension}";
		statistics.Cells[15, 2].Value = selectedCount;
		statistics.Cells[15, 3].Value = selectedSize;
		statistics.Cells[16, 1].Value = "Pozostale pliki";
		statistics.Cells[16, 2].Value = otherCount;
		statistics.Cells[16, 3].Value = otherSize;
		statistics.Cells[15, 4].Value = totalCount == 0 ? 0d : (double)selectedCount / totalCount;
		statistics.Cells[16, 4].Value = totalCount == 0 ? 0d : (double)otherCount / totalCount;
		statistics.Cells[15, 5].Value = totalSize == 0 ? 0d : (double)selectedSize / totalSize;
		statistics.Cells[16, 5].Value = totalSize == 0 ? 0d : (double)otherSize / totalSize;
		statistics.Cells[14, 1, 16, 5].Style.Border.Top.Style = ExcelBorderStyle.Thin;
		statistics.Cells[14, 1, 16, 5].Style.Border.Left.Style = ExcelBorderStyle.Thin;
		statistics.Cells[14, 1, 16, 5].Style.Border.Right.Style = ExcelBorderStyle.Thin;
		statistics.Cells[14, 1, 16, 5].Style.Border.Bottom.Style = ExcelBorderStyle.Thin;
		statistics.Cells[15, 3, 16, 3].Style.Numberformat.Format = "#,##0";
		statistics.Cells[15, 4, 16, 5].Style.Numberformat.Format = "0.00%";

		var countChart = statistics.Drawings.AddChart("ChartUdzialIlosciowy", eChartType.Pie);
		countChart.Title.Text = $"Udzial ilosciowy ({selectedExtension})";
		countChart.SetPosition(18, 0, 0, 0);
		countChart.SetSize(520, 320);
		countChart.Series.Add(statistics.Cells[15, 2, 16, 2], statistics.Cells[15, 1, 16, 1]);

		var sizeChart = statistics.Drawings.AddChart("ChartUdzialRozmiaru", eChartType.Pie);
		sizeChart.Title.Text = $"Udzial powierzchni ({selectedExtension})";
		sizeChart.SetPosition(18, 0, 6, 0);
		sizeChart.SetSize(520, 320);
		sizeChart.Series.Add(statistics.Cells[15, 3, 16, 3], statistics.Cells[15, 1, 16, 1]);

		statistics.View.FreezePanes(6, 1);
	}

	void CollectFiles(string currentPath, int currentDepth, List<FileInfo> fileCollector)
	{
		if (currentDepth > maxDepth)
		{
			return;
		}

		foreach (var file in GetFilesSafe(currentPath))
		{
			if (TryGetFileInfo(file, out var fileInfo))
			{
				fileCollector.Add(fileInfo);
			}
		}

		if (currentDepth == maxDepth)
		{
			return;
		}

		foreach (var dir in GetDirectoriesSafe(currentPath))
		{
			CollectFiles(dir, currentDepth + 1, fileCollector);
		}
	}

	IEnumerable<string> GetDirectoriesSafe(string path)
	{
		try
		{
			return Directory.GetDirectories(path);
		}
		catch (UnauthorizedAccessException)
		{
			Console.WriteLine($"Brak dostepu do katalogu: {path}");
			return Array.Empty<string>();
		}
		catch (DirectoryNotFoundException)
		{
			Console.WriteLine($"Katalog nie istnieje: {path}");
			return Array.Empty<string>();
		}
		catch (IOException ioEx)
		{
			Console.WriteLine($"Blad odczytu katalogu {path}: {ioEx.Message}");
			return Array.Empty<string>();
		}
	}

	IEnumerable<string> GetFilesSafe(string path)
	{
		try
		{
			return Directory.GetFiles(path);
		}
		catch (UnauthorizedAccessException)
		{
			Console.WriteLine($"Brak dostepu do plikow w katalogu: {path}");
			return Array.Empty<string>();
		}
		catch (DirectoryNotFoundException)
		{
			Console.WriteLine($"Katalog nie istnieje: {path}");
			return Array.Empty<string>();
		}
		catch (IOException ioEx)
		{
			Console.WriteLine($"Blad odczytu plikow w katalogu {path}: {ioEx.Message}");
			return Array.Empty<string>();
		}
	}

	bool TryGetFileInfo(string filePath, out FileInfo fileInfo)
	{
		fileInfo = new FileInfo(filePath);
		try
		{
			_ = fileInfo.Length;
			_ = fileInfo.Attributes;
			return true;
		}
		catch (UnauthorizedAccessException)
		{
			Console.WriteLine($"Brak dostepu do pliku: {filePath}");
			return false;
		}
		catch (FileNotFoundException)
		{
			Console.WriteLine($"Plik nie istnieje: {filePath}");
			return false;
		}
		catch (DirectoryNotFoundException)
		{
			Console.WriteLine($"Katalog pliku nie istnieje: {filePath}");
			return false;
		}
		catch (IOException ioEx)
		{
			Console.WriteLine($"Blad odczytu pliku {filePath}: {ioEx.Message}");
			return false;
		}
	}

	string GetAttributesText(string path)
	{
		try
		{
			return File.GetAttributes(path).ToString();
		}
		catch (UnauthorizedAccessException)
		{
			Console.WriteLine($"Brak dostepu do atrybutow: {path}");
			return "Brak dostepu";
		}
		catch (FileNotFoundException)
		{
			Console.WriteLine($"Nie znaleziono pliku: {path}");
			return "Brak danych";
		}
		catch (DirectoryNotFoundException)
		{
			Console.WriteLine($"Nie znaleziono katalogu: {path}");
			return "Brak danych";
		}
		catch (IOException ioEx)
		{
			Console.WriteLine($"Blad odczytu atrybutow {path}: {ioEx.Message}");
			return "Blad odczytu";
		}
	}
}
