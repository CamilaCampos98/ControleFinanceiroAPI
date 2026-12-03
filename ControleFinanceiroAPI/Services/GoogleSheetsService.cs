using ControleFinanceiroAPI.Models;
using ControleFinanceiroAPI.Options;
using Google.Apis.Auth.OAuth2;
using Google.Apis.Services;
using Google.Apis.Sheets.v4;
using Google.Apis.Sheets.v4.Data;
using Microsoft.Extensions.Options;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

public partial class GoogleSheetsService
{
    static readonly string[] Scopes = { SheetsService.Scope.Spreadsheets };
    static readonly string ApplicationName = "ControleFinanceiro";
    private readonly string SpreadsheetId;
    private readonly string SheetName;
    private readonly string rangeFixo;
    private readonly string CartoesSheet;
    private readonly string FixosTipoSheet;

    private readonly SheetsService _service;
    private int? _ultimoIdLanCache;
    private readonly object _lockId = new();

    public GoogleSheetsService(IOptions<GoogleSheetsOptions> options)
    {
        var googleSheetsOptions = options.Value;

        SpreadsheetId = ResolveSpreadsheetId(googleSheetsOptions);
        SheetName = string.IsNullOrWhiteSpace(googleSheetsOptions.SheetName)
            ? "Controle"
            : googleSheetsOptions.SheetName;
        rangeFixo = string.IsNullOrWhiteSpace(googleSheetsOptions.FixosRange)
            ? "Fixos!A:H"
            : googleSheetsOptions.FixosRange;
        CartoesSheet = string.IsNullOrWhiteSpace(googleSheetsOptions.CartoesSheet)
            ? "Cartoes"
            : googleSheetsOptions.CartoesSheet;
        FixosTipoSheet = string.IsNullOrWhiteSpace(googleSheetsOptions.FixosTipoSheet)
            ? "TiposFixos"
            : googleSheetsOptions.FixosTipoSheet;

        var credential = GetGoogleCredential().CreateScoped(Scopes);

        _service = new SheetsService(new BaseClientService.Initializer
        {
            HttpClientInitializer = credential,
            ApplicationName = ApplicationName
        });
    }

    private static string ResolveSpreadsheetId(GoogleSheetsOptions options)
    {
        var envSpreadsheetId = Environment.GetEnvironmentVariable("GOOGLE_SHEETS_SPREADSHEET_ID");
        if (!string.IsNullOrWhiteSpace(envSpreadsheetId))
            return envSpreadsheetId;

        if (!string.IsNullOrWhiteSpace(options.SpreadsheetId))
            return options.SpreadsheetId;

#if DEBUG
        return "1FHpsx0d2ZJYo4lNBCKK52rPwRd1UKmpzjYhiTTehCYw";
#else
        return "16c4P1KwZfuySZ36HSBKvzrl4ZagEXioD6yDhfQ9fhjM";
#endif
    }

    private static GoogleCredential GetGoogleCredential()
    {
        // Primeiro tenta pegar das variáveis de ambiente (Render ou outro servidor)
        var credentialsJson = Environment.GetEnvironmentVariable("GOOGLE_CREDENTIALS") ?? Environment.GetEnvironmentVariable("GOOGLE_SHEETS_CREDENTIALS_JSON");

        if (!string.IsNullOrEmpty(credentialsJson))
        {
            return GoogleCredential.FromJson(credentialsJson);
        }

        // Caso não encontre na variável, tenta os arquivos locais
        var possiblePaths = new[]
        {
        Environment.GetEnvironmentVariable("GOOGLE_SHEETS_JSON_PATH"), // caminho manual via env
        Path.Combine(Directory.GetCurrentDirectory(), "credentials.json"),
        Path.Combine(Directory.GetCurrentDirectory(), "wwwroot", "credentials.json")
        };

        foreach (var path in possiblePaths)
        {
            if (!string.IsNullOrEmpty(path) && File.Exists(path))
            {
                return GoogleCredential.FromFile(path);
            }
        }

        throw new FileNotFoundException("Credenciais do Google não encontradas. Configure a variável de ambiente 'GOOGLE_SHEETS_CREDENTIALS_JSON' ou coloque o arquivo 'credentials.json' na raiz ou em wwwroot.");
    }

    public IList<IList<object>> ReadData(string range)
    {
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
        var response = request.Execute();
        return response.Values;
    }

    public void WritePurchaseWithInstallments(CompraModel compra)
    {
        try
        {
            var idLan = ObterProximoIdLan();
            compra.idLan = idLan;

            // Tratamento da Fonte
            compra.Fonte = string.IsNullOrWhiteSpace(compra.Fonte) || compra.Fonte == "string"
                ? "Salário"
                : compra.Fonte.Trim();

            // Tratamento da Forma de Pagamento
            if (!string.IsNullOrWhiteSpace(compra.FormaPgto))
            {
                var forma = compra.FormaPgto.Trim().ToUpper();
                if (forma == "D")
                    compra.FormaPgto = "Débito";
                else if (forma == "C")
                    compra.FormaPgto = "Crédito";
                else
                    compra.FormaPgto = forma; // Mantém o que veio, se não for D ou C
            }
            else
            {
                compra.FormaPgto = "Débito"; // Ou outro default se quiser
            }
            var linhas = new List<IList<object>>();
            var totalParcelas = compra.TotalParcelas <= 0 ? 1 : compra.TotalParcelas;
            var parcelaInicial = Math.Clamp(compra.ParcelaInicial <= 0 ? 1 : compra.ParcelaInicial, 1, totalParcelas);
            var quantidadeParcelasParaInserir = totalParcelas - parcelaInicial + 1;
            var valorParcela = compra.ValorTotal / quantidadeParcelasParaInserir;
            for (int i = 0; i < quantidadeParcelasParaInserir; i++)
            {
                var numeroParcela = parcelaInicial + i;
                var dataParcela = GetInstallmentDate(compra, i);
                var parcelaStr = totalParcelas > 1 ? $"{numeroParcela}/{totalParcelas}" : "";

                var mesFaturaParcela = CalcularMesFatura(dataParcela, compra.Cartao, compra.Pessoa);

                linhas.Add(new List<object> {
                        compra.idLan,
                        compra.FormaPgto,
                        parcelaStr,
                        compra.Descricao,
                        valorParcela,
                        mesFaturaParcela,
                        dataParcela.ToString("yyyy-MM-dd"),
                        compra.Pessoa,
                        compra.Fonte,
                        compra.Cartao
                    });
            }

            var valueRange = new ValueRange { Values = linhas };

            var appendRequest = _service.Spreadsheets.Values.Append(
                valueRange,
                SpreadsheetId,
                $"{SheetName}"
            );
            appendRequest.ValueInputOption = SpreadsheetsResource.ValuesResource.AppendRequest.ValueInputOptionEnum.USERENTERED;

            var response = appendRequest.Execute();

            // Opcional: log para confirmar inserção
            Console.WriteLine("Linhas inseridas: " + response.Updates.UpdatedRows);
        }
        catch (Exception ex)
        {

            throw new InvalidOperationException(ex.Message);
        }

    }

    public bool HasMatchingImportedInstallment(CompraModel compra)
        => HasMatchingImportedInstallment(compra, ReadData($"{SheetName}!A:J"));

    public static bool HasMatchingImportedInstallment(CompraModel compra, IList<IList<object>> rows)
    {
        var totalInstallments = Math.Max(1, compra.TotalParcelas);
        var firstInstallment = Math.Clamp(compra.ParcelaInicial, 1, totalInstallments);
        var remaining = totalInstallments - firstInstallment + 1;
        var installmentAmount = compra.ValorTotal / remaining;
        var expected = Enumerable.Range(0, remaining)
            .Select(index => (Date: GetInstallmentDate(compra, index).Date,
                Parcela: totalInstallments > 1 ? $"{firstInstallment + index}/{totalInstallments}" : "1/1"))
            .ToHashSet();

        foreach (var row in rows.Skip(1))
        {
            if (!string.Equals(row.ElementAtOrDefault(7)?.ToString()?.Trim(), compra.Pessoa.Trim(),
                    StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(row.ElementAtOrDefault(9)?.ToString()?.Trim(), compra.Cartao.Trim(),
                    StringComparison.OrdinalIgnoreCase) ||
                !DateTime.TryParseExact(row.ElementAtOrDefault(6)?.ToString()?.Trim(),
                    ["yyyy-MM-dd", "dd/MM/yyyy"], CultureInfo.InvariantCulture, DateTimeStyles.None,
                    out var existingDate) || !expected.Any(item => item.Date == existingDate.Date &&
                    MesmaParcela(row.ElementAtOrDefault(2)?.ToString() ?? "", item.Parcela)) ||
                compra.ExigirDescricaoNaConferencia && !DescricaoRelacionada(
                    row.ElementAtOrDefault(3)?.ToString() ?? "", compra.Descricao))
                continue;

            var amountText = row.ElementAtOrDefault(4)?.ToString() ?? "";
            var culture = amountText.Contains(',') ? CultureInfo.GetCultureInfo("pt-BR") : CultureInfo.InvariantCulture;
            if (decimal.TryParse(amountText, NumberStyles.Currency, culture, out var amount) &&
                Math.Abs(amount - installmentAmount) <= 0.01m)
                return true;
        }

        if (compra.ImportacaoPluggy)
        {
            var lancamentos = rows.Skip(1).Select((row, index) => LerLancamento(row, index + 2))
                .Where(item => item is not null).Cast<LancamentoConferencia>().ToList();
            if (compra.ExigirDescricaoNaConferencia)
                lancamentos = lancamentos.Where(item => DescricaoRelacionada(item.Descricao,
                    compra.Descricao)).ToList();
            var parcela = new ParcelaPluggyConferencia("", compra.Data, installmentAmount,
                compra.Pessoa, compra.Cartao, $"{firstInstallment}/{totalInstallments}", compra.Descricao);
            if (ConferirParcelasPluggy([parcela], lancamentos)[0].Status != "NaoEncontrada")
                return true;
        }

        return false;
    }

    private static DateTime GetInstallmentDate(CompraModel compra, int index) =>
        compra.ImportacaoPluggy && compra.DataCompraOriginal is { } originalDate && compra.TotalParcelas > 1
            ? originalDate.AddMonths(Math.Max(1, compra.ParcelaInicial) - 1 + index)
            : compra.Data.AddMonths(index);


    public void TestConnection()
    {
        var request = _service.Spreadsheets.Get(SpreadsheetId);
        var response = request.Execute();
        Console.WriteLine($"Planilha encontrada: {response.Properties.Title}");
    }

    public int ObterProximoIdLan()
    {
        lock (_lockId)
        {
            if (_ultimoIdLanCache == null)
            {
                var range = $"{SheetName}!A:A";
                var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
                var response = request.Execute();

                var valores = response.Values;

                if (valores == null || valores.Count <= 1)
                {
                    _ultimoIdLanCache = 1;
                    return 1;
                }

                var idList = valores
                    .Skip(1)
                    .Select(l => int.TryParse(l.FirstOrDefault()?.ToString(), out var id) ? id : 0)
                    .Where(id => id > 0);

                _ultimoIdLanCache = idList.Any() ? idList.Max() + 1 : 1;

                return _ultimoIdLanCache.Value;
            }

            _ultimoIdLanCache++;
            return _ultimoIdLanCache.Value;
        }
    }


    public List<SalarioCadastradoDTO> ListarSalariosCadastrados()
    {
        var linhas = ReadData("Config!A1:F");
        if (linhas == null || linhas.Count <= 1)
            return new();

        return linhas.Skip(1)
            .Where(linha =>
            {
                var tipo = linha.ElementAtOrDefault(1)?.ToString()?.Trim();
                return string.Equals(tipo, "Salario", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(tipo, "Salário", StringComparison.OrdinalIgnoreCase);
            })
            .Select(linha =>
            {
                var mesAno = linha.ElementAtOrDefault(3)?.ToString()?.Trim() ?? string.Empty;
                DateTime.TryParseExact(mesAno, new[] { "M/yyyy", "MM/yyyy" },
                    CultureInfo.InvariantCulture, DateTimeStyles.None, out var periodo);
                return new
                {
                    Pessoa = linha.ElementAtOrDefault(0)?.ToString()?.Trim() ?? string.Empty,
                    Periodo = periodo,
                    Valor = ParseDecimal(linha.ElementAtOrDefault(2)?.ToString()),
                    ValorHora = ParseDecimal(linha.ElementAtOrDefault(4)?.ToString()),
                    Extras = ParseDecimal(linha.ElementAtOrDefault(5)?.ToString())
                };
            })
            .Where(linha => !string.IsNullOrWhiteSpace(linha.Pessoa) && linha.Periodo != default)
            .OrderByDescending(linha => linha.Periodo)
            .ThenBy(linha => linha.Pessoa, StringComparer.CurrentCultureIgnoreCase)
            .Select(linha => new SalarioCadastradoDTO
            {
                Pessoa = linha.Pessoa,
                MesAno = linha.Periodo.ToString("MM/yyyy", CultureInfo.InvariantCulture),
                Valor = linha.Valor,
                ValorHora = linha.ValorHora,
                Extras = linha.Extras
            })
            .ToList();
    }

    public void WriteEntradasEFixos(IList<IList<object>> entradas, IList<IList<object>> fixos)
    {
        var planilha = _service.Spreadsheets.Get(SpreadsheetId).Execute();
        var configId = planilha.Sheets.FirstOrDefault(sheet => sheet.Properties.Title == "Config")?.Properties.SheetId
            ?? throw new InvalidOperationException("A aba Config não foi encontrada.");
        var fixosId = planilha.Sheets.FirstOrDefault(sheet => sheet.Properties.Title == "Fixos")?.Properties.SheetId
            ?? throw new InvalidOperationException("A aba Fixos não foi encontrada.");

        static RowData CriarLinha(IList<object> valores, bool salario) => new()
        {
            Values = valores.Select((valor, coluna) =>
            {
                var celula = valor switch
                {
                    DateTime data => new CellData
                    {
                        UserEnteredValue = new ExtendedValue { NumberValue = data.ToOADate() },
                        UserEnteredFormat = new CellFormat
                        {
                            NumberFormat = new NumberFormat { Type = "DATE", Pattern = "dd/MM/yyyy" }
                        }
                    },
                    decimal numero => new CellData { UserEnteredValue = new ExtendedValue { NumberValue = (double)numero } },
                    double numero => new CellData { UserEnteredValue = new ExtendedValue { NumberValue = numero } },
                    long numero => new CellData { UserEnteredValue = new ExtendedValue { NumberValue = numero } },
                    int numero => new CellData { UserEnteredValue = new ExtendedValue { NumberValue = numero } },
                    _ => new CellData { UserEnteredValue = new ExtendedValue { StringValue = valor?.ToString() ?? string.Empty } }
                };
                if (salario ? coluna is 2 or 4 or 5 : coluna == 5)
                {
                    celula.UserEnteredFormat = new CellFormat
                    {
                        NumberFormat = new NumberFormat { Type = "NUMBER", Pattern = "#,##0.00" }
                    };
                }
                return celula;
            }).ToList()
        };

        var requests = new List<Request>
        {
            new()
            {
                AppendCells = new AppendCellsRequest
                {
                    SheetId = configId,
                    Rows = entradas.Select(entrada => CriarLinha(entrada, true)).ToList(),
                    Fields = "userEnteredValue,userEnteredFormat.numberFormat"
                }
            }
        };
        if (fixos.Count > 0)
            requests.Add(new Request { AppendCells = new AppendCellsRequest
            {
                SheetId = fixosId,
                Rows = fixos.Select(fixo => CriarLinha(fixo, false)).ToList(),
                Fields = "userEnteredValue,userEnteredFormat.numberFormat"
            } });

        _service.Spreadsheets.BatchUpdate(new BatchUpdateSpreadsheetRequest { Requests = requests }, SpreadsheetId).Execute();
    }

    public List<VacationPlanRequest> ReadVacationPlans()
    {
        var rows = VacationRows();
        return rows.Skip(1).Where(row => !string.IsNullOrWhiteSpace(row.ElementAtOrDefault(0)?.ToString())).Select(row =>
        {
            var people = System.Text.Json.JsonSerializer.Deserialize<List<VacationPersonPreview>>(
                row.ElementAtOrDefault(4)?.ToString() ?? "[]") ?? new();
            return new VacationPlanRequest
            {
                StartDate = DateTime.ParseExact(row.ElementAtOrDefault(1)?.ToString() ?? "", "yyyy-MM-dd", CultureInfo.InvariantCulture),
                EndDate = DateTime.ParseExact(row.ElementAtOrDefault(2)?.ToString() ?? "", "yyyy-MM-dd", CultureInfo.InvariantCulture),
                Participants = people.Select(person => new VacationParticipant { Person = person.Person, Percent = person.Percent }).ToList()
            };
        }).ToList();
    }

    public (Dictionary<(string Person, string Period), decimal> Losses,
        Dictionary<(string Person, string Period), decimal> Coverage) ReadVacationIncomeAdjustments()
    {
        var losses = new Dictionary<(string Person, string Period), decimal>();
        var coverage = new Dictionary<(string Person, string Period), decimal>();
        foreach (var row in VacationRows().Skip(1).Where(row => !string.IsNullOrWhiteSpace(row.ElementAtOrDefault(0)?.ToString())))
        {
            var people = System.Text.Json.JsonSerializer.Deserialize<List<VacationPersonPreview>>(
                row.ElementAtOrDefault(4)?.ToString() ?? "[]") ?? new();
            foreach (var person in people)
            {
                foreach (var (period, value) in person.LossByPeriod)
                {
                    var key = (person.Person.ToUpperInvariant(), period);
                    losses[key] = losses.GetValueOrDefault(key) + value;
                }
                foreach (var (period, value) in person.IncomeCoverageByPeriod)
                {
                    var key = (person.Person.ToUpperInvariant(), period);
                    coverage[key] = coverage.GetValueOrDefault(key) + value;
                }
            }
        }
        return (losses, coverage);
    }

    private IList<IList<object>> VacationRows()
    {
        var sheet = _service.Spreadsheets.Get(SpreadsheetId).Execute();
        if (!sheet.Sheets.Any(item => item.Properties.Title == "Ferias")) return Array.Empty<IList<object>>();
        var rows = ReadData("Ferias!A1:F") ?? Array.Empty<IList<object>>();
        if (rows.Count == 0 || rows[0].ElementAtOrDefault(0)?.ToString() != "Id" ||
            rows[0].ElementAtOrDefault(4)?.ToString() != "ParticipantesJson")
            throw new InvalidOperationException("A aba Ferias já existe com colunas diferentes das esperadas.");
        return rows;
    }

    public void WriteVacationPlan(VacationPlanRequest request, VacationOptionPreview preview)
    {
        lock (_lockId)
        {
            if (ReadVacationPlans().Any(plan => plan.StartDate.Date <= request.EndDate.Date &&
                plan.EndDate.Date >= request.StartDate.Date && plan.Participants.Any(person =>
                    request.Participants.Any(selected => string.Equals(person.Person, selected.Person,
                        StringComparison.OrdinalIgnoreCase)))))
                throw new InvalidOperationException("Uma das pessoas já possui férias planejadas nesse intervalo.");

            var currentFixedRows = ReadData("Fixos!A1:H") ?? Array.Empty<IList<object>>();
            var availableGuardado = ControleFinanceiroAPI.Services.VacationPlanningService.AvailableGuardado(request,
                currentFixedRows.Skip(1).ToList());
            ControleFinanceiroAPI.Services.VacationPlanningService.ValidateGuardadoTransfers(request, availableGuardado);
            var expectedTransfers = request.UseGuardado
                ? ControleFinanceiroAPI.Services.VacationPlanningService.CalculateAutomaticTransfers(
                    availableGuardado, preview.People) : new List<VacationGuardadoTransfer>();
            if (request.GuardadoTransfers.Count != expectedTransfers.Count ||
                request.GuardadoTransfers.Any(transfer => !expectedTransfers.Any(expected =>
                    expected.RowNumber == transfer.RowNumber && expected.Id == transfer.Id &&
                    expected.VacationAmount == transfer.VacationAmount &&
                    expected.IncomeAmount == transfer.IncomeAmount)))
                throw new InvalidOperationException("O Guardado mudou desde a prévia. Compare as datas novamente.");

            var spreadsheet = _service.Spreadsheets.Get(SpreadsheetId).Execute();
            var vacationId = spreadsheet.Sheets.FirstOrDefault(sheet => sheet.Properties.Title == "Ferias")?.Properties.SheetId;
            if (vacationId == null)
            {
                var created = _service.Spreadsheets.BatchUpdate(new BatchUpdateSpreadsheetRequest
                {
                    Requests = new List<Request> { new() { AddSheet = new AddSheetRequest { Properties = new SheetProperties { Title = "Ferias" } } } }
                }, SpreadsheetId).Execute();
                vacationId = created.Replies[0].AddSheet.Properties.SheetId;
                var header = new ValueRange { Values = new List<IList<object>>
                {
                    new List<object> { "Id", "Inicio", "Fim", "Orcamento", "ParticipantesJson", "CriadoEm" }
                } };
                var update = _service.Spreadsheets.Values.Update(header, SpreadsheetId, "Ferias!A1:F1");
                update.ValueInputOption = SpreadsheetsResource.ValuesResource.UpdateRequest.ValueInputOptionEnum.RAW;
                update.Execute();
            }

            var fixosId = spreadsheet.Sheets.FirstOrDefault(sheet => sheet.Properties.Title == "Fixos")?.Properties.SheetId
                ?? throw new InvalidOperationException("A aba Fixos não foi encontrada.");
            var planId = Guid.NewGuid().ToString("N");
            static RowData Row(params object[] values) => new()
            {
                Values = values.Select(value => value switch
                {
                    DateTime date => new CellData
                    {
                        UserEnteredValue = new ExtendedValue { NumberValue = date.ToOADate() },
                        UserEnteredFormat = new CellFormat { NumberFormat = new NumberFormat { Type = "DATE", Pattern = "dd/MM/yyyy" } }
                    },
                    decimal amount => new CellData { UserEnteredValue = new ExtendedValue { NumberValue = (double)amount } },
                    long number => new CellData { UserEnteredValue = new ExtendedValue { NumberValue = number } },
                    _ => new CellData { UserEnteredValue = new ExtendedValue { StringValue = value?.ToString() ?? "" } }
                }).ToList()
            };

            var planRow = Row(planId, request.StartDate.ToString("yyyy-MM-dd"), request.EndDate.ToString("yyyy-MM-dd"),
                request.Budget, System.Text.Json.JsonSerializer.Serialize(preview.People), DateTimeOffset.UtcNow.ToString("O"));
            var requests = new List<Request> { new() { AppendCells = new AppendCellsRequest
            {
                SheetId = vacationId, Rows = new List<RowData> { planRow }, Fields = "userEnteredValue"
            } } };
            var savings = new List<RowData>();
            foreach (var transfer in request.GuardadoTransfers)
            {
                var match = new { Row = currentFixedRows[transfer.RowNumber - 1], Index = transfer.RowNumber - 1 };
                var remaining = ParseDecimal(match.Row.ElementAtOrDefault(5)?.ToString()) -
                    transfer.VacationAmount - transfer.IncomeAmount;
                requests.Add(new Request { RepeatCell = new RepeatCellRequest
                {
                    Range = new GridRange { SheetId = fixosId, StartRowIndex = match.Index,
                        EndRowIndex = match.Index + 1, StartColumnIndex = 5, EndColumnIndex = 6 },
                    Cell = new CellData { UserEnteredValue = new ExtendedValue { NumberValue = (double)remaining } },
                    Fields = "userEnteredValue"
                } });
                foreach (var (purpose, amount) in new[]
                {
                    ("Guardado para férias", transfer.VacationAmount),
                    ("Guardado para dias sem faturamento", transfer.IncomeAmount)
                })
                {
                    if (amount <= 0) continue;
                    savings.Add(Row(DateTimeOffset.UtcNow.ToUnixTimeMilliseconds() * 1000 + savings.Count,
                        purpose, match.Row.ElementAtOrDefault(2)?.ToString()?.Trim() ?? "",
                        match.Row.ElementAtOrDefault(3)?.ToString()?.Trim() ?? "",
                        match.Row.ElementAtOrDefault(4)?.ToString()?.Trim() ?? "",
                        amount, match.Row.ElementAtOrDefault(6)?.ToString() ?? "Não",
                        match.Row.ElementAtOrDefault(7)?.ToString() ?? ""));
                }
            }
            var today = ControleFinanceiroAPI.Services.VacationPlanningService.TodayBrazil;
            var currentPeriod = new DateTime(today.Year, today.Month, 1)
                .AddMonths(today.Day >= 26 ? 1 : 0);
            foreach (var person in preview.People)
            {
                foreach (var (purpose, remainingTarget, monthlyAmount) in new[]
                {
                    ("Guardado para férias", person.BudgetShare - person.GuardadoAllocated, person.MonthlySaving),
                    ("Guardado para dias sem faturamento",
                        person.LostIncome - person.IncomeGuardadoAllocated, person.IncomeMonthlySaving)
                })
                {
                    decimal saved = 0;
                    for (var index = 0; index < preview.SavingPeriods; index++)
                    {
                        var period = currentPeriod.AddMonths(index);
                        var amount = index == preview.SavingPeriods - 1
                            ? remainingTarget - saved : monthlyAmount;
                        saved += amount;
                        if (amount <= 0) continue;
                        savings.Add(Row(DateTimeOffset.UtcNow.ToUnixTimeMilliseconds() * 1000 + savings.Count,
                            purpose, period.ToString("MM/yyyy", CultureInfo.InvariantCulture), person.Person,
                            period.AddMonths(1).AddDays(14), amount, "Não", ""));
                    }
                }
            }
            if (savings.Count > 0)
                requests.Add(new Request { AppendCells = new AppendCellsRequest
                {
                    SheetId = fixosId, Rows = savings, Fields = "userEnteredValue,userEnteredFormat.numberFormat"
                } });
            _service.Spreadsheets.BatchUpdate(new BatchUpdateSpreadsheetRequest { Requests = requests }, SpreadsheetId).Execute();
        }
    }

    public (bool Success, string Message, List<ResumoPessoaMesDTO>? Data) ResumoGeralPorMes()
    {
        try
        {
            var linhasControle = ReadData("Controle!A1:J");
            var configData = ReadData("Config!A1:F");
            var fixosData = ReadData("Fixos!A1:H");
            var (vacationLosses, vacationCoverage) = ReadVacationIncomeAdjustments();

            if (linhasControle == null || configData == null || fixosData == null)
                return (false, "Dados insuficientes nas planilhas.", null);

            var hoje = DateTime.Today;
            DateTime mesInicio = hoje.Day <= 8 ? new DateTime(hoje.Year, hoje.Month, 1).AddMonths(-1) : new DateTime(hoje.Year, hoje.Month, 1);
            int anoAtual = mesInicio.Year;

            //10 meses a partir de hoje
            var meses = Enumerable.Range(0, 6)
                       .Select(i => mesInicio.AddMonths(i))
                       .ToList();

            var pessoas = configData.Skip(1)
                .Select(l => l.ElementAtOrDefault(0)?.ToString()?.Trim() ?? "")
                .Where(p => !string.IsNullOrWhiteSpace(p))
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .ToList();

            var resultado = new List<ResumoPessoaMesDTO>();

            foreach (var pessoa in pessoas)
            {
                foreach (var dataMes in meses)
                {
                    string mesAnoStr = dataMes.ToString("MM/yyyy");

                    var resumo = GetResumoPorPessoaEPeriodoInternal(pessoa, mesAnoStr, (List<IList<object>>)configData, (List<IList<object>>)fixosData, (List<IList<object>>)linhasControle, vacationLosses, vacationCoverage);
                    if (resumo.Success && resumo.Data != null)
                    {
                        resultado.Add(new ResumoPessoaMesDTO
                        {
                            Pessoa = pessoa,
                            MesAno = mesAnoStr,
                            SaldoRestante = resumo.Data.SaldoRestante,
                            ValorGuardado = resumo.Data.ValorGuardado
                        });
                    }
                }
            }

            return (true, "Sucesso", resultado.OrderBy(x => x.Pessoa).ThenBy(x => x.MesAno).ToList());
        }
        catch (Exception ex)
        {
            return (false, $"Erro: {ex.Message}", null);
        }
    }

    private (bool Success, string Message, dynamic Data) GetResumoPorPessoaEPeriodoInternal(
    string pessoa,
    string mesAno,
    List<IList<object>> configData,
    List<IList<object>> fixosData,
    List<IList<object>> controleData,
    Dictionary<(string Person, string Period), decimal> vacationLosses,
    Dictionary<(string Person, string Period), decimal> vacationCoverage)
    {
        string tratativaAtual = "";
        try
        {
            List<dynamic> configs = new List<dynamic>();
            int linha = 0;

            foreach (var row in configData)
            {
                linha++;

                try
                {
                    var config = new
                    {
                        Pessoa = row[0]?.ToString() ?? "",
                        Fonte = row[1]?.ToString() ?? "",
                        Valor = ParseDecimal(row[2]?.ToString()),
                        mesAno = row[3]?.ToString() ?? "",
                        ValorHora = ParseDecimal(row[4]?.ToString()),
                        Extras = ParseDecimal(row[5]?.ToString())
                    };

                    configs.Add(config);
                }
                catch (Exception ex)
                {
                    var conteudoLinha = string.Join(", ", row.Select(c => c?.ToString() ?? ""));
                    throw new Exception($"Erro ao processar Lista Configs - Linha {linha}: {conteudoLinha}. Detalhe: {ex.Message}", ex);
                }
            }


            linha = 0;
            List<dynamic> fixos = new List<dynamic>();
            foreach (var row in fixosData)
            {
                linha++;
                try
                {
                    var fixo = new
                    {
                        Id = row[0]?.ToString(),
                        Tipo = row[1]?.ToString(),
                        mesAno = row[2]?.ToString(),
                        Pessoa = row[3]?.ToString(),
                        Vencimento = row[4]?.ToString(),
                        Valor = ParseDecimal(row[5]?.ToString()),
                        Pago = row[6]?.ToString(),
                        Dividido = row[7]?.ToString()
                    };
                    fixos.Add(fixo);
                }
                catch (Exception ex)
                {
                    var conteudoLinha = string.Join(", ", row.Select(c => c?.ToString() ?? ""));
                    throw new Exception($"Erro ao processar Lista Fixos - Linha {linha}: {conteudoLinha}. Detalhe: {ex.Message}", ex);
                }

            }

            linha = 0;
            List<dynamic> controle = new List<dynamic>();
            foreach (var row in controleData)
            {

                linha++;
                try
                {
                    var contr = new
                    {
                        IdLan = row[0]?.ToString(),
                        FormaPgto = row[1]?.ToString(),
                        Parcela = row[2]?.ToString(),
                        Compra = row[3]?.ToString(),
                        Valor = ParseDecimal(row[4]?.ToString()),
                        mesAno = row[5]?.ToString(),
                        Data = DateTime.TryParse(row[6]?.ToString(), out var dt) ? dt : DateTime.MinValue,
                        Pessoa = row[7]?.ToString(),
                        Fonte = row[8]?.ToString(),
                        Cartao = row[9]?.ToString()
                    };

                    controle.Add(contr);
                }
                catch (Exception ex)
                {
                    var conteudoLinha = string.Join(", ", row.Select(c => c?.ToString() ?? ""));
                    throw new Exception($"Erro ao processar Lista Controle - Linha {linha}: {conteudoLinha}. Detalhe: {ex.Message}", ex);
                }

            }


            //    // Fechamento fixo por cartão
            //    var fechamentoCartoes = new Dictionary<string, int>
            //{
            //    { "ITAU", 8 },
            //    { "SANTANDER", 9 },
            //    { "BRADESCO", 3 },
            //    { "C&A", 5 },
            //    { "RIACHUELO", 10 }
            //};

            // Mes/Ano
            if (!DateTime.TryParseExact(mesAno, "MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime mesAnoDate))
                throw new Exception("mesAno inválido. Formato esperado: MM/yyyy (ex: 05/2025).");

            //// Função para calcular período da fatura
            //(DateTime inicio, DateTime fim) ObterPeriodoCartao(string cartaoBase)
            //{
            //    cartaoBase = RemoverPalavras(cartaoBase?.ToUpper() ?? "");
            //    if (!fechamentoCartoes.ContainsKey(cartaoBase))
            //        cartaoBase = "OUTROS"; // default
            //    int diaFechamento = fechamentoCartoes.ContainsKey(cartaoBase) ? fechamentoCartoes[cartaoBase] : 1;

            //    // Início: dia seguinte ao fechamento no mês atual
            //    int diasNoMesAtual = DateTime.DaysInMonth(mesAnoDate.Year, mesAnoDate.Month);
            //    int diaInicio = Math.Min(diaFechamento, diasNoMesAtual);
            //    DateTime inicio = new DateTime(mesAnoDate.Year, mesAnoDate.Month, diaInicio).AddDays(1);

            //    // Fim: dia do fechamento no mês seguinte
            //    DateTime mesSeguinte = mesAnoDate.AddMonths(1);
            //    int diasNoMesSeguinte = DateTime.DaysInMonth(mesSeguinte.Year, mesSeguinte.Month);
            //    int diaFim = Math.Min(diaFechamento, diasNoMesSeguinte);
            //    DateTime fim = new DateTime(mesSeguinte.Year, mesSeguinte.Month, diaFim);

            //    return (inicio, fim);
            //}

            // Salário e extras
            var dadosConfig = configs
                .Where(c => c.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase) && c.mesAno == mesAno)
                .ToList();

            decimal salario = dadosConfig.Where(c => c.Fonte.Equals("Salario", StringComparison.OrdinalIgnoreCase)).Sum(c => (decimal)c.Valor);
            decimal extras = dadosConfig.Sum(c => (decimal)c.Extras);

            // Fixos
            decimal fixosPessoa = fixos
                .Where(f => f.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase) && f.mesAno == mesAno)
                .Sum(f => (decimal)f.Valor);

            // Compras da pessoa no período
            var controlePessoa = controle
                                    .Where(c =>
                                        c.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase)
                                        && c.mesAno == mesAno
                                    )
                                    .ToList();


            decimal totalGastoControle = controlePessoa.Sum(c => (decimal)c.Valor);

            // Guardado
            decimal valorGuardado = fixos
                .Where(f => f.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase) &&
                            f.mesAno == mesAno &&
                            f.Tipo?.IndexOf("guardado", StringComparison.OrdinalIgnoreCase) >= 0)
                .Sum(f => (decimal)f.Valor);

            var fixosSemGuardado = fixos
                .Where(f => f.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase) &&
                            f.mesAno == mesAno &&
                            f.Tipo?.IndexOf("guardado", StringComparison.OrdinalIgnoreCase) < 0)
                .Sum(f => (decimal)f.Valor);

            var vacationLoss = vacationLosses.GetValueOrDefault((pessoa.ToUpperInvariant(), mesAno));
            var coverage = vacationCoverage.GetValueOrDefault((pessoa.ToUpperInvariant(), mesAno));
            decimal saldoFinal = (Math.Max(0, salario - vacationLoss) + extras + coverage) - fixosPessoa - totalGastoControle;

            return (true, "Sucesso", new
            {
                SaldoRestante = saldoFinal,
                ValorGuardado = valorGuardado
            });
        }
        catch (Exception ex)
        {
            return (false, $"Erro: {ex.Message}", null);
        }
    }

    public (bool success, string message, object data) GetResumoPorPessoaEPeriodo(string pessoa, string mesAno)
    {
        try
        {
            if (string.IsNullOrEmpty(pessoa))
                throw new Exception("Pessoa é obrigatória.");

            if (!DateTime.TryParseExact(mesAno, "MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime mesAnoDate))
                throw new Exception("mesAno inválido. Formato esperado: MM/yyyy (ex: 05/2025).");

            // Ler dados das planilhas
            var configData = ReadData("Config!A1:L");
            var fixosData = ReadData("Fixos!A1:H");
            var controleData = ReadData("Controle!A1:J");
            var (vacationLosses, vacationCoverage) = ReadVacationIncomeAdjustments();

            // Mapear Config
            var configs = configData.Skip(1).Select(row => new
            {
                Pessoa = row[0].ToString(),
                Fonte = row[1].ToString(),
                Valor = ParseDecimal(row[2].ToString()),
                mesAno = row[3].ToString(),
                ValorHora = decimal.Parse(row[4].ToString()),
                Extras = decimal.Parse(row[5].ToString())
            }).ToList();

            // Mapear Fixos
            var fixos = fixosData.Skip(1).Select(row => new
            {
                Id = row[0].ToString(),
                Tipo = row[1].ToString(),
                mesAno = row[2].ToString(),
                Pessoa = row[3].ToString(),
                Vencimento = row[4].ToString(),
                Valor = ParseDecimal(row[5].ToString()),
                Pago = row[6].ToString(),
                Dividido = row[7].ToString()
            }).ToList();

            // Mapear Controle
            var controle = controleData.Skip(1).Select(row => new
            {
                IdLan = row[0].ToString(),
                FormaPgto = row[1].ToString(),
                Parcela = row[2].ToString(),
                Compra = row[3].ToString(),
                Valor = ParseDecimal(row[4].ToString()),
                mesAno = row[5].ToString(),
                Data = DateTime.Parse(row[6].ToString()),
                Pessoa = row[7].ToString(),
                Fonte = row[8].ToString(),
                Cartao = row[9].ToString()
            }).ToList();


            var fechamentoCartoes = configData
                                        .Skip(1)
                                        .Where(r =>
                                            !string.IsNullOrWhiteSpace(r[0]?.ToString()) &&   // Pessoa
                                            !string.IsNullOrWhiteSpace(r[3]?.ToString())      // MesAno
                                        )
                                        .ToDictionary(
                                            r => $"{r[0].ToString().Trim().ToUpper()}|{r[3].ToString().Trim()}",
                                            r =>
                                            {
                                                var d = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

                                                if (int.TryParse(r[6]?.ToString(), out var itau))
                                                    d["ITAU"] = itau;

                                                if (int.TryParse(r[7]?.ToString(), out var bradesco))
                                                    d["BRADESCO"] = bradesco;

                                                if (int.TryParse(r[8]?.ToString(), out var santander))
                                                    d["SANTANDER"] = santander;

                                                if (int.TryParse(r[9]?.ToString(), out var riachuelo))
                                                    d["RIACHUELO"] = riachuelo;

                                                if (int.TryParse(r[10]?.ToString(), out var cea))
                                                    d["C&A"] = cea;

                                                if (int.TryParse(r[10]?.ToString(), out var outros))
                                                    d["OUTROS"] = outros;

                                                return d;
                                            }
                                        );


            // Função para calcular período da fatura
            (DateTime inicio, DateTime fim) ObterPeriodoCartao(string cartaoBase, string mesAno, string pessoa)
            {
                cartaoBase = RemoverPalavras(cartaoBase?.ToUpper() ?? "");

                var chave = $"{pessoa.Trim().ToUpper()}|{mesAno.Trim()}";

                if (!fechamentoCartoes.TryGetValue(chave, out var fechamentosDoMes))
                    throw new Exception($"Não existe fechamento configurado para {pessoa} em {mesAno}");

                if (!fechamentosDoMes.TryGetValue(cartaoBase, out var diaFechamento))
                    throw new Exception($"Não existe fechamento do cartão {cartaoBase} para {pessoa} em {mesAno}");

                var mesAnoDate = DateTime.ParseExact(
                    mesAno,
                    "MM/yyyy",
                    CultureInfo.InvariantCulture
                );

                // --------- DAQUI PRA BAIXO É IDÊNTICO AO SEU CÓDIGO ANTIGO ---------

                int diasMesAtual = DateTime.DaysInMonth(mesAnoDate.Year, mesAnoDate.Month);
                int diaInicio = Math.Min(diaFechamento, diasMesAtual);

                DateTime inicio = new DateTime(
                    mesAnoDate.Year,
                    mesAnoDate.Month,
                    diaInicio
                ).AddDays(1);

                DateTime mesSeguinte = mesAnoDate.AddMonths(1);

                int diasMesSeguinte = DateTime.DaysInMonth(mesSeguinte.Year, mesSeguinte.Month);
                int diaFim = Math.Min(diaFechamento, diasMesSeguinte);

                DateTime fim = new DateTime(
                    mesSeguinte.Year,
                    mesSeguinte.Month,
                    diaFim
                );

                return (inicio, fim);
            }


            // ----------------------------
            // FILTRAGENS
            // ----------------------------

            // Config da pessoa
            var dadosConfig = configs
                .Where(c => c.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase) && c.mesAno == mesAno)
                .ToList();

            var salarioBase = dadosConfig.Where(c => c.Fonte.Equals("Salario", StringComparison.OrdinalIgnoreCase)).Sum(c => c.Valor);
            var vacationLoss = vacationLosses.GetValueOrDefault((pessoa.ToUpperInvariant(), mesAno));
            var coverage = vacationCoverage.GetValueOrDefault((pessoa.ToUpperInvariant(), mesAno));
            var salario = Math.Max(0, salarioBase - vacationLoss);
            var extra = dadosConfig.Sum(c => c.Extras);

            // Fixos da pessoa
            var fixosPessoa = fixos
                .Where(f => f.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase) && f.mesAno == mesAno)
                .ToList();

            var valorGuardado = fixosPessoa
                .Where(f => f.Tipo?.IndexOf("guardado", StringComparison.OrdinalIgnoreCase) >= 0)
                .Sum(f => f.Valor);

            var gastosFixosSemGuardado = fixosPessoa
                .Where(f => string.IsNullOrWhiteSpace(f.Tipo) ||
                            f.Tipo.IndexOf("guardado", StringComparison.OrdinalIgnoreCase) < 0)
                .Sum(f => f.Valor);

            var controlePessoa = controle
                                 .Where(c =>
                                     c.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase)
                                     && c.mesAno == mesAno
                                 )
                                 .ToList();

            var gastosPorCartaoDict = controlePessoa
                .GroupBy(c => string.IsNullOrEmpty(c.Cartao) ? "Outros" : c.Cartao)
                .ToDictionary(g => g.Key, g => g.Sum(x => x.Valor));

            var resumoPorCartaoTipo =
                                    controle
                                        .Where(c =>
                                            c.mesAno == mesAno &&
                                            !string.IsNullOrEmpty(c.Cartao) &&
                                            (
                                                // cartões que são pessoais
                                                RemoverPalavras(c.Cartao).Equals("BRADESCO", StringComparison.OrdinalIgnoreCase)
                                                || RemoverPalavras(c.Cartao).Equals("C&A", StringComparison.OrdinalIgnoreCase)
                                                || RemoverPalavras(c.Cartao).Equals("RIACHUELO", StringComparison.OrdinalIgnoreCase)
                                                    ? c.Pessoa.Equals(pessoa, StringComparison.OrdinalIgnoreCase)
                                                    : true
                                            )
                                        )
                                        .GroupBy(c =>
                                        {
                                            var cartaoBase = RemoverPalavras(c.Cartao).ToUpper();

                                            var tipo =
                                                c.Cartao.Contains("Adicional", StringComparison.OrdinalIgnoreCase)
                                                    ? "Adicional"
                                                    : c.Cartao.Contains("Titular", StringComparison.OrdinalIgnoreCase)
                                                        ? "Titular"
                                                        : "Outro";

                                            return new { Cartao = cartaoBase, Tipo = tipo };
                                        })
                                        .Select(g => new CartaoTipoResumo
                                        {
                                            Cartao = g.Key.Cartao,
                                            Tipo = g.Key.Tipo,
                                            Valor = g.Sum(x => x.Valor)
                                        })
                                        .ToList();

            // ordem preferida dos cartões
            var preferredOrder = new[] { "ITAU", "SANTANDER", "RIACHUELO", "C&A", "BRADESCO" };

            // índice rápido para lookup
            var preferredIndex = preferredOrder
                .Select((name, idx) => new { Key = RemoverPalavras(name).ToUpper(), Index = idx })
                .ToDictionary(x => x.Key, x => x.Index);

            // aplica a ordenação
            resumoPorCartaoTipo = resumoPorCartaoTipo
                .OrderBy(r =>
                {
                    var key = RemoverPalavras(r.Cartao).ToUpper();
                    return preferredIndex.TryGetValue(key, out var idx) ? idx : int.MaxValue;
                })
                .ThenBy(r => r.Tipo == "Adicional" ? 0 : r.Tipo == "Titular" ? 1 : 2) // Adicional antes de Titular, depois Outro
                .ToList();


            // ----------------------------
            // RESULTADO FINAL
            // ----------------------------

            var totalGastoPessoa = controlePessoa.Sum(c => c.Valor);
            var saldoFinal = (salario + extra + coverage) - gastosFixosSemGuardado - valorGuardado - totalGastoPessoa;

            var resultado = new
            {
                Pessoa = pessoa,
                Periodo = mesAno,
                Salario = salario,
                ReceitaNaoFaturadaFerias = vacationLoss,
                CoberturaDiasSemFaturamento = coverage,
                Extras = extra,
                GastosFixos = gastosFixosSemGuardado,
                ValorGuardado = valorGuardado,
                TotalGasto = totalGastoPessoa,
                SaldoRestante = saldoFinal,
                SaldoCritico = saldoFinal < 0,
                Compras = controlePessoa.Select(c => new Dictionary<string, object>
                {
                    ["IdLan"] = c.IdLan,
                    ["FormaPgto"] = c.FormaPgto,
                    ["Parcela"] = c.Parcela,
                    ["Compra"] = c.Compra,
                    ["Valor"] = c.Valor,
                    ["MesAno"] = c.mesAno,
                    ["Data"] = c.Data,
                    ["Pessoa"] = c.Pessoa,
                    ["Fonte"] = c.Fonte,
                    ["Cartao"] = c.Cartao
                }).ToList(),
                ResumoPorCartao = gastosPorCartaoDict,          // Total do cartão (geral)
                ResumoPorCartaoTipo = resumoPorCartaoTipo
                                    .ToList()
            };

            return (true, "Sucesso", resultado);
        }
        catch (Exception ex)
        {
            return (false, ex.Message, null);
        }
    }

    public async Task DeletarLinhaPorIdAsync(string id, string nomeBase)
    {
        try
        {
            // Passo 1: Obtemos todas as linhas da aba
            var range = $"{nomeBase}!A:H";
            var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
            var response = await request.ExecuteAsync();
            var valores = response.Values;

            if (valores == null || valores.Count == 0)
                return;

            // Passo 2: Identificamos as linhas que têm o id na primeira coluna (coluna A)
            var linhasParaExcluir = new List<int>();
            for (int i = 0; i < valores.Count; i++)
            {
                if (valores[i].Count > 0 && valores[i][0]?.ToString() == id)
                {
                    // Salvamos o índice real da linha na planilha (linha 1-based)
                    linhasParaExcluir.Add(i + 1);
                }
            }

            if (!linhasParaExcluir.Any())
                return;

            // Passo 3: Excluímos as linhas de baixo para cima
            linhasParaExcluir.Sort();
            linhasParaExcluir.Reverse();

            foreach (var linha in linhasParaExcluir)
            {
                var deleteRequest = new Request
                {
                    DeleteDimension = new DeleteDimensionRequest
                    {
                        Range = new DimensionRange
                        {
                            SheetId = await ObterSheetIdPorNome(nomeBase),
                            Dimension = "ROWS",
                            StartIndex = linha - 1, // zero-based
                            EndIndex = linha       // exclusive
                        }
                    }
                };

                var batchRequest = new BatchUpdateSpreadsheetRequest
                {
                    Requests = new List<Request> { deleteRequest }
                };

                await _service.Spreadsheets.BatchUpdate(batchRequest, SpreadsheetId).ExecuteAsync();
            }
        }
        catch (Exception ex)
        {
            // Logue ou trate o erro conforme necessário
            Console.WriteLine($"Erro ao excluir linhas com ID '{id}': {ex.Message}");
            throw;
        }
    }

    private async Task<int> ObterSheetIdPorNome(string nomeAba)
    {
        var spreadsheet = await _service.Spreadsheets.Get(SpreadsheetId).ExecuteAsync();
        var sheet = spreadsheet.Sheets.FirstOrDefault(s => s.Properties.Title.Equals(nomeAba, StringComparison.OrdinalIgnoreCase));

        if (sheet == null)
            throw new Exception($"A aba '{nomeAba}' não foi encontrada na planilha.");

        return (int)sheet.Properties.SheetId;
    }

    public int? ObterIndiceDaLinhaPorId(string idLan)
    {
        var linhas = ReadData($"{SheetName}!A:J"); // Ajuste o range conforme sua planilha

        if (linhas == null || linhas.Count <= 1)
            return null;

        var header = linhas[0];
        int indexIdLan = header
            .Select((valor, index) => new { valor, index })
            .FirstOrDefault(x => (x.valor?.ToString()?.Trim() ?? "").Equals("IdLan", StringComparison.OrdinalIgnoreCase))
            ?.index ?? -1;

        if (indexIdLan == -1)
            return null; // Coluna IdLan não encontrada

        for (int i = 1; i < linhas.Count; i++)
        {
            var linha = linhas[i];
            var idValor = linha.ElementAtOrDefault(indexIdLan)?.ToString()?.Trim();

            if (idValor == idLan)
            {
                return i + 1; // Soma 1 porque o índice na planilha começa em 1 (linha real)
            }
        }

        return null;
    }
    public bool EditarCompraNaPlanilha(string idLan, EditarCompraRequest request)
    {
        var indiceLinha = ObterIndiceDaLinhaPorId(idLan);

        if (indiceLinha == null)
            return false;

        var dadosAtualizados = new List<object?>
                                {
                                    request.IdLan,
                                    request.FormaPgto,
                                    request.Parcela,
                                    request.Compra,
                                    request.Valor,
                                    request.MesAno,
                                    request.Data?.ToString("dd/MM/yyyy"),
                                    request.Pessoa,
                                    request.Fonte == "" ? "Salario" : request.Fonte,
                                    request.Cartao

                                };

        var range = $"{SheetName}!A{indiceLinha}:J{indiceLinha}";

        AtualizaCompra(range, new List<IList<object?>> { dadosAtualizados });

        return true;
    }

    public void AtualizaCompra(string range, IList<IList<object>> values)
    {
        var request = _service.Spreadsheets.Values.Update(
            new Google.Apis.Sheets.v4.Data.ValueRange() { Values = values },
            SpreadsheetId,
            range);

        request.ValueInputOption = SpreadsheetsResource.ValuesResource.UpdateRequest.ValueInputOptionEnum.USERENTERED;
        request.Execute();
    }

    public static string RemoverPalavras(string texto)
    {
        if (string.IsNullOrEmpty(texto))
            return texto;

        var palavrasParaRemover = new List<string> { "Titular", "Adicional" };

        foreach (var palavra in palavrasParaRemover)
        {
            texto = System.Text.RegularExpressions.Regex.Replace(
                texto,
                System.Text.RegularExpressions.Regex.Escape(palavra),
                "",
                System.Text.RegularExpressions.RegexOptions.IgnoreCase);
        }

        return texto.Trim();
    }

    public decimal ParseDecimal(string? input)
    {
        if (string.IsNullOrWhiteSpace(input))
            return 0;

        input = input.Replace("R$", "").Trim();
        input = input.Replace(" ", "");

        // Trata o caso comum: número no formato BR (ex: "1.380,00")
        if (input.Contains(","))
        {
            // Remove separador de milhar (.) e troca vírgula decimal por ponto
            input = input.Replace(".", "").Replace(",", ".");
        }
        else
        {
            // Remove separador de milhar (,) se houver
            input = input.Replace(",", "");
        }

        if (decimal.TryParse(input, NumberStyles.Any, CultureInfo.InvariantCulture, out var valor))
            return valor;

        return 0;
    }

    public void WriteEntrada(List<object> entrada)
    {
        var pessoa = entrada.ElementAtOrDefault(0)?.ToString()?.Trim() ?? string.Empty;
        var mesAno = entrada.ElementAtOrDefault(3)?.ToString()?.Trim() ?? string.Empty;

        var linhaCompleta = entrada.Take(6).ToList();
        while (linhaCompleta.Count < 6)
            linhaCompleta.Add(string.Empty);

        var fechamentos = ObterFechamentosParaNovaEntrada(pessoa, mesAno);
        linhaCompleta.AddRange(fechamentos);

        var valueRange = new ValueRange { Values = new List<IList<object>> { linhaCompleta } };

        var appendRequest = _service.Spreadsheets.Values.Append(
            valueRange, SpreadsheetId, "Config!A:L");

        appendRequest.ValueInputOption = SpreadsheetsResource.ValuesResource.AppendRequest.ValueInputOptionEnum.USERENTERED;
        appendRequest.Execute();

    }

    private List<object> ObterFechamentosParaNovaEntrada(string pessoa, string mesAno)
    {
        var vazios = Enumerable.Repeat<object>(string.Empty, 6).ToList();
        if (string.IsNullOrWhiteSpace(pessoa) ||
            !DateTime.TryParseExact(mesAno, "MM/yyyy", CultureInfo.InvariantCulture, DateTimeStyles.None, out var periodoNovo))
        {
            return vazios;
        }

        var configuracoes = ReadData("Config!A1:L")
            .Skip(1)
            .Where(linha => string.Equals(
                linha.ElementAtOrDefault(0)?.ToString()?.Trim(),
                pessoa,
                StringComparison.OrdinalIgnoreCase))
            .Select(linha => new
            {
                Linha = linha,
                PeriodoValido = DateTime.TryParseExact(
                    linha.ElementAtOrDefault(3)?.ToString()?.Trim(),
                    "MM/yyyy",
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.None,
                    out var periodo),
                Periodo = periodo
            })
            .Where(x => x.PeriodoValido)
            .ToList();

        var origem = configuracoes
            .Where(x => x.Periodo < periodoNovo)
            .OrderByDescending(x => x.Periodo)
            .FirstOrDefault()
            ?? configuracoes
                .OrderBy(x => Math.Abs((x.Periodo.Year - periodoNovo.Year) * 12 + x.Periodo.Month - periodoNovo.Month))
                .FirstOrDefault();

        if (origem == null)
            return vazios;

        return Enumerable.Range(6, 6)
            .Select(indice => origem.Linha.ElementAtOrDefault(indice) ?? string.Empty)
            .Cast<object>()
            .ToList();
    }

    public bool PessoaTemEntradaCadastrada(string pessoa, string mesFatura)
    {
        var range = "Config!A:D"; // A = Pessoa, D = MesAno
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
        var response = request.Execute();
        var valores = response.Values;

        if (valores == null || valores.Count <= 1)
            return false;

        foreach (var linha in valores.Skip(1))
        {
            var pessoaPlanilha = linha.ElementAtOrDefault(0)?.ToString()?.Trim() ?? "";
            var mesAnoPlanilha = linha.ElementAtOrDefault(3)?.ToString()?.Trim() ?? "";

            if (string.Equals(pessoaPlanilha, pessoa, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(mesAnoPlanilha, mesFatura, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private IList<IList<object>> ObterConfigPeriodo()
    {
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, "Config!A1:L");
        var response = request.Execute();
        return response.Values ?? new List<IList<object>>();
    }
    public string CalcularMesFatura(DateTime dataCompra, string cartao, string pessoa)
    {
        try
        {
            var configData = ObterConfigPeriodo();

            var offsets = new[] { 0, -1, 1 };

            foreach (var i in offsets)
            {
                var mesTeste = new DateTime(
                    dataCompra.Year,
                    dataCompra.Month,
                    1
                ).AddMonths(i);

                var mesAno = mesTeste.ToString("MM/yyyy");

                var (inicio, fim) = ObterPeriodoCartao(
                    configData,
                    cartao,
                    mesAno,
                    pessoa
                );

                if (dataCompra.Date >= inicio.Date &&
                    dataCompra.Date <= fim.Date)
                {
                    return mesAno;
                }
            }

            throw new Exception(
                $"Não foi possível determinar a fatura da compra em {dataCompra:dd/MM/yyyy} para o cartão {cartao}."
            );
        }
        catch (Exception ex)
        {

            throw new InvalidOperationException(ex.Message);
        }

    }



    /// <summary>
    /// Calcula o mes/ano da competência financeira, onde o mês vira no dia 08.
    /// </summary>
    public string ObterMesAnoCompetencia(DateTime data)
    {
        // Se o dia da data for menor que 8, volta para o mês anterior
        var mes = data.Day >= 4 || data.Day >= 8 ? data.Month : data.AddMonths(-1).Month;
        var ano = data.Day >= 4 || data.Day >= 8 ? data.Year : data.AddMonths(-1).Year;

        return $"{mes:D2}/{ano}";
    }

    // Busca entrada pelo nome da pessoa e mês
    public Dictionary<string, string>? GetEntradaPorPessoaEMes(string pessoa, string mesAno)
    {
        var range = "Config!A:F";
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
        var response = request.Execute();
        var values = response.Values;

        if (values == null || values.Count == 0)
            return null;

        // Supondo que a primeira linha é cabeçalho
        for (int i = 1; i < values.Count; i++)
        {
            var row = values[i];
            if (row.Count >= 6)
            {
                var pessoaCell = row[0]?.ToString();
                var mesAnoCell = row[3]?.ToString();

                if (string.Equals(pessoaCell, pessoa, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(mesAnoCell, mesAno, StringComparison.OrdinalIgnoreCase))
                {
                    return new Dictionary<string, string>
                    {
                        ["Pessoa"] = pessoaCell ?? "",
                        ["Fonte"] = row[1]?.ToString() ?? "",
                        ["Valor"] = row[2]?.ToString() ?? "0",
                        ["MesAno"] = mesAnoCell ?? "",
                        ["ValorHora"] = row[4]?.ToString() ?? "0",
                        ["Extras"] = row[5]?.ToString() ?? "0",
                        ["Linha"] = i.ToString()
                    };
                }
            }
        }

        return null;
    }


    // Atualiza a coluna Extras da entrada existente para pessoa e mês
    public void AtualizarExtrasEntrada(string pessoa, string mesAno, decimal novosExtras)
    {
        var entrada = GetEntradaPorPessoaEMes(pessoa, mesAno);
        if (entrada == null)
            throw new Exception("Entrada não encontrada para atualização.");

        int linha = int.Parse(entrada["Linha"]);
        int planilhaLinha = linha + 1; // Conta o cabeçalho da planilha

        string cell = $"F{planilhaLinha}"; // coluna F = Extras

        var valueRange = new ValueRange
        {
            Values = new List<IList<object>> { new List<object> { novosExtras } }
        };

        var updateRequest = _service.Spreadsheets.Values.Update(valueRange, SpreadsheetId, $"Config!{cell}");
        updateRequest.ValueInputOption = SpreadsheetsResource.ValuesResource.UpdateRequest.ValueInputOptionEnum.USERENTERED;
        updateRequest.Execute();
    }

    public (DateTime inicio, DateTime fim) ObterPeriodoCortePorCartao(DateTime dataReferencia, string cartao)
    {
        int diaInicio = 8;
        int diaFim = 7;

        switch (cartao.Trim().ToUpperInvariant())
        {
            case "ITAÚ":
            case "ITAU":
                diaInicio = 8;
                diaFim = 7;
                break;
            case "BRADESCO":
                diaInicio = 5;
                diaFim = 4;
                break;
            case "SANTANDER":
                diaInicio = 11;
                diaFim = 10;
                break;
            default:
                diaInicio = 8;
                diaFim = 7;
                break;
        }

        // Define o mês base para o início da competência
        DateTime dataBase = dataReferencia.Day >= diaInicio
            ? new DateTime(dataReferencia.Year, dataReferencia.Month, diaInicio)
            : new DateTime(dataReferencia.AddMonths(-1).Year, dataReferencia.AddMonths(-1).Month, diaInicio);

        // fim é diaFim do mês seguinte ao mês base
        DateTime fim = new DateTime(dataBase.Year, dataBase.Month, 1).AddMonths(1); // primeiro dia do próximo mês
        fim = new DateTime(fim.Year, fim.Month, diaFim);

        return (dataBase, fim);
    }

    public async Task<List<string>> GetCartoesAsync()
    {
        var range = $"{CartoesSheet}!A2:A"; // Exemplo: começa da célula A2 (ignora cabeçalho)
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
        var response = await request.ExecuteAsync();
        var values = response.Values;

        var result = new List<string>();
        if (values != null && values.Count > 0)
        {
            foreach (var row in values)
            {
                result.Add(row[0].ToString());
            }
        }

        return result;
    }

    #region FIXOS

    public async Task DeletarLinha(int rowIndex)
    {
        var request = _service.Spreadsheets.Values.Clear(new ClearValuesRequest(), SpreadsheetId, $"{"Fixos"}!A{rowIndex}:H{rowIndex}");
        await request.ExecuteAsync();
    }
    public async Task AdicionarLinhas(IList<IList<object>> valores)
    {
        var valueRange = new ValueRange
        {
            Values = valores
        };

        var appendRequest = _service.Spreadsheets.Values.Append(valueRange, SpreadsheetId, rangeFixo);
        appendRequest.ValueInputOption = SpreadsheetsResource.ValuesResource.AppendRequest.ValueInputOptionEnum.USERENTERED;
        await appendRequest.ExecuteAsync();
    }

    public async Task InserirLinhaAsync(LinhaGastoModel model)
    {
        var valores = new List<IList<object>>
                    {
                        new List<object>
                        {
                            model.Id,
                            model.Tipo,
                            model.MesAno,
                            model.Pessoa,
                            model.Vencimento,
                            model.Valor.ToString(),
                            model.Pago == false ? "Não" : "Sim",
                            model.Dividido
                        }
                    };

        await AdicionarLinhas(valores);
    }

    public async Task<IList<IList<object>>> ObterValores()
    {
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, rangeFixo);
        var response = await request.ExecuteAsync();
        return response.Values;
    }

    public async Task AtualizarLinha(int linhaNumero, IList<object> valores)
    {
        var range = $"Fixos!A{linhaNumero}:H{linhaNumero}"; // faixa da linha completa, ajuste colunas se quiser
        var valueRange = new ValueRange
        {
            Values = new List<IList<object>> { valores }
        };

        var updateRequest = _service.Spreadsheets.Values.Update(valueRange, SpreadsheetId, range);
        updateRequest.ValueInputOption = SpreadsheetsResource.ValuesResource.UpdateRequest.ValueInputOptionEnum.USERENTERED;
        await updateRequest.ExecuteAsync();
    }

    public (bool Success, string Message, LinhaGastoModel? Data) GetLinhaPorId(string id)
    {
        try
        {
            var linhas = ReadData(rangeFixo);

            if (linhas == null || linhas.Count <= 1)
                return (false, "Nenhum dado encontrado na planilha.", null);

            var header = linhas[0];

            for (int i = 1; i < linhas.Count; i++)
            {
                var linha = linhas[i];

                var idLinha = linha.ElementAtOrDefault(0)?.ToString()?.Trim() ?? "";

                if (idLinha.Equals(id, StringComparison.OrdinalIgnoreCase))
                {
                    var gasto = new LinhaGastoModel
                    {
                        Id = Convert.ToInt64(idLinha),
                        Tipo = linha.ElementAtOrDefault(1)?.ToString() ?? "",
                        MesAno = linha.ElementAtOrDefault(2)?.ToString() ?? "",
                        Pessoa = linha.ElementAtOrDefault(3)?.ToString() ?? "",
                        Vencimento = linha.ElementAtOrDefault(4)?.ToString(),
                        Valor = ParseDecimal(linha.ElementAtOrDefault(5)?.ToString()),
                        Pago = (linha.ElementAtOrDefault(6)?.ToString()?.Trim().ToLower() == "true"),
                        Dividido = linha.ElementAtOrDefault(7)?.ToString()
                    };

                    return (true, "Linha encontrada com sucesso.", gasto);
                }
            }

            return (false, "Linha não encontrada.", null);
        }
        catch (Exception ex)
        {
            return (false, $"Erro ao acessar a planilha: {ex.Message}", null);
        }
    }

    public async Task<bool> AtualizarLinhaPorIdAsync(string id, decimal novoValor, string Dividido)
    {
        // Lê todas as linhas da aba
        var linhas = ReadData(rangeFixo);

        if (linhas == null || linhas.Count <= 1)
            return false;

        var header = linhas[0]; // Cabeçalho

        // Procura a linha pelo ID (assumindo que ID está na coluna 0)
        for (int i = 1; i < linhas.Count; i++)
        {
            var linha = linhas[i];
            var idLinha = linha.ElementAtOrDefault(0)?.ToString()?.Trim();

            if (string.Equals(idLinha, id, StringComparison.OrdinalIgnoreCase))
            {
                int numeroDaLinhaNaPlanilha = i + 1; // +1 porque a contagem na planilha começa em 1

                // Garante que a linha tenha pelo menos 7 colunas
                while (linha.Count < 8)
                    linha.Add("");

                // Atualiza o valor na coluna 5 (índice 5, que é a 6ª coluna → "Valor")
                linha[5] = novoValor.ToString(CultureInfo.InvariantCulture).ToString();
                linha[7] = Dividido;

                await AtualizarLinha(numeroDaLinhaNaPlanilha, linha);
                return true;
            }
        }

        return false; // Não encontrou o ID
    }

    public async Task<List<string>> GetFixosTipoAsync()
    {
        var range = $"{FixosTipoSheet}!A2:A"; // Exemplo: começa da célula A2 (ignora cabeçalho)
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
        var response = await request.ExecuteAsync();
        var values = response.Values;

        var result = new List<string>();
        if (values != null && values.Count > 0)
        {
            foreach (var row in values)
            {
                result.Add(row[0].ToString());
            }
        }

        return result;
    }

    #endregion

    public (DateTime inicio, DateTime fim) ObterPeriodoCartao(
     IList<IList<object>> configData,
     string cartaoBase,
     string mesAno,
     string pessoa)
    {
        if (string.IsNullOrWhiteSpace(pessoa))
            throw new ArgumentException("Pessoa é obrigatória.", nameof(pessoa));

        if (!DateTime.TryParseExact(
                mesAno,
                "MM/yyyy",
                CultureInfo.InvariantCulture,
                DateTimeStyles.None,
                out var mesAnoDate))
        {
            throw new ArgumentException("Mês/ano inválido. Use o formato MM/yyyy.", nameof(mesAno));
        }

        cartaoBase = RemoverPalavras(cartaoBase?.ToUpperInvariant() ?? string.Empty);
        if (string.IsNullOrWhiteSpace(cartaoBase))
            throw new ArgumentException("Cartão é obrigatório.", nameof(cartaoBase));

        var fechamentoCartoes = configData
            .Skip(1)
            .Where(r =>
                !string.IsNullOrWhiteSpace(r.ElementAtOrDefault(0)?.ToString()) &&
                DateTime.TryParseExact(
                    r.ElementAtOrDefault(3)?.ToString()?.Trim(),
                    "MM/yyyy",
                    CultureInfo.InvariantCulture,
                    DateTimeStyles.None,
                    out _))
            .Select(r => new
            {
                Chave = $"{r.ElementAtOrDefault(0)?.ToString()?.Trim().ToUpperInvariant()}|{r.ElementAtOrDefault(3)?.ToString()?.Trim()}",
                Linha = r
            })
            .GroupBy(x => x.Chave, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(
                grupo => grupo.Key,
                grupo =>
                {
                    var d = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
                    var colunas = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
                    {
                        ["ITAU"] = 6,
                        ["BRADESCO"] = 7,
                        ["SANTANDER"] = 8,
                        ["RIACHUELO"] = 9,
                        ["C&A"] = 10,
                        ["OUTROS"] = 11
                    };

                    foreach (var coluna in colunas)
                    {
                        var valor = grupo
                            .Reverse()
                            .Select(x => x.Linha.ElementAtOrDefault(coluna.Value)?.ToString())
                            .FirstOrDefault(x => int.TryParse(x, out var dia) && dia is >= 1 and <= 31);

                        if (int.TryParse(valor, out var diaFechamento))
                            d[coluna.Key] = diaFechamento;
                    }

                    return d;
                },
                StringComparer.OrdinalIgnoreCase);

        var pessoaKey = pessoa.Trim().ToUpperInvariant();

        var chaveAtual = $"{pessoaKey}|{mesAno.Trim()}";
        var configuracoesDaPessoa = fechamentoCartoes
            .Where(x => x.Key.StartsWith(pessoaKey + "|", StringComparison.OrdinalIgnoreCase))
            .Select(x => new
            {
                x.Key,
                x.Value,
                Mes = DateTime.ParseExact(x.Key.Split('|')[1], "MM/yyyy", CultureInfo.InvariantCulture)
            })
            .Where(x => x.Value.ContainsKey(cartaoBase))
            .ToList();

        var configuracaoEscolhida = configuracoesDaPessoa
            .FirstOrDefault(x => string.Equals(x.Key, chaveAtual, StringComparison.OrdinalIgnoreCase))
            ?? configuracoesDaPessoa
                .Where(x => x.Mes <= mesAnoDate)
                .OrderByDescending(x => x.Mes)
                .FirstOrDefault()
            ?? configuracoesDaPessoa
                .OrderBy(x => x.Mes)
                .FirstOrDefault();

        if (configuracaoEscolhida == null ||
            !configuracaoEscolhida.Value.TryGetValue(cartaoBase, out var diaFechamento))
            throw new Exception($"Não existe fechamento do cartão {cartaoBase} para {pessoa}");

        return CalcularPeriodoFatura(mesAnoDate, diaFechamento, cartaoBase, pessoa);
    }


    public async Task<List<UsuarioModel>> ObterUsuariosAsync()
    {
        var range = "usuarios!A2:B"; // Assume primeira linha como header
        var request = _service.Spreadsheets.Values.Get(SpreadsheetId, range);
        var response = await request.ExecuteAsync();

        var result = new List<UsuarioModel>();
        foreach (var row in response.Values)
        {
            if (row.Count >= 2)
                result.Add(new UsuarioModel
                {
                    Usuario = row[0].ToString(),
                    Senha = row[1].ToString()
                });
        }

        return result;
    }

    public async Task<HashSet<string>> GetComprasAsync(string pessoaFiltro)
    {
        var request = _service.Spreadsheets.Values.Get(
            SpreadsheetId,
            $"{SheetName}!A:J");

        var response = await request.ExecuteAsync();
        var values = response.Values;

        var result = new HashSet<string>();

        if (values == null || values.Count <= 1)
            return result;

        var pessoaFiltroNorm = pessoaFiltro.Trim().ToUpperInvariant();

        // pula cabeçalho
        for (int i = 1; i < values.Count; i++)
        {
            var row = values[i];

            // Colunas conforme sua planilha:
            // E = Valor  -> index 4
            // G = Data   -> index 6
            // H = Pessoa -> index 7

            var valorStr = row.Count > 4 ? row[4]?.ToString() : null;
            var dataStr = row.Count > 6 ? row[6]?.ToString() : null;
            var pessoa = row.Count > 7 ? row[7]?.ToString() : null;

            if (string.IsNullOrWhiteSpace(valorStr) ||
                string.IsNullOrWhiteSpace(dataStr) ||
                string.IsNullOrWhiteSpace(pessoa))
                continue;

            // 👉 filtra pela pessoa já aqui
            if (!pessoa.Trim().ToUpperInvariant().Equals(pessoaFiltroNorm))
                continue;

            if (!DateTime.TryParse(dataStr, out var data))
                continue;

            if (!decimal.TryParse(
                    valorStr,
                    System.Globalization.NumberStyles.Any,
                    new System.Globalization.CultureInfo("pt-BR"),
                    out var valor))
                continue;

            var chave =
                $"{pessoa.Trim().ToUpperInvariant()}|" +
                $"{data:yyyy-MM-dd}|" +
                $"{valor.ToString(System.Globalization.CultureInfo.InvariantCulture)}";

            result.Add(chave);
        }

        return result;
    }

    internal class CartaoTipoResumo
    {
        public string? Cartao { get; set; }
        public string? Tipo { get; set; }
        public decimal Valor { get; set; }
    }
    public class ResumoPessoaDTO
    {
        public string Pessoa { get; set; } = "";
        public decimal SaldoRestante { get; set; }
        public string UltimaCompra { get; set; } = "-";
        public string DescricaoUltimaCompra { get; set; } = "-";
    }
}


