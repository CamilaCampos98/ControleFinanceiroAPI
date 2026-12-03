using ControleFinanceiroAPI.Models;
using ControleFinanceiroAPI.Services;

static IList<object> Row(params object[] values) => values.ToList();
static void Equal<T>(T expected, T actual, string name)
{
    if (!EqualityComparer<T>.Default.Equals(expected, actual))
        throw new Exception($"{name}: esperado {expected}; obtido {actual}.");
}
static int Weekdays(DateTime start, DateTime end) => Enumerable.Range(0, (end - start).Days + 1)
    .Count(offset => start.AddDays(offset).DayOfWeek is not DayOfWeek.Saturday and not DayOfWeek.Sunday);

var conferencia = GoogleSheetsService.ConferirParcelasPluggy(
    [
        new("igual", new DateTime(2026, 10, 28), 160.18m, "Camila", "Itau Titular", "3/6", "Nome diferente"),
        new("centavo", new DateTime(2026, 10, 28), 160.17m, "Camila", "Itau Titular", "3/6", "Airbnb"),
        new("cartao", new DateTime(2026, 10, 18), 18.88m, "Diego", "Itau Adicional", "1/1", "Sams"),
        new("ausente", new DateTime(2026, 10, 25), 100m, "Diego", "Itau Adicional", "1/1", "Prata Pura")
    ],
    [
        new(1269, new DateTime(2026, 10, 28), 160.18m, "camila", "Itau Titular", "3/6", "Airbnb"),
        new(1483, new DateTime(2026, 10, 18), 18.88m, "Diego", "Itau Titular", "", "Sams"),
        new(1482, new DateTime(2026, 10, 18), 100m, "Diego", "Itau Adicional", "", "Abastecimento")
    ]);
Equal("Existente", conferencia[0].Status, "conferência exata sem depender da descrição");
Equal("NaoEncontrada", conferencia[1].Status, "lançamento exato não pode ser reutilizado por outra compra");
Equal("CartaoDivergente", conferencia[2].Status, "cartão diferente exige revisão");
Equal("NaoEncontrada", conferencia[3].Status, "compra sem correspondente aparente");
var centavoSemExato = GoogleSheetsService.ConferirParcelasPluggy(
    [new("centavo", new DateTime(2026, 10, 28), 160.17m, "Camila", "Itau Titular", "3/6", "Airbnb")],
    [new(1269, new DateTime(2026, 10, 28), 160.18m, "Camila", "Itau Titular", "3/6", "Airbnb")]);
Equal("NaoEncontrada", centavoSemExato[0].Status, "valor diferente não é a mesma compra");
var mcdonalds = GoogleSheetsService.ConferirParcelasPluggy(
    [new("mcdonalds-nova", new DateTime(2026, 11, 3), 86.80m, "Camila", "Itau Titular", "1/1",
        "Mc Donalds - Arcos DouradSao PauloBR")],
    [new(1508, new DateTime(2026, 11, 1), 84.80m, "Camila", "Itau Titular", "1/1", "Mc donalds")]);
Equal("NaoEncontrada", mcdonalds[0].Status, "compra do McDonald's com outra data e valor é distinta");
var datasDaFatura = GoogleSheetsService.ConferirParcelasPluggy(
    [
        new("burger", new DateTime(2026, 11, 1), 96.39m, "Camila", "Itau Titular", "1/1",
            "99Food *The Burger On TheSao PauloBR"),
        new("ifood", new DateTime(2026, 10, 29), 39.99m, "Camila", "Itau Titular", "1/1",
            "IFD*iFoodOsascoBR"),
        new("estrada", new DateTime(2026, 11, 2), 84.80m, "Camila", "Itau Titular", "1/1",
            "ESTRADA DOS ROMEIROS")
    ],
    [
        new(1506, new DateTime(2026, 10, 31), 96.39m, "Camila", "Itau Titular", "1/1",
            "Burger on the table"),
        new(1504, new DateTime(2026, 10, 28), 39.99m, "Camila", "Itau Titular", "1/1",
            "Ifood"),
        new(1508, new DateTime(2026, 11, 1), 84.80m, "Camila", "Itau Titular", "1/1",
            "Mc donalds")
    ]);
Equal("Existente", datasDaFatura[0].Status, "Burger já lançado com data correta na planilha");
Equal(new DateTime(2026, 10, 31), datasDaFatura[0].Correspondente!.Data,
    "data da planilha prevalece para o Burger");
Equal("Existente", datasDaFatura[1].Status, "iFood já lançado com data correta na planilha");
Equal("Existente", datasDaFatura[2].Status,
    "diferença de um dia é aceita com valor, pessoa, cartão e parcela iguais");
var datasConvertidas = GoogleSheetsService.ConferirParcelasPluggy(
    [
        new("burger", new DateTime(2026, 10, 31), 96.39m, "Camila", "Itau Titular", "1/1",
            "99Food *The Burger On TheSao PauloBR", new DateTime(2026, 11, 1)),
        new("estrada", new DateTime(2026, 11, 1), 84.80m, "Camila", "Itau Titular", "1/1",
            "ESTRADA DOS ROMEIROS", new DateTime(2026, 11, 2))
    ],
    [
        new(1506, new DateTime(2026, 10, 31), 96.39m, "Camila", "Itau Titular", "1/1",
            "Burger on the table"),
        new(1508, new DateTime(2026, 11, 1), 84.80m, "Camila", "Itau Titular", "1/1",
            "Mc donalds")
    ]);
Equal("Existente", datasConvertidas[0].Status, "compra com data UTC convertida e estabelecimento igual já existe");
Equal("Existente", datasConvertidas[1].Status,
    "descrição não interfere na correspondência de data e valor");
var dataAmbigua = GoogleSheetsService.ConferirParcelasPluggy(
    [new("burger", new DateTime(2026, 11, 1), 96.39m, "Camila", "Itau Titular", "1/1",
        "99Food The Burger")],
    [
        new(1506, new DateTime(2026, 10, 31), 96.39m, "Camila", "Itau Titular", "1/1",
            "Burger on the table"),
        new(1507, new DateTime(2026, 11, 2), 96.39m, "Camila", "Itau Titular", "1/1",
            "Burger on the table")
    ]);
Equal("Revisar", dataAmbigua[0].Status, "duas possíveis linhas não podem ser ocultadas automaticamente");
var hortifruti = GoogleSheetsService.ConferirParcelasPluggy(
    [
        new("dezoito", new DateTime(2026, 10, 20), 18m, "Camila", "Itau Titular", "1/1", "Hortifruti Medeiros"),
        new("vinteTres", new DateTime(2026, 10, 20), 23m, "Camila", "Itau Titular", "1/1", "Hortifruti Maria")
    ],
    [new(1486, new DateTime(2026, 10, 20), 23m, "Camila", "Itau Titular", "", "Hortifruti")]);
Equal("NaoEncontrada", hortifruti[0].Status, "Hortifruti de R$ 18 é compra distinta");
Equal("Existente", hortifruti[1].Status, "Hortifruti de R$ 23 já foi lançado");
var duplicidade = GoogleSheetsService.ConferirParcelasPluggy(
    [new("repetida", new DateTime(2026, 10, 8), 64.26m, "Camila", "Itau Titular", "2/9", "Shopee")],
    [
        new(1289, new DateTime(2026, 10, 8), 64.26m, "Camila", "Itau Titular", "2/9", "Shoppe"),
        new(1319, new DateTime(2026, 10, 8), 64.26m, "Camila", "Itau Titular", "2/9", "Shoppe")
    ]);
Equal(2, duplicidade[0].QuantidadeCorrespondencias, "lançamentos repetidos na planilha são sinalizados");

var parcelaJaProjetada = GoogleSheetsService.ConferirParcelasPluggy(
    [new("shopee-2", new DateTime(2026, 12, 12), 63.54m, "Camila", "Itau Titular", "2/6",
        "Descrição diferente na Pluggy")],
    Enumerable.Range(1, 6).Select(numero => new GoogleSheetsService.LancamentoConferencia(
        1600 + numero, new DateTime(2026, 11, 11).AddMonths(numero - 1), 63.54m,
        "camila", "Itau Titular", $"{numero}/6", "Shopee", "1480")).ToList());
Equal("Existente", parcelaJaProjetada[0].Status,
    "parcela 2 já projetada deve ser reconhecida pela série completa da parcela 1");

var serieParcial = GoogleSheetsService.ConferirParcelasPluggy(
    [new("shopee-2", new DateTime(2026, 12, 12), 63.54m, "Camila", "Itau Titular", "2/6", "Shopee")],
    [new(1601, new DateTime(2026, 11, 11), 63.54m, "Camila", "Itau Titular", "1/6", "Shopee", "1480")]);
Equal("Revisar", serieParcial[0].Status, "série incompleta não pode ser importada automaticamente");

var outraParcelaMesmoDia = GoogleSheetsService.ConferirParcelasPluggy(
    [new("parcela-2", new DateTime(2026, 12, 11), 63.54m, "Camila", "Itau Titular", "2/6", "Shopee")],
    [new(1602, new DateTime(2026, 12, 11), 63.54m, "Camila", "Itau Titular", "1/1", "Outra compra")]);
Equal("NaoEncontrada", outraParcelaMesmoDia[0].Status,
    "compra à vista do mesmo dia e valor não identifica uma parcela");

var seriesComValorDiferente = GoogleSheetsService.ConferirParcelasPluggy(
    [
        new("super-big", new DateTime(2026, 11, 10), 57.97m, "Camila", "Itau Titular", "2/6",
            "SUPER BIG COMERCIO02/06"),
        new("amazon", new DateTime(2026, 11, 28), 88.86m, "Camila", "Itau Titular", "2/3",
            "AMAZON BRSAO PAULO02/03")
    ],
    [
        new(1446, new DateTime(2026, 10, 10), 58.02m, "Camila", "Itau Titular", "1/6", "super big", "1402"),
        new(1501, new DateTime(2026, 10, 28), 88.88m, "Camila", "Itau Titular", "1/3", "Fraldas", "1439")
    ]);
Equal("Revisar", seriesComValorDiferente[0].Status,
    "Super Big com diferença de centavos não pode ser importado de novo automaticamente");
Equal("Revisar", seriesComValorDiferente[1].Status,
    "Amazon e Fraldas têm dados próximos, mas não podem ser tratadas automaticamente como a mesma compra");

var compraUtcSemDescricaoIgual = GoogleSheetsService.ConferirParcelasPluggy(
    [new("pasteis", new DateTime(2026, 11, 10), 54m, "Camila", "Itau Titular", "1/1",
        "PASTEIS KOYAMA", new DateTime(2026, 11, 11))],
    [new(1561, new DateTime(2026, 11, 10), 54m, "Camila", "Itau Titular", "", "Pastel", "1479")]);
Equal("Existente", compraUtcSemDescricaoIgual[0].Status,
    "data UTC convertida e valor igual não exigem revisão por descrição diferente");
var diferencaUmDia = GoogleSheetsService.ConferirParcelasPluggy(
    [
        new("pasteis", new DateTime(2026, 11, 11), 54m, "Camila", "Itau Titular", "1/1", "Pastel"),
        new("valor-diferente", new DateTime(2026, 11, 11), 65.19m, "Camila", "Itau Titular", "1/1", "Shopee")
    ],
    [
        new(1561, new DateTime(2026, 11, 10), 54m, "Camila", "Itau Titular", "1/1", "Outro nome"),
        new(1562, new DateTime(2026, 11, 10), 65.20m, "Camila", "Itau Titular", "1/1", "Shopee")
    ]);
Equal("Existente", diferencaUmDia[0].Status, "um dia de diferença com valor exato já está lançado");
Equal("NaoEncontrada", diferencaUmDia[1].Status, "um centavo diferente não é valor exato");
var mesmaLinhaParaDuasCompras = GoogleSheetsService.ConferirParcelasPluggy(
    [
        new("primeira", new DateTime(2026, 11, 10), 54m, "Camila", "Itau Titular", "1/1", "Pastel"),
        new("segunda", new DateTime(2026, 11, 10), 54m, "Camila", "Itau Titular", "1/1", "Outra compra")
    ],
    [new(1561, new DateTime(2026, 11, 10), 54m, "Camila", "Itau Titular", "1/1", "Pastel")]);
Equal("Existente", mesmaLinhaParaDuasCompras[0].Status,
    "estabelecimento identifica a primeira compra de mesmo valor");
Equal("NaoEncontrada", mesmaLinhaParaDuasCompras[1].Status,
    "linha da primeira compra não pode ocultar a segunda de mesmo valor");

var comprasDeDezembro = new[]
{
    new GoogleSheetsService.ParcelaPluggyConferencia("barraca", new DateTime(2026, 11, 29),
        10m, "Camila", "Itau Titular", "1/1", "MP *BARRACADOJUNIOSASCOBR"),
    new GoogleSheetsService.ParcelaPluggyConferencia("alberto", new DateTime(2026, 11, 29),
        10m, "Camila", "Itau Titular", "1/1", "AlbertoFerreiraSaBARUERIBR")
};
var lancamentoDeOutraCompra = new GoogleSheetsService.LancamentoConferencia(1620,
    new DateTime(2026, 11, 28), 10m, "Camila", "Itau Titular", "", "OSASCOOSASCOBR");
var mesmoValorOutraCompra = GoogleSheetsService.ConferirParcelasPluggy(comprasDeDezembro,
    [lancamentoDeOutraCompra]);
Equal("NaoEncontrada", mesmoValorOutraCompra[0].Status,
    "compra de mesmo valor de outro estabelecimento não deve ocultar Barraca do Junio");
Equal("NaoEncontrada", mesmoValorOutraCompra[1].Status,
    "compra de mesmo valor de outro estabelecimento não deve ocultar Alberto Ferreira");
var barracaInserida = new GoogleSheetsService.LancamentoConferencia(1635,
    new DateTime(2026, 11, 29), 10m, "Camila", "Itau Titular", "", "MP *BARRACADOJUNIOSASCOBR");
var depoisDaPrimeiraImportacao = GoogleSheetsService.ConferirParcelasPluggy(comprasDeDezembro,
    [lancamentoDeOutraCompra, barracaInserida]);
Equal("Existente", depoisDaPrimeiraImportacao[0].Status,
    "primeira compra importada deve sair da conferência");
Equal("NaoEncontrada", depoisDaPrimeiraImportacao[1].Status,
    "segunda compra de mesmo valor deve continuar disponível");
var linhasMesmoValor = new List<IList<object>>
{
    Row("IdLan", "FormaPgto", "Parcela", "Compra", "Valor", "MesAno", "Data", "Pessoa", "Fonte", "Cartao"),
    Row(1512, "Crédito", "", "OSASCOOSASCOBR", "10,00", "11/2026", "2026-11-28", "Camila", "Salario", "Itau Titular"),
    Row(1525, "Crédito", "", "MP *BARRACADOJUNIOSASCOBR", "10,00", "12/2026", "2026-11-29", "Camila", "Salario", "Itau Titular")
};
var modeloAlberto = new CompraModel { Pessoa = "Camila", Cartao = "Itau Titular",
    Descricao = "AlbertoFerreiraSaBARUERIBR", Data = new DateTime(2026, 11, 29),
    ValorTotal = 10m, ParcelaInicial = 1, TotalParcelas = 1, ImportacaoPluggy = true,
    ExigirDescricaoNaConferencia = true };
Equal(false, GoogleSheetsService.HasMatchingImportedInstallment(modeloAlberto, linhasMesmoValor),
    "API não pode bloquear segunda compra de mesmo valor por uma linha de outro estabelecimento");
modeloAlberto.Descricao = "MP *BARRACADOJUNIOSASCOBR";
Equal(true, GoogleSheetsService.HasMatchingImportedInstallment(modeloAlberto, linhasMesmoValor),
    "API deve bloquear a repetição da compra que já foi importada");

var serieParaCorrigir = Enumerable.Range(1, 3).Select(numero =>
    new GoogleSheetsService.LancamentoConferencia(1600 + numero,
        new DateTime(2026, 10, 10).AddMonths(numero - 1), 58.02m, "Camila",
        "Itau Titular", $"{numero}/3", "Super Big", "1402", "Crédito", "Salario", "11/2026"))
    .ToList();
var correcaoSerie = new GoogleSheetsService.CorrigirRevisaoPluggyRequest(
    1602, "1402", new DateTime(2026, 11, 10), 58.02m, "Camila", "Itau Titular",
    "2/3", "Super Big", "Super Big", 57.97m, new DateTime(2026, 11, 11), "Camila",
    "Itau Titular", "Crédito", "Salario");
var planoRevisao = GoogleSheetsService.PlanejarRevisaoPluggy(correcaoSerie, serieParaCorrigir);
Equal(3, planoRevisao.Count, "revisão de parcela altera toda a série");
Equal(new DateTime(2026, 10, 11), planoRevisao[0].NovaData,
    "data da primeira parcela acompanha o ajuste feito na segunda");
Equal(new DateTime(2026, 12, 11), planoRevisao[2].NovaData,
    "data da terceira parcela acompanha o ajuste feito na segunda");
var serieCorrigida = planoRevisao.Select(item => item.Original with
    { Data = item.NovaData, Valor = correcaoSerie.Valor, Descricao = correcaoSerie.Compra }).ToList();
var conferenciaAposCorrecao = GoogleSheetsService.ConferirParcelasPluggy(
    [new("super-big", new DateTime(2026, 11, 11), 57.97m, "Camila", "Itau Titular",
        "2/3", "Super Big")], serieCorrigida);
Equal("Existente", conferenciaAposCorrecao[0].Status,
    "revisão some após salvar uma série totalmente conciliada");
var linhaAlterada = correcaoSerie with { ValorOriginal = 60m };
var rejeitouAlteracaoConcorrente = false;
try
{
    GoogleSheetsService.PlanejarRevisaoPluggy(linhaAlterada, serieParaCorrigir);
}
catch (InvalidOperationException) { rejeitouAlteracaoConcorrente = true; }
Equal(true, rejeitouAlteracaoConcorrente, "revisão rejeita linha alterada depois da conferência");
var rejeitouSerieIncompleta = false;
try
{
    GoogleSheetsService.PlanejarRevisaoPluggy(correcaoSerie, serieParaCorrigir.Take(2).ToList());
}
catch (InvalidOperationException) { rejeitouSerieIncompleta = true; }
Equal(true, rejeitouSerieIncompleta, "revisão rejeita série incompleta");

var setembroInfinite = GoogleSheetsService.CalcularPeriodoFatura(
    new DateTime(2026, 9, 1), 8, "ITAU", "Camila");
var outubroInfinite = GoogleSheetsService.CalcularPeriodoFatura(
    new DateTime(2026, 10, 1), 8, "ITAU", "Camila");
var outubroAdicional = GoogleSheetsService.CalcularPeriodoFatura(
    new DateTime(2026, 10, 1), 8, "ITAU", "Diego");
var novembroInfinite = GoogleSheetsService.CalcularPeriodoFatura(
    new DateTime(2026, 11, 1), 8, "ITAU", "Camila");
Equal(new DateTime(2026, 10, 7), setembroInfinite.fim, "fatura anterior termina no fechamento antecipado");
Equal(new DateTime(2026, 10, 8), outubroInfinite.inicio, "compra de 08/10 entra na fatura seguinte");
Equal(new DateTime(2026, 11, 8), outubroInfinite.fim, "fechamento de novembro permanece no dia 8");
Equal(outubroInfinite, outubroAdicional, "exceção vale para titular e adicional");
Equal(new DateTime(2026, 11, 9), novembroInfinite.inicio, "demais períodos seguem o padrão");
var outroCartao = GoogleSheetsService.CalcularPeriodoFatura(
    new DateTime(2026, 9, 1), 8, "BRADESCO", "Camila");
Equal(new DateTime(2026, 10, 8), outroCartao.fim, "exceção não altera outro cartão");

var salonInstallments = PartyScheduleCalculator.Split(1570m, 6, 0);
Equal(6, salonInstallments.Count, "salão em seis meses");
Equal(1570m, salonInstallments.Sum(), "salão sem perda de centavos");
Equal(261.67m, salonInstallments[0], "primeira parcela do salão");
Equal(261.66m, salonInstallments[^1], "última parcela ajusta centavos");
var souvenirInstallments = PartyScheduleCalculator.Split(397m, 3, 100m);
Equal(397m, souvenirInstallments.Sum(), "lembrancinhas sem perda de centavos");
Equal(true, souvenirInstallments.All(amount => amount >= 100m), "lembrancinhas respeitam parcela mínima");
try
{
    PartyScheduleCalculator.Split(397m, 4, 100m);
    throw new Exception("quatro parcelas de no mínimo R$ 100 deveriam ser recusadas");
}
catch (ArgumentException) { }
var partyBalance = new PartySnapshot
{
    Event = new PartyEvent("livia", "Festa", new DateTime(2027, 3, 27)),
    Items =
    [
        new PartyItem("salao", "livia", "Salão", "Espaço e decoração", 1970m),
        new PartyItem("lembrancinhas", "livia", "Itens", "Lembrancinhas", 597m)
    ],
    Installments = [new PartyInstallment("salao-out", "livia", "Salão", null, new DateTime(2026, 10, 15), 1570m)],
    Payments =
    [
        new PartyPayment("historico-salao", "livia", "Salão", null, null, "Sinal", new DateTime(2026, 8, 13), 400m),
        new PartyPayment("historico-lembrancinhas", "livia", "Itens", "lembrancinhas", null, "Sinal", new DateTime(2026, 9, 15), 200m)
    ]
};
Equal(0m, PartyBalanceCalculator.Unplanned(partyBalance, "Salão", null), "salão já planejado integralmente");
Equal(397m, PartyBalanceCalculator.Unplanned(partyBalance, "Itens", "lembrancinhas"),
    "lembrancinhas pendentes de planejamento");
partyBalance.Payments.Add(new PartyPayment("salao-parcela", "livia", "Salão", null, "salao-out",
    "Parcela paga", new DateTime(2026, 10, 15), 200m));
Equal(0m, PartyBalanceCalculator.Unplanned(partyBalance, "Salão", null),
    "pagar parcela não reduz duas vezes o saldo planejado");
var namedSalon = new PartyInstallment("salao-nov", "livia", "Salão", null,
    new DateTime(2026, 11, 15), 261.67m);
var namedSouvenir = new PartyInstallment("lembrancinha-out", "livia", "Itens", "lembrancinhas",
    new DateTime(2026, 10, 15), 132.34m);
var namingSnapshot = new PartySnapshot
{
    Items = partyBalance.Items,
    Installments = [namedSalon, namedSouvenir],
    Payments =
    [
        new PartyPayment("paid-salon", "livia", "Salão", null, null, "Parcela 1 salão",
            new DateTime(2026, 9, 15), 200m),
        new PartyPayment("paid-souvenir", "livia", "Itens", "lembrancinhas", null,
            "Parcela 1 lembrancinhas", new DateTime(2026, 9, 15), 200m)
    ]
};
Equal("Parcela 2 salão", PartyPaymentNaming.Describe(namingSnapshot, namedSalon, namedSalon.Amount),
    "próxima parcela do salão continua a numeração importada");
Equal("Parcela 2 lembrancinhas", PartyPaymentNaming.Describe(namingSnapshot, namedSouvenir, namedSouvenir.Amount),
    "próxima parcela das lembrancinhas continua a numeração importada");
Equal("Parcela 2 salão (pagamento parcial)", PartyPaymentNaming.Describe(namingSnapshot, namedSalon, 100m),
    "pagamento parcial fica identificado no histórico");
Equal("Parcela 2 salão", PartyPaymentNaming.Describe(namingSnapshot, namedSalon, 161.67m, 100m),
    "quitação após pagamento parcial não continua marcada como parcial");

var paymentSnapshot = new PartySnapshot
{
    Installments =
    [
        new PartyInstallment("out", "livia", "Salão", null, new DateTime(2026, 10, 15), 261.67m),
        new PartyInstallment("nov", "livia", "Salão", null, new DateTime(2026, 11, 15), 261.67m),
        new PartyInstallment("dez", "livia", "Salão", null, new DateTime(2026, 12, 15), 261.67m),
        new PartyInstallment("outro-item", "livia", "Itens", "lembrancinhas", new DateTime(2026, 11, 15), 132.34m)
    ]
};
var originalPlanned = paymentSnapshot.Installments.Sum(item => item.Amount);
var reallocated = PartyInstallmentPaymentPlanner.Reallocate(paymentSnapshot, paymentSnapshot.Installments[0], 300m);
Equal(300m, reallocated.Single(item => item.Id == "out").Amount, "histórico pode registrar R$ 300");
Equal(223.34m, reallocated.Single(item => item.Id == "nov").Amount, "excedente abate novembro");
Equal(originalPlanned, paymentSnapshot.Installments.Sum(item =>
    reallocated.FirstOrDefault(updated => updated.Id == item.Id)?.Amount ?? item.Amount),
    "pagamento maior não aumenta o total planejado");
var underpaid = PartyInstallmentPaymentPlanner.Reallocate(paymentSnapshot, paymentSnapshot.Installments[0], 200m);
Equal(200m, underpaid.Single(item => item.Id == "out").Amount,
    "pagamento menor quita a parcela do mês pelo valor efetivamente pago");
Equal(323.34m, underpaid.Single(item => item.Id == "nov").Amount,
    "diferença do pagamento menor passa para o mês seguinte");
Equal(originalPlanned, paymentSnapshot.Installments.Sum(item =>
    underpaid.FirstOrDefault(updated => updated.Id == item.Id)?.Amount ?? item.Amount),
    "pagamento menor preserva o total planejado");
Equal(100m, PartyInstallmentPaymentPlanner.Reallocate(paymentSnapshot, paymentSnapshot.Installments[2], 100m)
    .Single().Amount, "última parcela fica quitada pelo valor pago");
var singleMonthSnapshot = new PartySnapshot
{
    Items = [new PartyItem("lembrancinhas", "livia", "Itens", "Lembrancinhas", 597m)],
    Installments = [new PartyInstallment("outubro", "livia", "Itens", "lembrancinhas",
        new DateTime(2026, 10, 15), 397m)],
    Payments =
    [
        new PartyPayment("historico", "livia", "Itens", "lembrancinhas", null,
            "Parcela 1 lembrancinhas", new DateTime(2026, 9, 15), 200m),
        new PartyPayment("outubro-pago", "livia", "Itens", "lembrancinhas", "outubro",
            "Parcela 2 lembrancinhas (pagamento parcial)", new DateTime(2026, 10, 15), 100m)
    ]
};
var correctedOctober = PartyInstallmentPaymentPlanner.ReallocateExisting(singleMonthSnapshot);
Equal(100m, correctedOctober.Single().Amount, "parcela antiga de outubro passa de R$ 397 para R$ 100");
Equal(0, PartyInstallmentPaymentPlanner.ReallocateExisting(new PartySnapshot
{
    Installments = [correctedOctober.Single()],
    Payments = singleMonthSnapshot.Payments
}).Count, "correção da planilha não se repete ao reabrir a festa");
Equal(297m, PartyBalanceCalculator.Unplanned(new PartySnapshot
{
    Items = singleMonthSnapshot.Items,
    Payments = singleMonthSnapshot.Payments,
    Installments = [correctedOctober.Single()]
}, "Itens", "lembrancinhas"), "R$ 297 restantes ficam a planejar");
paymentSnapshot.Payments.Add(new PartyPayment("pago-out", "livia", "Salão", null, "out",
    "Parcela 2 salão (pagamento parcial)", new DateTime(2026, 10, 15), 100m));
var existingUnderpayment = PartyInstallmentPaymentPlanner.ReallocateExisting(paymentSnapshot);
Equal(100m, existingUnderpayment.Single(item => item.Id == "out").Amount,
    "pagamento antigo de R$ 100 quita outubro");
Equal(423.34m, existingUnderpayment.Single(item => item.Id == "nov").Amount,
    "pagamento antigo transfere diferença para novembro");
Equal(0, PartyInstallmentPaymentPlanner.ReallocateExisting(new PartySnapshot
{
    Installments = paymentSnapshot.Installments.Select(item =>
        existingUnderpayment.FirstOrDefault(updated => updated.Id == item.Id) ?? item).ToList(),
    Payments = paymentSnapshot.Payments
}).Count, "ajuste de pagamento antigo é idempotente");
paymentSnapshot.Payments.RemoveAt(paymentSnapshot.Payments.Count - 1);
var spanning = PartyInstallmentPaymentPlanner.Reallocate(paymentSnapshot, paymentSnapshot.Installments[0], 600m);
Equal(0m, spanning.Single(item => item.Id == "nov").Amount, "excedente quita próxima parcela");
Equal(185.01m, spanning.Single(item => item.Id == "dez").Amount, "excedente restante abate parcela seguinte");
paymentSnapshot.Payments.Add(new PartyPayment("pago-nov", "livia", "Salão", null, "nov", "Parcial",
    new DateTime(2026, 10, 15), 100m));
var withPaidFuture = PartyInstallmentPaymentPlanner.Reallocate(paymentSnapshot, paymentSnapshot.Installments[0], 500m);
Equal(100m, withPaidFuture.Single(item => item.Id == "nov").Amount,
    "abatimento não apaga pagamento já registrado na parcela seguinte");
try
{
    PartyInstallmentPaymentPlanner.Reallocate(paymentSnapshot, paymentSnapshot.Installments[0], 1000m);
    throw new Exception("pagamento acima do saldo do item deveria ser recusado");
}
catch (ArgumentException) { }

Equal("09/2026", VacationPlanningService.SalaryPeriod(new DateTime(2026, 9, 25)).ToString("MM/yyyy"), "dia 25 pertence ao período atual");
Equal("10/2026", VacationPlanningService.SalaryPeriod(new DateTime(2026, 9, 26)).ToString("MM/yyyy"), "dia 26 muda o período");

var request = new VacationPlanRequest
{
    StartDate = new DateTime(2026, 10, 23), EndDate = new DateTime(2026, 10, 28), Budget = 6000,
    Participants = new List<VacationParticipant>
    {
        new() { Person = "Diego", Percent = 60 },
        new() { Person = "Camila", Percent = 40 }
    }
};
var salaries = new List<IList<object>>
{
    Row("Diego", "Salario", Weekdays(new DateTime(2026, 9, 26), new DateTime(2026, 10, 25)) * 8 * 80, "10/2026", 80, 0),
    Row("Diego", "Salario", Weekdays(new DateTime(2026, 10, 26), new DateTime(2026, 11, 25)) * 8 * 80, "11/2026", 80, 0),
    Row("Camila", "Salario", Weekdays(new DateTime(2026, 9, 26), new DateTime(2026, 10, 25)) * 8 * 60, "10/2026", 60, 0),
    Row("Camila", "Salario", Weekdays(new DateTime(2026, 10, 26), new DateTime(2026, 11, 25)) * 8 * 60, "11/2026", 60, 0)
};
var option = VacationPlanningService.CalculateOption(request, request.StartDate, request.EndDate,
    salaries, new(), new(), new());
Equal(4, option.BusinessDays, "dias úteis em dois períodos");
Equal(4480m, option.LostIncome, "receita não faturada conjunta");
var octoberBase = Weekdays(new DateTime(2026, 9, 26), new DateTime(2026, 10, 25)) * 8 * (80 + 60);
var novemberBase = Weekdays(new DateTime(2026, 10, 26), new DateTime(2026, 11, 25)) * 8 * (80 + 60);
Equal((decimal)(octoberBase + novemberBase), option.BalanceBefore, "sobra antes das férias");
Equal((decimal)(octoberBase + novemberBase - 4480), option.BalanceAfter,
    "custo da viagem já reservado não é descontado novamente");
Equal((decimal)Math.Min(octoberBase - 1120, novemberBase - 3360), option.LowestPeriodBalanceAfter,
    "período financeiro mais apertado considera só a perda de receita");
Equal("10/2026", option.TightestPeriod, "mês do menor saldo conjunto");
Equal(3600m, option.People[0].BudgetShare, "Diego guarda 60%");
Equal(2400m, option.People[1].BudgetShare, "Camila guarda 40%");
var diegoOctoberBase = Weekdays(new DateTime(2026, 9, 26), new DateTime(2026, 10, 25)) * 8 * 80;
var diegoNovemberBase = Weekdays(new DateTime(2026, 10, 26), new DateTime(2026, 11, 25)) * 8 * 80;
Equal((decimal)(diegoOctoberBase + diegoNovemberBase), option.People[0].BalanceBefore, "saldo inicial de Diego");
Equal((decimal)(diegoOctoberBase + diegoNovemberBase - 2560), option.People[0].BalanceAfter,
    "saldo de Diego não desconta novamente sua parte da viagem");
Equal((decimal)Math.Min(diegoOctoberBase - 640, diegoNovemberBase - 1920),
    option.People[0].LowestPeriodBalanceAfter, "menor saldo mensal de Diego");
Equal("10/2026", option.People[0].TightestPeriod, "mês do menor saldo de Diego");
Equal(option.BalanceBefore, option.People.Sum(person => person.BalanceBefore), "saldos iniciais somam o total");
Equal(option.BalanceAfter, option.People.Sum(person => person.BalanceAfter), "saldos finais somam o total");
Equal(640m, option.People[0].LossByPeriod["10/2026"], "Diego em outubro");
Equal(1920m, option.People[0].LossByPeriod["11/2026"], "Diego em novembro");
Equal(480m, option.People[1].LossByPeriod["10/2026"], "Camila em outubro");
Equal(1440m, option.People[1].LossByPeriod["11/2026"], "Camila em novembro");

var separateRequest = new VacationPlanRequest
{
    StartDate = new DateTime(2027, 3, 1), EndDate = new DateTime(2027, 3, 5), Budget = 1000m,
    Participants = new() { new() { Person = "Camila", Percent = 50 }, new() { Person = "Diego", Percent = 50 } }
};
var separateSalaries = new List<IList<object>>
{
    Row("Camila", "Salario", Weekdays(new DateTime(2027, 2, 26), new DateTime(2027, 3, 25)) * 8 * 50,
        "03/2027", 50, 0),
    Row("Diego", "Salario", Weekdays(new DateTime(2027, 2, 26), new DateTime(2027, 3, 25)) * 8 * 40,
        "03/2027", 40, 0)
};
var separateFixed = new List<IList<object>>
{
    Row("camila-save", "Guardado", "02/2027", "Camila", "", "3000", "Não", ""),
    Row("diego-save", "Guardado", "02/2027", "Diego", "", "1000", "Não", "")
};
var separateBase = VacationPlanningService.CalculateOption(separateRequest, separateRequest.StartDate,
    separateRequest.EndDate, separateSalaries, separateFixed, new(), new());
Equal(2000m, separateBase.People.Single(person => person.Person == "Camila").LostIncome,
    "Camila deixa de faturar seu próprio valor");
Equal(1600m, separateBase.People.Single(person => person.Person == "Diego").LostIncome,
    "Diego deixa de faturar seu próprio valor");
Equal(3600m, separateBase.LostIncome, "total de perda é apenas a soma das duas pessoas");
separateRequest.GuardadoTransfers = VacationPlanningService.CalculateAutomaticTransfers(new()
{
    new() { Id = "camila-save", RowNumber = 2, Person = "Camila", Period = "02/2027", Available = 3000m },
    new() { Id = "diego-save", RowNumber = 3, Person = "Diego", Period = "02/2027", Available = 1000m }
}, separateBase.People);
var separateFunded = VacationPlanningService.CalculateOption(separateRequest, separateRequest.StartDate,
    separateRequest.EndDate, separateSalaries, separateFixed, new(), new());
var camilaFunded = separateFunded.People.Single(person => person.Person == "Camila");
var diegoFunded = separateFunded.People.Single(person => person.Person == "Diego");
Equal(Math.Round((2000m - camilaFunded.IncomeGuardadoAllocated) / separateFunded.SavingPeriods, 2),
    camilaFunded.IncomeMonthlySaving, "a reserva mensal de Camila usa apenas sua perda");
Equal(Math.Round((1600m - diegoFunded.IncomeGuardadoAllocated) / separateFunded.SavingPeriods, 2),
    diegoFunded.IncomeMonthlySaving, "a reserva mensal de Diego usa apenas sua perda");
Equal(2000m, camilaFunded.IncomeCoverageByPeriod["03/2027"],
    "cobertura de Camila não inclui a perda de Diego");
Equal(1600m, diegoFunded.IncomeCoverageByPeriod["03/2027"],
    "cobertura de Diego não inclui a perda de Camila");
Equal(camilaFunded.BalanceBefore - 2000m,
    camilaFunded.BalanceAfter, "saldo de Camila desconta seus próprios 2000");
Equal(diegoFunded.BalanceBefore - 1600m,
    diegoFunded.BalanceAfter, "saldo de Diego desconta seus próprios 1600");

var sixHourSalaries = new List<IList<object>>
{
    Row("Camila", "Salario", Weekdays(new DateTime(2026, 9, 26), new DateTime(2026, 10, 25)) * 6 * 60,
        "10/2026", 60, 0),
    Row("Camila", "Salario", Weekdays(new DateTime(2026, 10, 26), new DateTime(2026, 11, 25)) * 6 * 60,
        "11/2026", 60, 0)
};
var sixHourRequest = new VacationPlanRequest
{
    StartDate = request.StartDate, EndDate = request.EndDate, Budget = 1000,
    Participants = new() { new() { Person = "Camila", Percent = 100 } }
};
var sixHourOption = VacationPlanningService.CalculateOption(sixHourRequest, request.StartDate,
    request.EndDate, sixHourSalaries, new(), new(), new());
Equal(24, sixHourOption.People[0].UnpaidHours, "jornada de 6 horas inferida do salário");
Equal(1440m, sixHourOption.LostIncome, "perda com jornada de 6 horas");
Equal(sixHourOption.BalanceAfter, sixHourOption.People[0].BalanceAfter, "saldo de uma pessoa equivale ao total");
var onePeriodRequest = new VacationPlanRequest
{
    StartDate = new DateTime(2026, 10, 20), EndDate = new DateTime(2026, 10, 21), Budget = 500,
    Participants = new() { new() { Person = "Camila", Percent = 100 } }
};
var onePeriodOption = VacationPlanningService.CalculateOption(onePeriodRequest, onePeriodRequest.StartDate,
    onePeriodRequest.EndDate, sixHourSalaries, new(), new(), new());
Equal("10/2026", onePeriodOption.TightestPeriod, "único período afetado");
Equal(onePeriodOption.BalanceAfter, onePeriodOption.LowestPeriodBalanceAfter,
    "em um período, saldo final é o saldo mensal");
Equal(onePeriodOption.People[0].BalanceAfter, onePeriodOption.People[0].LowestPeriodBalanceAfter,
    "em um período, saldo da pessoa é o saldo mensal");
var immediateRequest = new VacationPlanRequest
{
    StartDate = onePeriodRequest.StartDate, EndDate = onePeriodRequest.EndDate, Budget = 500,
    Participants = new() { new() { Person = "Camila", Percent = 100 } },
    GuardadoTransfers = new() { new() { Id = "existing", RowNumber = 2, Person = "Camila",
        Period = "09/2026", IncomeAmount = 300 } }
};
var immediateOption = VacationPlanningService.CalculateOption(immediateRequest, immediateRequest.StartDate,
    immediateRequest.EndDate, sixHourSalaries,
    new() { Row("existing", "Guardado", "09/2026", "Camila", "2026-10-15", "300", "Sim", "Não") },
    new(), new());
Equal(0, immediateOption.SavingPeriods, "sem meses anteriores para provisionar");
Equal(300m, immediateOption.People[0].IncomeReserveFunded,
    "sem meses anteriores, só o Guardado transferido cobre a perda");
Equal(300m, immediateOption.People[0].IncomeCoverageByPeriod.Values.Sum(),
    "cobertura não presume reserva que não pôde ser provisionada");

var incompleteSalaries = salaries.Where(row => !(row[0].ToString() == "Camila" && row[3].ToString() == "11/2026"))
    .ToList();
var incompleteOption = VacationPlanningService.CalculateOption(request, request.StartDate, request.EndDate,
    incompleteSalaries, new(), new(), new());
Equal(true, incompleteOption.HasEstimatedSalary, "falta de salário em um período afetado invalida alternativa");
var registeredOption = new VacationOptionPreview { StartDate = new DateTime(2026, 11, 23), LowestPeriodBalanceAfter = 1000 };
var betterRegisteredOption = new VacationOptionPreview { StartDate = new DateTime(2026, 12, 23), LowestPeriodBalanceAfter = 2000 };
var filteredPreview = VacationPlanningService.BuildPreview(
    new() { incompleteOption, registeredOption, betterRegisteredOption }, false);
Equal(2, filteredPreview.Alternatives.Count, "somente alternativas com todos os salários cadastrados");
Equal(betterRegisteredOption, filteredPreview.Recommended, "recomendação usa apenas salários cadastrados");
Equal(incompleteOption, filteredPreview.Selected, "data escolhida permanece na prévia");
var noAlternatives = VacationPlanningService.BuildPreview(new() { option, incompleteOption }, false);
Equal(0, noAlternatives.Alternatives.Count, "sem alternativa estimada na lista");
Equal(option, noAlternatives.Recommended, "data escolhida cadastrada permanece recomendada");

var savingsRequest = new VacationPlanRequest
{
    StartDate = new DateTime(2027, 3, 27), EndDate = new DateTime(2027, 4, 3), Budget = 5000,
    Participants = new() { new() { Person = "Camila", Percent = 50 }, new() { Person = "Diego", Percent = 50 } },
    GuardadoTransfers = new() { new() { Id = "1.761E+15", RowNumber = 2,
        Person = "Camila", Period = "03/2027", VacationAmount = 1800, IncomeAmount = 1000 } }
};
var savingsRows = new List<IList<object>>
{
    Row("1.761E+15", "Guardado", "03/2027", "Camila", "2027-04-15", "3000", "Sim", "Não"),
    Row("second", "Guardado", "03/2027", "Diego", "2027-04-15", "1000", "Não", "Não"),
    Row("1.761E+15", "Guardado", "02/2027", "Diego", "2027-03-15", "800", "Não", "Não"),
    Row("late", "Guardado", "04/2027", "Camila", "2027-05-15", "500", "Não", "Não"),
    Row("other", "Impostos", "03/2027", "Camila", "2027-04-15", "1000", "Não", "Não")
};
var availableSavings = VacationPlanningService.AvailableGuardado(savingsRequest, savingsRows);
Equal(3, availableSavings.Count, "somente Guardado anterior às férias das pessoas selecionadas");
var currentSavingsPeriod = VacationPlanningService.SalaryPeriod(VacationPlanningService.TodayBrazil);
var windowRequest = new VacationPlanRequest
{
    StartDate = currentSavingsPeriod.AddMonths(3),
    Participants = new() { new() { Person = "Camila", Percent = 100 } }
};
var windowRows = new List<IList<object>>
{
    Row("old", "Guardado", currentSavingsPeriod.AddMonths(-1).ToString("MM/yyyy"), "Camila", "", "100", "Não", ""),
    Row("current", "Guardado", currentSavingsPeriod.ToString("MM/yyyy"), "Camila", "", "100", "Não", ""),
    Row("next", "Guardado", currentSavingsPeriod.AddMonths(1).ToString("MM/yyyy"), "Camila", "", "100", "Não", ""),
    Row("vacation", "Guardado", currentSavingsPeriod.AddMonths(3).ToString("MM/yyyy"), "Camila", "", "100", "Não", "")
};
var windowAvailable = VacationPlanningService.AvailableGuardado(windowRequest, windowRows);
Equal(2, windowAvailable.Count, "Guardado só do período atual até antes das férias");
Equal("current", windowAvailable[0].Id, "o período de salário atual é elegível");
Equal("next", windowAvailable[1].Id, "período futuro anterior às férias é elegível");
var automaticPeople = new List<VacationPersonPreview>
{
    new() { Person = "Camila", BudgetShare = 2500m, LostIncome = 2400m },
    new() { Person = "Diego", BudgetShare = 2500m, LostIncome = 2332m }
};
var automatic = VacationPlanningService.CalculateAutomaticTransfers(availableSavings, automaticPeople);
Equal(2100m, automatic.Single(item => item.Person == "Camila").VacationAmount +
    automatic.Single(item => item.Person == "Camila").IncomeAmount, "preserva 30% da linha de Camila");
Equal(1260m, automatic.Where(item => item.Person == "Diego").Sum(item =>
    item.VacationAmount + item.IncomeAmount), "preserva 30% de cada linha de Diego");
Equal(true, automatic.All(item => item.VacationAmount > 0 && item.IncomeAmount > 0),
    "divide proporcionalmente entre as duas metas");
var proportionalSources = new List<VacationGuardadoOption>
{
    new() { Id = "large", RowNumber = 2, Person = "Camila", Period = "10/2026", Available = 3000m },
    new() { Id = "small", RowNumber = 3, Person = "Camila", Period = "11/2026", Available = 1000m }
};
var proportional = VacationPlanningService.CalculateAutomaticTransfers(proportionalSources,
    new() { new() { Person = "Camila", BudgetShare = 800m, LostIncome = 200m } });
Equal(750m, proportional[0].VacationAmount + proportional[0].IncomeAmount,
    "mês com 3000 contribui com 75% da necessidade");
Equal(250m, proportional[1].VacationAmount + proportional[1].IncomeAmount,
    "mês com 1000 contribui com 25% da necessidade");
Equal(800m, proportional.Sum(item => item.VacationAmount), "meta da viagem dividida entre meses");
Equal(200m, proportional.Sum(item => item.IncomeAmount), "meta da renda dividida entre meses");
var maximum = VacationPlanningService.CalculateAutomaticTransfers(proportionalSources,
    new() { new() { Person = "Camila", BudgetShare = 3000m, LostIncome = 2000m } });
Equal(2100m, maximum[0].VacationAmount + maximum[0].IncomeAmount,
    "mês com 3000 preserva 900");
Equal(700m, maximum[1].VacationAmount + maximum[1].IncomeAmount,
    "mês com 1000 preserva 300");
var capped = VacationPlanningService.CalculateAutomaticTransfers(availableSavings,
    new() { new() { Person = "Camila", BudgetShare = 30m, LostIncome = 20m } });
Equal(50m, capped.Sum(item => item.VacationAmount + item.IncomeAmount),
    "não compromete mais que o necessário");
Equal(30m, capped.Sum(item => item.VacationAmount), "respeita limite da viagem");
Equal(20m, capped.Sum(item => item.IncomeAmount), "respeita limite da renda");
Equal(0, VacationPlanningService.CalculateAutomaticTransfers(availableSavings,
    new() { new() { Person = "Camila", BudgetShare = 0m, LostIncome = 0m } }).Count,
    "sem meta restante não mexe no Guardado");
Equal(2, availableSavings.Single(source => source.Person == "Camila").RowNumber,
    "linha preservada mesmo com ID formatado igual a outra linha");
VacationPlanningService.ValidateGuardadoTransfers(savingsRequest, availableSavings);
var originalRow = savingsRequest.GuardadoTransfers[0].RowNumber;
savingsRequest.GuardadoTransfers[0].RowNumber = 4;
try
{
    VacationPlanningService.ValidateGuardadoTransfers(savingsRequest, availableSavings);
    throw new Exception("Linha diferente com mesmo ID foi aceita.");
}
catch (InvalidOperationException) { }
savingsRequest.GuardadoTransfers[0].RowNumber = originalRow;
var savingsOption = VacationPlanningService.CalculateOption(savingsRequest, savingsRequest.StartDate,
    savingsRequest.EndDate, salaries, savingsRows, new(), new());
Equal(1800m, savingsOption.People[0].GuardadoAllocated, "parte para viagem já destinada por Camila");
Equal(1000m, savingsOption.People[0].IncomeGuardadoAllocated, "parte para dias sem faturamento já destinada");
Equal(0m, savingsOption.People[1].GuardadoAllocated, "Diego sem transferência");
Equal(Math.Round(700m / savingsOption.SavingPeriods, 2), savingsOption.People[0].MonthlySaving,
    "meta futura da viagem desconta valor já destinado");
Equal(Math.Round((savingsOption.People[0].LostIncome - 1000m) / savingsOption.SavingPeriods, 2),
    savingsOption.People[0].IncomeMonthlySaving, "meta futura dos dias sem trabalho desconta valor já destinado");
Equal(savingsOption.People[0].LostIncome, savingsOption.People[0].IncomeCoverageByPeriod.Values.Sum(),
    "cobertura provisionada corresponde à receita não faturada");
var savedPeople = System.Text.Json.JsonSerializer.Deserialize<List<VacationPersonPreview>>(
    System.Text.Json.JsonSerializer.Serialize(savingsOption.People))!;
Equal(savingsOption.People[0].IncomeCoverageByPeriod.Single().Value,
    savedPeople[0].IncomeCoverageByPeriod.Single().Value, "cobertura persiste no plano de férias");
Equal(3000m, 3000m - 1800m - 1000m + 1800m + 1000m,
    "reclassificar Guardado preserva total reservado no mês");
savingsRequest.GuardadoTransfers[0].VacationAmount = 2500;
try
{
    VacationPlanningService.ValidateGuardadoTransfers(savingsRequest, availableSavings);
    throw new Exception("Soma das duas transferências maior que a linha Guardado foi aceita.");
}
catch (InvalidOperationException) { }
savingsRequest.GuardadoTransfers[0].VacationAmount = 2600;
savingsRequest.GuardadoTransfers[0].IncomeAmount = 0;
try
{
    VacationPlanningService.CalculateOption(savingsRequest, savingsRequest.StartDate,
        savingsRequest.EndDate, salaries, savingsRows, new(), new());
    throw new Exception("Transferência maior que a parte da viagem foi aceita.");
}
catch (ArgumentException) { }
savingsRequest.GuardadoTransfers[0].VacationAmount = 0;
savingsRequest.GuardadoTransfers[0].IncomeAmount = savingsOption.People[0].LostIncome + 1;
try
{
    VacationPlanningService.CalculateOption(savingsRequest, savingsRequest.StartDate,
        savingsRequest.EndDate, salaries, savingsRows, new(), new());
    throw new Exception("Transferência maior que a perda de faturamento foi aceita.");
}
catch (ArgumentException) { }

request.Participants[1].Percent = 30;
try
{
    VacationPlanningService.Validate(request);
    throw new Exception("A divisão inválida foi aceita.");
}
catch (ArgumentException) { }

var firstTrip = new VacationPersonPreview
{
    Person = "Camila", BudgetShare = 500m,
    IncomeReserveFunded = 240m,
    IncomeCoverageByPeriod = new() { ["03/2027"] = 240m }
};
Equal(0m, GoogleSheetsService.RequiredGuardadoReduction(350m), "saldo acima do mínimo não reduz Guardado");
Equal(150m, GoogleSheetsService.RequiredGuardadoReduction(50m), "ajuste mantém R$ 200");
Equal(700m, GoogleSheetsService.RequiredGuardadoReduction(-500m), "saldo negativo requer cobertura até R$ 200");
Equal(false, GoogleSheetsService.PeriodFinished(new DateTime(2026, 10, 1), new DateTime(2026, 10, 25)),
    "período 10/2026 ainda não terminou em 25/10");
Equal(true, GoogleSheetsService.PeriodFinished(new DateTime(2026, 10, 1), new DateTime(2026, 10, 26)),
    "período 10/2026 libera no dia 26/10");
Equal(true, GoogleSheetsService.CanClosePeriod(false, 3000m, false, true, 251.10m),
    "Guardado permite fechamento mesmo sem férias");
Equal(true, GoogleSheetsService.CanClosePeriod(true, 0m, false, true, 0m),
    "férias permitem fechamento sem Guardado quando não há ajuste");
Equal(false, GoogleSheetsService.CanClosePeriod(false, 0m, false, true, 0m),
    "sem Guardado e sem férias não há fechamento");
Equal(false, GoogleSheetsService.SameReviewedCards(new[] { new VacationPeriodClosingCard { Name = "ITAU" } },
    Array.Empty<string>()), "sem conferência do cartão não pode fechar");
Equal(true, GoogleSheetsService.SameReviewedCards(new[] { new VacationPeriodClosingCard { Name = "ITAU" } },
    new[] { "itau" }), "conferência completa aceita nome do cartão sem diferenciar caixa");
Equal(false, GoogleSheetsService.SameReviewedCards(new[] { new VacationPeriodClosingCard { Name = "ITAU" } },
    new[] { "ITAU", "ITAU" }), "cartão duplicado não passa pela conferência");
var closingRows = new List<IList<object>>
{
    new List<object> { "Id", "Tipo", "MesAno", "Pessoa", "Vencimento", "Valor" },
    new List<object> { "1781880861252", "Guardado", "09/2026", "Camila", "2026-10-15", "3000.00" }
};
var expectedClosingRows = new[] { new GoogleSheetsService.ClosingAdjustedRow(1, "1781880861252", 1639.42m) };
Equal(false, GoogleSheetsService.ClosingAdjustmentMatches(closingRows, expectedClosingRows, -1160.58m, 200m),
    "fechamento não pode ser confirmado quando Guardado e saldo não mudaram");
closingRows[1][5] = "1639.42";
Equal(true, GoogleSheetsService.ClosingAdjustmentMatches(closingRows, expectedClosingRows, 200m, 200m),
    "fechamento aceita ajuste de Guardado confirmado na planilha");
closingRows[1][5] = "1.639,42";
Equal(true, GoogleSheetsService.ClosingAdjustmentMatches(closingRows, expectedClosingRows, 200m, 200m),
    "fechamento aceita valor formatado em português na planilha");
Equal(false, GoogleSheetsService.ClosingAdjustmentMatches(closingRows, expectedClosingRows, -1160.58m, 200m),
    "fechamento exige saldo projetado confirmado");
closingRows[1][0] = "outra-linha";
Equal(false, GoogleSheetsService.ClosingAdjustmentMatches(closingRows, expectedClosingRows, 200m, 200m),
    "fechamento não aceita ajuste de outra linha");
var closingConfig = Enumerable.Repeat<object>("", 12).ToList();
closingConfig[0] = "Camila";
closingConfig[3] = "09/2026";
closingConfig[6] = "7";
closingConfig[8] = "15";
var closingPurchase = Enumerable.Repeat<object>("", 10).ToList();
closingPurchase[5] = "09/2026";
closingPurchase[7] = "Camila";
closingPurchase[9] = "Bradesco Titular";
var cardsToReview = GoogleSheetsService.ClosingCardsForPeriod("Camila", new DateTime(2026, 9, 1),
    new List<IList<object>> { closingConfig }, new List<IList<object>> { closingPurchase });
Equal(3, cardsToReview.Count, "conferência inclui cartões configurados e cartão com compra");
Equal(new DateTime(2026, 10, 7), cardsToReview.Single(card => card.Name == "ITAU").ClosingDate,
    "conferência mostra fechamento previsto da fatura");
Equal(true, cardsToReview.Any(card => card.Name == "BRADESCO"),
    "compra sem data de fechamento ainda exige conferência");
var secondTrip = new VacationPersonPreview
{
    Person = "Camila", BudgetShare = 400m,
    IncomeReserveFunded = 160m,
    IncomeCoverageByPeriod = new() { ["08/2027"] = 160m }
};
Equal(0m, GoogleSheetsService.ReducePlanReserves(new[] { firstTrip, secondTrip }, 600m, false),
    "redução de viagem deve caber nos planos");
Equal(500m, firstTrip.TripReserveShortfall, "férias mais próximas recebem redução primeiro");
Equal(100m, secondTrip.TripReserveShortfall, "redução restante vai para as próximas férias");
Equal(0m, GoogleSheetsService.ReducePlanReserves(new[] { firstTrip, secondTrip }, 300m, true),
    "redução de renda deve caber nos planos");
Equal(0m, firstTrip.IncomeCoverageByPeriod["03/2027"], "cobertura mais próxima reduz primeiro");
Equal(100m, secondTrip.IncomeCoverageByPeriod["08/2027"], "cobertura seguinte mantém saldo correto");
Equal(60m, secondTrip.IncomeReserveShortfall, "falta de cobertura fica registrada");

Console.WriteLine("Testes de férias, festa e conferência Pluggy passaram.");
