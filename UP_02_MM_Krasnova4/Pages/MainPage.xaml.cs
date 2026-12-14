using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using Excel = Microsoft.Office.Interop.Excel;

namespace UP_02_MM_Krasnova4.Pages
{
    /// <summary>
    /// Логика взаимодействия для MainPage.xaml
    /// </summary>
    public partial class MainPage : Page
    {
        private DataTable _table = new DataTable();

        // Поля для хранения данных последнего расчёта при выгрузке в Excel
        private double[,] _lastCosts;
        private double[,] _lastPlan;
        private double[] _lastSupply;
        private double[] _lastDemand;
        private double _lastTotalCost;
        private string _lastMethodShort;

        public MainPage()
        {
            InitializeComponent();
            InitTable(rows: 3, cols: 4);

            MetodCB.ItemsSource = new List<string>
            {
                "Северо-западный угол",
                "Минимальный элемент",
                "*Метод потенциалов",
            };
            MetodCB.SelectedIndex = 0;
        }

        private void InitTable(int rows, int cols)
        {
            _table = new DataTable();
            _table.Columns.Add("Поставщик \\ Потребитель", typeof(string));

            for (int j = 0; j < cols; j++)
            {
                _table.Columns.Add($"B{j + 1}", typeof(string));
            }
            _table.Columns.Add("Запасы", typeof(string));

            for (int i = 0; i < rows; i++)
            {
                var row = _table.NewRow();
                row[0] = $"A{i + 1}";
                for (int j = 1; j <= cols + 1; j++)
                    row[j] = "0";
                _table.Rows.Add(row);
            }

            var demandRow = _table.NewRow();
            demandRow[0] = "Потребности";
            for (int j = 1; j <= cols; j++)
                demandRow[j] = "0";
            demandRow[cols + 1] = "";
            _table.Rows.Add(demandRow);

            RefreshGrid();
        }

        private void RefreshGrid()
        {
            MyDataGrid.ItemsSource = null;
            MyDataGrid.ItemsSource = _table.DefaultView;
            if (MyDataGrid.Columns.Count > 0)
            {
                MyDataGrid.Columns[0].IsReadOnly = true;
            }
        }

        private void MetodCB_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void AddRow_Click(object sender, RoutedEventArgs e)
        {
            int supplierCount = _table.Rows.Count - 1;
            var newRow = _table.NewRow();
            newRow[0] = $"A{supplierCount + 1}";
            for (int j = 1; j < _table.Columns.Count; j++)
                newRow[j] = "0";

            _table.Rows.InsertAt(newRow, supplierCount);
            RefreshGrid();
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void RemoveRow_Click(object sender, RoutedEventArgs e)
        {
            int supplierCount = _table.Rows.Count - 1;
            if (supplierCount <= 1)
            {
                MessageBox.Show("Должен остаться хотя бы один поставщик.", "Предупреждение", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            _table.Rows.RemoveAt(supplierCount - 1);
            RefreshGrid();
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void AddColumn_Click(object sender, RoutedEventArgs e)
        {
            int consumerCount = _table.Columns.Count - 2;
            string newColName = $"B{consumerCount + 1}";

            var newCol = new DataColumn(newColName, typeof(string));
            _table.Columns.Add(newCol);
            newCol.SetOrdinal(_table.Columns.Count - 2);

            for (int i = 0; i < _table.Rows.Count; i++)
            {
                _table.Rows[i][newColName] = "0";
            }

            RefreshGrid();
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void RemoveColumn_Click(object sender, RoutedEventArgs e)
        {
            int consumerCount = _table.Columns.Count - 2;
            if (consumerCount <= 1)
            {
                MessageBox.Show("Должен остаться хотя бы один потребитель.", "Предупреждение", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            _table.Columns.RemoveAt(consumerCount);
            RefreshGrid();
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void CleanBtn_Click(object sender, RoutedEventArgs e)
        {
            int rows = _table.Rows.Count - 1;
            int cols = _table.Columns.Count - 2;
            InitTable(rows, cols);
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void ResultBtn_Click(object sender, RoutedEventArgs e)
        {
            MyDataGrid.CommitEdit(DataGridEditingUnit.Cell, true);
            MyDataGrid.CommitEdit(DataGridEditingUnit.Row, true);

            int m = _table.Rows.Count - 1;
            int n = _table.Columns.Count - 2;

            double[,] costs = new double[m, n];
            double[] supply = new double[m];
            double[] demand = new double[n];

            try
            {
                for (int i = 0; i < m; i++)
                {
                    for (int j = 0; j < n; j++)
                    {
                        costs[i, j] = ParseNonNegativeInt(_table.Rows[i][j + 1]?.ToString(), $"тариф (A{i + 1}, B{j + 1})");
                    }
                    supply[i] = ParseNonNegativeInt(_table.Rows[i][n + 1]?.ToString(), $"запас A{i + 1}");
                }

                for (int j = 0; j < n; j++)
                {
                    demand[j] = ParseNonNegativeInt(_table.Rows[m][j + 1]?.ToString(), $"потребность B{j + 1}");
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message, "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            double totalSupply = supply.Sum();
            double totalDemand = demand.Sum();

            if (totalSupply == 0 || totalDemand == 0)
            {
                MessageBox.Show("Сумма запасов и сумма потребностей должны быть больше нуля.", "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            string balanceNote = "Задача закрытая (сбалансированная).";
            int balM = m;
            int balN = n;

            if (Math.Abs(totalSupply - totalDemand) > 1e-9)
            {
                if (totalSupply > totalDemand)
                {
                    balanceNote = $"Задача открытая (избыток запасов: {totalSupply - totalDemand}). Введён фиктивный потребитель B{n + 1}.";
                    balN = n + 1;
                    var newCosts = new double[balM, balN];
                    for (int i = 0; i < m; i++)
                        for (int j = 0; j < n; j++)
                            newCosts[i, j] = costs[i, j];

                    var newDemand = new double[balN];
                    Array.Copy(demand, newDemand, n);
                    newDemand[n] = totalSupply - totalDemand;

                    costs = newCosts;
                    demand = newDemand;
                }
                else
                {
                    balanceNote = $"Задача открытая (дефицит запасов: {totalDemand - totalSupply}). Введён фиктивный поставщик A{m + 1}.";
                    balM = m + 1;
                    var newCosts = new double[balM, balN];
                    for (int i = 0; i < m; i++)
                        for (int j = 0; j < n; j++)
                            newCosts[i, j] = costs[i, j];

                    var newSupply = new double[balM];
                    Array.Copy(supply, newSupply, m);
                    newSupply[m] = totalDemand - totalSupply;

                    costs = newCosts;
                    supply = newSupply;
                }
            }

            string selectedMethod = MetodCB.SelectedItem?.ToString() ?? "Северо-западный угол";
            double[,] plan;

            if (selectedMethod == "Северо-западный угол")
            {
                plan = SolveNorthWest(supply, demand);
                _lastMethodShort = "св-зап угол";
            }
            else if (selectedMethod == "Минимальный элемент")
            {
                plan = SolveMinCost(costs, supply, demand);
                _lastMethodShort = "мин. элемент";
            }
            else
            {
                plan = SolveMinCost(costs, supply, demand);
                plan = OptimizePotentials(costs, supply, demand, plan);
                _lastMethodShort = "метод потенциалов";
            }

            double totalCost = CalculateTotalCost(costs, plan);

            // Сохраняем матрицы для экспорта в Excel
            _lastCosts = costs;
            _lastPlan = plan;
            _lastSupply = supply;
            _lastDemand = demand;
            _lastTotalCost = totalCost;

            StringBuilder sb = new StringBuilder();
            sb.AppendLine($"Метод: {selectedMethod}");
            sb.AppendLine(balanceNote);
            sb.AppendLine("Опорный/оптимальный план перевозок:");

            for (int i = 0; i < balM; i++)
            {
                string rowName = i < m ? $"A{i + 1}" : $"A{i + 1}(фикт.)";
                List<string> rowItems = new List<string>();
                for (int j = 0; j < balN; j++)
                {
                    string colName = j < n ? $"B{j + 1}" : $"B{j + 1}(фикт.)";
                    rowItems.Add($"{colName}: {plan[i, j]:0.##}");
                }
                sb.AppendLine($"{rowName} -> {string.Join(" | ", rowItems)}");
            }

            sb.Append($"Общая стоимость перевозок (Z): {totalCost:0.##}");

            ResultTB.Text = sb.ToString();
            ResultSP.Visibility = Visibility.Visible;
        }

        private double ParseNonNegativeInt(string input, string fieldName)
        {
            if (string.IsNullOrWhiteSpace(input))
                throw new Exception($"Поле «{fieldName}» не заполнено.");

            if (!int.TryParse(input.Trim(), out int val) || val < 0)
                throw new Exception($"Некорректное значение в поле «{fieldName}». Введите целое неотрицательное число.");

            return val;
        }

        private double[,] SolveNorthWest(double[] supply, double[] demand)
        {
            int m = supply.Length;
            int n = demand.Length;
            double[,] plan = new double[m, n];
            double[] s = (double[])supply.Clone();
            double[] d = (double[])demand.Clone();

            int i = 0, j = 0;
            while (i < m && j < n)
            {
                double qty = Math.Min(s[i], d[j]);
                plan[i, j] = qty;
                s[i] -= qty;
                d[j] -= qty;

                if (Math.Abs(s[i]) < 1e-9 && Math.Abs(d[j]) < 1e-9)
                {
                    if (i + 1 < m) i++;
                    else j++;
                }
                else if (Math.Abs(s[i]) < 1e-9)
                {
                    i++;
                }
                else
                {
                    j++;
                }
            }
            return plan;
        }

        private double[,] SolveMinCost(double[,] costs, double[] supply, double[] demand)
        {
            int m = supply.Length;
            int n = demand.Length;
            double[,] plan = new double[m, n];
            double[] s = (double[])supply.Clone();
            double[] d = (double[])demand.Clone();
            bool[] rowDone = new bool[m];
            bool[] colDone = new bool[n];

            while (rowDone.Any(r => !r) && colDone.Any(c => !c))
            {
                double minCost = double.MaxValue;
                int bestI = -1, bestJ = -1;

                for (int i = 0; i < m; i++)
                {
                    if (rowDone[i]) continue;
                    for (int j = 0; j < n; j++)
                    {
                        if (colDone[j]) continue;
                        if (costs[i, j] < minCost)
                        {
                            minCost = costs[i, j];
                            bestI = i;
                            bestJ = j;
                        }
                    }
                }

                if (bestI == -1) break;

                double qty = Math.Min(s[bestI], d[bestJ]);
                plan[bestI, bestJ] = qty;
                s[bestI] -= qty;
                d[bestJ] -= qty;

                if (Math.Abs(s[bestI]) < 1e-9 && Math.Abs(d[bestJ]) < 1e-9)
                {
                    if (rowDone.Count(r => !r) > 1)
                        rowDone[bestI] = true;
                    else
                        colDone[bestJ] = true;
                }
                else if (Math.Abs(s[bestI]) < 1e-9)
                {
                    rowDone[bestI] = true;
                }
                else
                {
                    colDone[bestJ] = true;
                }
            }
            return plan;
        }

        private double[,] OptimizePotentials(double[,] costs, double[] supply, double[] demand, double[,] initialPlan)
        {
            int m = supply.Length;
            int n = demand.Length;
            double[,] plan = (double[,])initialPlan.Clone();
            bool[,] isBasis = new bool[m, n];

            for (int i = 0; i < m; i++)
                for (int j = 0; j < n; j++)
                    if (plan[i, j] > 1e-9)
                        isBasis[i, j] = true;

            int maxIterations = 500;
            while (maxIterations-- > 0)
            {
                EnsureNonDegenerateBasis(isBasis, m, n);

                double?[] u = new double?[m];
                double?[] v = new double?[n];
                u[0] = 0;

                bool updated = true;
                while (updated)
                {
                    updated = false;
                    for (int i = 0; i < m; i++)
                    {
                        for (int j = 0; j < n; j++)
                        {
                            if (!isBasis[i, j]) continue;
                            if (u[i].HasValue && !v[j].HasValue)
                            {
                                v[j] = costs[i, j] - u[i].Value;
                                updated = true;
                            }
                            else if (!u[i].HasValue && v[j].HasValue)
                            {
                                u[i] = costs[i, j] - v[j].Value;
                                updated = true;
                            }
                        }
                    }
                }

                for (int i = 0; i < m; i++) if (!u[i].HasValue) u[i] = 0;
                for (int j = 0; j < n; j++) if (!v[j].HasValue) v[j] = 0;

                double minDelta = -1e-9;
                int enterI = -1, enterJ = -1;

                for (int i = 0; i < m; i++)
                {
                    for (int j = 0; j < n; j++)
                    {
                        if (isBasis[i, j]) continue;
                        double delta = costs[i, j] - (u[i].Value + v[j].Value);
                        if (delta < minDelta)
                        {
                            minDelta = delta;
                            enterI = i;
                            enterJ = j;
                        }
                    }
                }

                if (enterI == -1)
                    break;

                isBasis[enterI, enterJ] = true;
                var cycle = FindCycle(isBasis, enterI, enterJ, m, n);
                if (cycle == null || cycle.Count < 4)
                    break;

                double theta = double.MaxValue;
                int leaveI = -1, leaveJ = -1;

                for (int k = 1; k < cycle.Count; k += 2)
                {
                    var cell = cycle[k];
                    if (plan[cell.Item1, cell.Item2] < theta)
                    {
                        theta = plan[cell.Item1, cell.Item2];
                        leaveI = cell.Item1;
                        leaveJ = cell.Item2;
                    }
                }

                for (int k = 0; k < cycle.Count; k++)
                {
                    var cell = cycle[k];
                    if (k % 2 == 0)
                        plan[cell.Item1, cell.Item2] += theta;
                    else
                        plan[cell.Item1, cell.Item2] -= theta;
                }

                if (leaveI != -1)
                {
                    plan[leaveI, leaveJ] = 0;
                    isBasis[leaveI, leaveJ] = false;
                }
            }

            return plan;
        }

        private void EnsureNonDegenerateBasis(bool[,] isBasis, int m, int n)
        {
            int targetCount = m + n - 1;
            int currentCount = 0;
            for (int i = 0; i < m; i++)
                for (int j = 0; j < n; j++)
                    if (isBasis[i, j]) currentCount++;

            while (currentCount < targetCount)
            {
                bool added = false;
                for (int i = 0; i < m && !added; i++)
                {
                    for (int j = 0; j < n && !added; j++)
                    {
                        if (!isBasis[i, j])
                        {
                            isBasis[i, j] = true;
                            if (FindCycle(isBasis, i, j, m, n) == null)
                            {
                                currentCount++;
                                added = true;
                            }
                            else
                            {
                                isBasis[i, j] = false;
                            }
                        }
                    }
                }
                if (!added) break;
            }
        }

        private List<Tuple<int, int>> FindCycle(bool[,] isBasis, int startI, int startJ, int m, int n)
        {
            var path = new List<Tuple<int, int>> { Tuple.Create(startI, startJ) };
            if (DfsCycle(isBasis, startI, startJ, startI, startJ, true, path, m, n))
                return path;
            path = new List<Tuple<int, int>> { Tuple.Create(startI, startJ) };
            if (DfsCycle(isBasis, startI, startJ, startI, startJ, false, path, m, n))
                return path;
            return null;
        }

        private bool DfsCycle(bool[,] isBasis, int curI, int curJ, int targetI, int targetJ, bool moveHorizontal, List<Tuple<int, int>> path, int m, int n)
        {
            if (moveHorizontal)
            {
                for (int j = 0; j < n; j++)
                {
                    if (j == curJ) continue;
                    if (curI == targetI && j == targetJ && path.Count >= 4)
                        return true;
                    if (isBasis[curI, j] && !path.Any(p => p.Item1 == curI && p.Item2 == j))
                    {
                        path.Add(Tuple.Create(curI, j));
                        if (DfsCycle(isBasis, curI, j, targetI, targetJ, false, path, m, n))
                            return true;
                        path.RemoveAt(path.Count - 1);
                    }
                }
            }
            else
            {
                for (int i = 0; i < m; i++)
                {
                    if (i == curI) continue;
                    if (i == targetI && curJ == targetJ && path.Count >= 4)
                        return true;
                    if (isBasis[i, curJ] && !path.Any(p => p.Item1 == i && p.Item2 == curJ))
                    {
                        path.Add(Tuple.Create(i, curJ));
                        if (DfsCycle(isBasis, i, curJ, targetI, targetJ, true, path, m, n))
                            return true;
                        path.RemoveAt(path.Count - 1);
                    }
                }
            }
            return false;
        }

        private double CalculateTotalCost(double[,] costs, double[,] plan)
        {
            double sum = 0;
            int m = plan.GetLength(0);
            int n = plan.GetLength(1);
            for (int i = 0; i < m; i++)
                for (int j = 0; j < n; j++)
                    sum += costs[i, j] * plan[i, j];
            return sum;
        }

        private void ExcelBtn_Click(object sender, RoutedEventArgs e)
        {
            if (_lastPlan == null || _lastCosts == null)
            {
                MessageBox.Show("Сначала выполните расчёт задачи.", "Информация", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int m = _lastPlan.GetLength(0);
            int n = _lastPlan.GetLength(1);

            var application = new Excel.Application();
            application.SheetsInNewWorkbook = 1;
            Excel.Workbook workbook = application.Workbooks.Add(Type.Missing);

            Excel.Worksheet worksheet = application.Worksheets.Item[1];
            worksheet.Name = "Лист";

            // Левая таблица (Опорный/оптимальный план) начинается со столбца 1 (A)
            // Правая таблица (Введённые данные/тарифы) начинается со столбца n + 5 (с отступом в 2 пустых столбца)
            int leftStartCol = 1;
            int rightStartCol = leftStartCol + n + 4;

            DrawTransportTable(
                worksheet: worksheet,
                startCol: leftStartCol,
                matrix: _lastPlan,
                supply: _lastSupply,
                demand: _lastDemand,
                bottomRightValue: _lastTotalCost,
                noteAfterTable: "",
                hideZeros: true
            );

            DrawTransportTable(
                worksheet: worksheet,
                startCol: rightStartCol,
                matrix: _lastCosts,
                supply: _lastSupply,
                demand: _lastDemand,
                bottomRightValue: null,
                noteAfterTable: _lastMethodShort,
                hideZeros: false
            );

            worksheet.Columns.AutoFit();
            application.Visible = true;
        }

        private void DrawTransportTable(
            Excel.Worksheet worksheet,
            int startCol,
            double[,] matrix,
            double[] supply,
            double[] demand,
            double? bottomRightValue,
            string noteAfterTable,
            bool hideZeros)
        {
            int m = matrix.GetLength(0);
            int n = matrix.GetLength(1);

            int firstDataCol = startCol + 1;
            int lastDataCol = startCol + n;
            int supplyCol = lastDataCol + 1;

            int headerRow1 = 1;
            int headerRow2 = 2;
            int firstDataRow = 3;
            int lastDataRow = firstDataRow + m - 1;
            int demandRow = lastDataRow + 1;

            // Шапка: "Пункты поставки" (объединение 2 строк)
            worksheet.Cells[headerRow1, startCol] = "Пункты поставки";
            Excel.Range supplyHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, startCol], worksheet.Cells[headerRow2, startCol]];
            supplyHeaderRange.Merge();

            // Шапка: "Пункты потребления" (объединение по всем столбцам потребителей)
            worksheet.Cells[headerRow1, firstDataCol] = "Пункты потребления";
            Excel.Range demandHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, firstDataCol], worksheet.Cells[headerRow1, lastDataCol]];
            demandHeaderRange.Merge();

            // Подзаголовки b1..bn
            for (int j = 0; j < n; j++)
            {
                worksheet.Cells[headerRow2, firstDataCol + j] = $"b{j + 1}";
            }

            // Шапка: "Запасы" (объединение 2 строк)
            worksheet.Cells[headerRow1, supplyCol] = "Запасы";
            Excel.Range stockHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, supplyCol], worksheet.Cells[headerRow2, supplyCol]];
            stockHeaderRange.Merge();

            // Строки поставщиков a1..am
            for (int i = 0; i < m; i++)
            {
                int r = firstDataRow + i;
                worksheet.Cells[r, startCol] = $"a{i + 1}";

                for (int j = 0; j < n; j++)
                {
                    double val = matrix[i, j];
                    if (hideZeros && Math.Abs(val) < 1e-9)
                        worksheet.Cells[r, firstDataCol + j] = "";
                    else
                        worksheet.Cells[r, firstDataCol + j] = val;
                }

                worksheet.Cells[r, supplyCol] = supply[i];
            }

            // Строка "Потребности"
            worksheet.Cells[demandRow, startCol] = "Потребности";
            for (int j = 0; j < n; j++)
            {
                worksheet.Cells[demandRow, firstDataCol + j] = demand[j];
            }

            if (bottomRightValue.HasValue)
            {
                worksheet.Cells[demandRow, supplyCol] = bottomRightValue.Value;
            }

            if (!string.IsNullOrEmpty(noteAfterTable))
            {
                worksheet.Cells[demandRow, supplyCol + 1] = noteAfterTable;
            }

            // Выравнивание всей таблицы по центру
            Excel.Range fullTableRange = worksheet.Range[worksheet.Cells[headerRow1, startCol], worksheet.Cells[demandRow, supplyCol]];
            fullTableRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            fullTableRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;

            // Границы таблицы
            fullTableRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            fullTableRange.Borders.Weight = Excel.XlBorderWeight.xlThin;
        }
    }
}
