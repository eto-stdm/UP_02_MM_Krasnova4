using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

namespace UP_02_MM_Krasnova4.Pages
{
    /// <summary>
    /// Логика взаимодействия для MainPage.xaml
    /// </summary>
    public partial class MainPage : Page
    {
        private DataTable _objectiveTable;
        private DataTable _constraintsTable;
        private int _varsCount = 2;
        private int _constraintsCount = 2;
        private bool _isUpdatingDimensions = false;

        // Поля для хранения последнего расчета и выгрузки в Excel
        private double[] _lastC;
        private double[,] _lastA;
        private string[] _lastSigns;
        private double[] _lastB;
        private bool _lastIsMax;
        private double[] _lastXResult;
        private double? _lastOptValue;
        private string _lastStatusMessage;
        public MainPage()
        {
            InitializeComponent();
            InitializeDimensionComboBoxes();
            RebuildTables();
        }

        private void InitializeDimensionComboBoxes()
        {
            _isUpdatingDimensions = true;
            for (int i = 2; i <= 15; i++)
            {
                VarsCountCB.Items.Add(i);
                ConstraintsCountCB.Items.Add(i);
            }
            VarsCountCB.SelectedItem = _varsCount;
            ConstraintsCountCB.SelectedItem = _constraintsCount;
            _isUpdatingDimensions = false;
        }

        private void RebuildTables()
        {
            var oldObj = _objectiveTable;
            var oldConstr = _constraintsTable;

            _objectiveTable = new DataTable();
            for (int j = 0; j < _varsCount; j++)
            {
                _objectiveTable.Columns.Add($"X{j + 1}", typeof(string));
            }
            DataRow objRow = _objectiveTable.NewRow();
            for (int j = 0; j < _varsCount; j++)
            {
                if (oldObj != null && oldObj.Rows.Count > 0 && j < oldObj.Columns.Count)
                    objRow[j] = oldObj.Rows[0][j];
                else
                    objRow[j] = "0";
            }
            _objectiveTable.Rows.Add(objRow);
            ObjectiveDataGrid.ItemsSource = _objectiveTable.DefaultView;

            _constraintsTable = new DataTable();
            for (int j = 0; j < _varsCount; j++)
            {
                _constraintsTable.Columns.Add($"X{j + 1}", typeof(string));
            }
            _constraintsTable.Columns.Add("Знак", typeof(string));
            _constraintsTable.Columns.Add("b", typeof(string));

            for (int i = 0; i < _constraintsCount; i++)
            {
                DataRow row = _constraintsTable.NewRow();
                for (int j = 0; j < _varsCount; j++)
                {
                    if (oldConstr != null && i < oldConstr.Rows.Count && j < oldConstr.Columns.Count - 2)
                        row[j] = oldConstr.Rows[i][j];
                    else
                        row[j] = "0";
                }

                if (oldConstr != null && i < oldConstr.Rows.Count)
                {
                    row["Знак"] = oldConstr.Rows[i]["Знак"];
                    row["b"] = oldConstr.Rows[i]["b"];
                }
                else
                {
                    row["Знак"] = "<=";
                    row["b"] = "0";
                }
                _constraintsTable.Rows.Add(row);
            }
            ConstraintsDataGrid.ItemsSource = _constraintsTable.DefaultView;
        }

        private void DimensionCB_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_isUpdatingDimensions || VarsCountCB.SelectedItem == null || ConstraintsCountCB.SelectedItem == null)
                return;

            _varsCount = (int)VarsCountCB.SelectedItem;
            _constraintsCount = (int)ConstraintsCountCB.SelectedItem;
            RebuildTables();
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void GoalCB_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (!IsLoaded || _isUpdatingDimensions) return;
            if (ResultSP != null)
                ResultSP.Visibility = Visibility.Collapsed;
        }

        private void CleanBtn_Click(object sender, RoutedEventArgs e)
        {
            _objectiveTable = null;
            _constraintsTable = null;
            RebuildTables();
            ResultTB.Text = string.Empty;
            ResultSP.Visibility = Visibility.Collapsed;
        }

        private void ResultBtn_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                ObjectiveDataGrid.CommitEdit(DataGridEditingUnit.Row, true);
                ConstraintsDataGrid.CommitEdit(DataGridEditingUnit.Row, true);

                bool isMax = (GoalCB.SelectedItem as ComboBoxItem)?.Content?.ToString() == "max";

                double[] c = new double[_varsCount];
                for (int j = 0; j < _varsCount; j++)
                {
                    if (!TryParseDouble(_objectiveTable.Rows[0][j]?.ToString(), out c[j]))
                    {
                        MessageBox.Show($"Некорректное значение коэффициента целевой функции при X{j + 1}.", "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                }

                double[,] a = new double[_constraintsCount, _varsCount];
                string[] signs = new string[_constraintsCount];
                double[] b = new double[_constraintsCount];

                for (int i = 0; i < _constraintsCount; i++)
                {
                    for (int j = 0; j < _varsCount; j++)
                    {
                        if (!TryParseDouble(_constraintsTable.Rows[i][j]?.ToString(), out a[i, j]))
                        {
                            MessageBox.Show($"Некорректное значение в ограничении {i + 1}, столбец X{j + 1}.", "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Warning);
                            return;
                        }
                    }

                    string sign = _constraintsTable.Rows[i]["Знак"]?.ToString()?.Trim();
                    if (sign != "<=" && sign != ">=" && sign != "=")
                    {
                        MessageBox.Show($"В ограничении {i + 1} указан неверный знак (допустимы: <=, >=, =).", "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                    signs[i] = sign;

                    if (!TryParseDouble(_constraintsTable.Rows[i]["b"]?.ToString(), out b[i]))
                    {
                        MessageBox.Show($"Некорректное значение правой части b в ограничении {i + 1}.", "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Warning);
                        return;
                    }
                }

                string solutionReport = SolveSimplexTwoPhase(c, a, signs, b, isMax);
                ResultTB.Text = solutionReport;
                ResultSP.Visibility = Visibility.Visible;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка при расчете: {ex.Message}", "Ошибка", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private bool TryParseDouble(string input, out double value)
        {
            value = 0;
            if (string.IsNullOrWhiteSpace(input)) return false;
            string normalized = input.Trim().Replace(',', '.');
            return double.TryParse(normalized, NumberStyles.Any, CultureInfo.InvariantCulture, out value);
        }

        private string SolveSimplexTwoPhase(double[] origC, double[,] origA, string[] origSigns, double[] origB, bool isMax)
        {
            const double EPS = 1e-8;
            int m = origB.Length;
            int n = origC.Length;

            // Сохраняем исходные данные для выгрузки в Excel
            _lastC = (double[])origC.Clone();
            _lastA = (double[,])origA.Clone();
            _lastSigns = (string[])origSigns.Clone();
            _lastB = (double[])origB.Clone();
            _lastIsMax = isMax;
            _lastXResult = null;
            _lastOptValue = null;

            // Приводим правые части b_i >= 0
            double[,] A = (double[,])origA.Clone();
            double[] b = (double[])origB.Clone();
            string[] signs = (string[])origSigns.Clone();

            for (int i = 0; i < m; i++)
            {
                if (b[i] < -EPS)
                {
                    b[i] = -b[i];
                    for (int j = 0; j < n; j++) A[i, j] = -A[i, j];
                    if (signs[i] == "<=") signs[i] = ">=";
                    else if (signs[i] == ">=") signs[i] = "<=";
                }
            }

            // Определяем добавочные (slack/surplus) и искусственные (artificial) переменные
            int slackCount = 0;
            int artCount = 0;
            for (int i = 0; i < m; i++)
            {
                if (signs[i] == "<=") slackCount++;
                else if (signs[i] == ">=") { slackCount++; artCount++; }
                else if (signs[i] == "=") artCount++;
            }

            int totalCols = n + slackCount + artCount;
            double[,] tableau = new double[m + 1, totalCols + 1];
            int[] basis = new int[m];
            bool[] isArtificial = new bool[totalCols];

            int sIdx = n;
            int aIdx = n + slackCount;

            for (int i = 0; i < m; i++)
            {
                for (int j = 0; j < n; j++)
                    tableau[i, j] = A[i, j];

                tableau[i, totalCols] = b[i];

                if (signs[i] == "<=")
                {
                    tableau[i, sIdx] = 1.0;
                    basis[i] = sIdx;
                    sIdx++;
                }
                else if (signs[i] == ">=")
                {
                    tableau[i, sIdx] = -1.0;
                    sIdx++;
                    tableau[i, aIdx] = 1.0;
                    isArtificial[aIdx] = true;
                    basis[i] = aIdx;
                    aIdx++;
                }
                else // "="
                {
                    tableau[i, aIdx] = 1.0;
                    isArtificial[aIdx] = true;
                    basis[i] = aIdx;
                    aIdx++;
                }
            }

            // Фаза 1: минимизация суммы искусственных переменных (максимизация -sum(w_i))
            if (artCount > 0)
            {
                for (int j = 0; j < totalCols; j++)
                {
                    if (isArtificial[j])
                        tableau[m, j] = -1.0;
                }

                // Вычитаем базисные строки искусственных переменных из целевой строки Фазы 1
                for (int i = 0; i < m; i++)
                {
                    if (isArtificial[basis[i]])
                    {
                        for (int j = 0; j <= totalCols; j++)
                            tableau[m, j] += tableau[i, j];
                    }
                }

                int status1 = RunSimplexIterations(tableau, basis, m, totalCols, EPS);
                if (status1 != 0 || tableau[m, totalCols] < -EPS)
                {
                    return "Задача не имеет допустимых решений (система ограничений несовместна).";
                }

                // Выводим искусственные переменные из базиса, если они остались на нулевом уровне
                for (int i = 0; i < m; i++)
                {
                    if (isArtificial[basis[i]])
                    {
                        int pivotCol = -1;
                        for (int j = 0; j < n + slackCount; j++)
                        {
                            if (Math.Abs(tableau[i, j]) > EPS)
                            {
                                pivotCol = j;
                                break;
                            }
                        }
                        if (pivotCol != -1)
                        {
                            Pivot(tableau, i, pivotCol, m, totalCols);
                            basis[i] = pivotCol;
                        }
                    }
                }
            }

            // Фаза 2: оптимизация исходной целевой функции (приводим к задаче максимизации)
            int activeCols = n + slackCount;
            double[,] phase2 = new double[m + 1, activeCols + 1];
            for (int i = 0; i < m; i++)
            {
                for (int j = 0; j < activeCols; j++)
                    phase2[i, j] = tableau[i, j];
                phase2[i, activeCols] = tableau[i, totalCols];
            }

            for (int j = 0; j < n; j++)
            {
                phase2[m, j] = isMax ? origC[j] : -origC[j];
            }

            // Приводим целевую строку к базисному виду
            for (int i = 0; i < m; i++)
            {
                int bCol = basis[i];
                if (bCol < activeCols && Math.Abs(phase2[m, bCol]) > EPS)
                {
                    double factor = phase2[m, bCol];
                    for (int j = 0; j <= activeCols; j++)
                        phase2[m, j] -= factor * phase2[i, j];
                }
            }

            int status2 = RunSimplexIterations(phase2, basis, m, activeCols, EPS);
            if (status2 == 1)
            {
                return "Целевая функция не ограничена в области допустимых решений.";
            }

            double[] xResult = new double[n];
            for (int i = 0; i < m; i++)
            {
                if (basis[i] < n)
                {
                    xResult[basis[i]] = phase2[i, activeCols];
                }
            }

            // В симплекс-таблице RHS целевой строки хранит -F_max
            double optValue = isMax ? -phase2[m, activeCols] : phase2[m, activeCols];
            if (Math.Abs(optValue) < EPS) optValue = 0;

            StringBuilder sb = new StringBuilder();
            sb.AppendLine($"Оптимальное решение найдено ({(isMax ? "max" : "min")}):");
            sb.AppendLine($"F(X*) = {Math.Round(optValue, 4)}");
            sb.AppendLine("Значения переменных:");
            for (int j = 0; j < n; j++)
            {
                double val = Math.Abs(xResult[j]) < EPS ? 0 : Math.Round(xResult[j], 4);
                sb.AppendLine($"  X{j + 1} = {val}");
            }

            return sb.ToString();
        }

        private int RunSimplexIterations(double[,] tableau, int[] basis, int m, int cols, double eps)
        {
            int maxIter = 500;
            for (int iter = 0; iter < maxIter; iter++)
            {
                int pivotCol = -1;
                double maxCoeff = eps;
                for (int j = 0; j < cols; j++)
                {
                    if (tableau[m, j] > maxCoeff)
                    {
                        maxCoeff = tableau[m, j];
                        pivotCol = j;
                    }
                }

                if (pivotCol == -1)
                    return 0; // Оптимум достигнут

                int pivotRow = -1;
                double minRatio = double.PositiveInfinity;
                for (int i = 0; i < m; i++)
                {
                    if (tableau[i, pivotCol] > eps)
                    {
                        double ratio = tableau[i, cols] / tableau[i, pivotCol];
                        if (ratio < minRatio - eps)
                        {
                            minRatio = ratio;
                            pivotRow = i;
                        }
                    }
                }

                if (pivotRow == -1)
                    return 1; // Функция не ограничена

                Pivot(tableau, pivotRow, pivotCol, m, cols);
                basis[pivotRow] = pivotCol;
            }
            return 0;
        }

        private void Pivot(double[,] tableau, int pivotRow, int pivotCol, int m, int cols)
        {
            double pivotVal = tableau[pivotRow, pivotCol];
            for (int j = 0; j <= cols; j++)
                tableau[pivotRow, j] /= pivotVal;

            for (int i = 0; i <= m; i++)
            {
                if (i == pivotRow) continue;
                double factor = tableau[i, pivotCol];
                for (int j = 0; j <= cols; j++)
                    tableau[i, j] -= factor * tableau[pivotRow, j];
            }
        }

        // Выгрузка в Excel через Microsoft.Office.Interop.Excel по стилю транспортной задачи
        private void ExcelBtn_Click(object sender, RoutedEventArgs e)
        {
            if (_lastC == null || _lastA == null)
            {
                MessageBox.Show("Сначала выполните расчёт задачи.", "Информация", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            int m = _lastA.GetLength(0);
            int n = _lastA.GetLength(1);

            var application = new Excel.Application();
            application.SheetsInNewWorkbook = 1;
            Excel.Workbook workbook = application.Workbooks.Add(Type.Missing);

            Excel.Worksheet worksheet = application.Worksheets.Item[1];
            worksheet.Name = "Лист";

            // Левая таблица (Оптимальный план X* и значение F(X*)) начинается со столбца 1 (A)
            // Правая таблица (Исходная математическая модель ЗЛП) начинается с отступом
            int leftStartCol = 1;
            int rightStartCol = leftStartCol + n + 4;

            DrawSolutionTable(
                worksheet: worksheet,
                startCol: leftStartCol,
                xResult: _lastXResult,
                optValue: _lastOptValue,
                isMax: _lastIsMax,
                statusNote: _lastStatusMessage
            );

            DrawModelTable(
                worksheet: worksheet,
                startCol: rightStartCol,
                c: _lastC,
                a: _lastA,
                signs: _lastSigns,
                b: _lastB,
                isMax: _lastIsMax
            );

            worksheet.Columns.AutoFit();

            // Чтобы объединённые шапки над X1..Xn не обрезались при малом n
            for (int j = 0; j < n; j++)
            {
                Excel.Range col1 = worksheet.Columns[leftStartCol + 1 + j];
                if ((double)col1.ColumnWidth < 10) col1.ColumnWidth = 10;

                Excel.Range col2 = worksheet.Columns[rightStartCol + 1 + j];
                if ((double)col2.ColumnWidth < 12) col2.ColumnWidth = 12;
            }

            application.Visible = true;
        }

        private void DrawSolutionTable(
            Excel.Worksheet worksheet,
            int startCol,
            double[] xResult,
            double? optValue,
            bool isMax,
            string statusNote)
        {
            int n = _lastC.Length;
            int firstVarCol = startCol + 1;
            int lastVarCol = startCol + n;
            int funcCol = lastVarCol + 1;

            int headerRow1 = 1;
            int headerRow2 = 2;
            int valueRow = 3;

            // Шапка: "Оптимальный план" (объединение 2 строк)
            worksheet.Cells[headerRow1, startCol] = "Оптимальный план";
            Excel.Range planHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, startCol], worksheet.Cells[headerRow2, startCol]];
            planHeaderRange.Merge();

            // Шапка: "Переменные" (объединение по всем столбцам X1..Xn)
            worksheet.Cells[headerRow1, firstVarCol] = "Переменные";
            Excel.Range varsHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, firstVarCol], worksheet.Cells[headerRow1, lastVarCol]];
            varsHeaderRange.Merge();

            for (int j = 0; j < n; j++)
            {
                worksheet.Cells[headerRow2, firstVarCol + j] = $"X{j + 1}";
            }

            // Шапка: "F(X*) -> max/min" (объединение 2 строк)
            worksheet.Cells[headerRow1, funcCol] = $"F(X*) -> {(isMax ? "max" : "min")}";
            Excel.Range funcHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, funcCol], worksheet.Cells[headerRow2, funcCol]];
            funcHeaderRange.Merge();

            // Строка значений оптимального решения
            worksheet.Cells[valueRow, startCol] = "X*";
            if (xResult != null && optValue.HasValue)
            {
                for (int j = 0; j < n; j++)
                {
                    worksheet.Cells[valueRow, firstVarCol + j] = xResult[j];
                }
                worksheet.Cells[valueRow, funcCol] = optValue.Value;
            }
            else
            {
                worksheet.Cells[valueRow, firstVarCol] = string.IsNullOrEmpty(statusNote) ? "Решение не найдено" : statusNote;
                Excel.Range noSolRange = worksheet.Range[worksheet.Cells[valueRow, firstVarCol], worksheet.Cells[valueRow, funcCol]];
                noSolRange.Merge();
            }

            Excel.Range fullTableRange = worksheet.Range[worksheet.Cells[headerRow1, startCol], worksheet.Cells[valueRow, funcCol]];
            fullTableRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            fullTableRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;

            fullTableRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            fullTableRange.Borders.Weight = Excel.XlBorderWeight.xlThin;
        }

        private void DrawModelTable(
            Excel.Worksheet worksheet,
            int startCol,
            double[] c,
            double[,] a,
            string[] signs,
            double[] b,
            bool isMax)
        {
            int m = a.GetLength(0);
            int n = a.GetLength(1);

            int firstVarCol = startCol + 1;
            int lastVarCol = startCol + n;
            int signCol = lastVarCol + 1;
            int rhsCol = signCol + 1;

            int headerRow1 = 1;
            int headerRow2 = 2;
            int firstConstraintRow = 3;
            int lastConstraintRow = firstConstraintRow + m - 1;
            int objectiveRow = lastConstraintRow + 1;

            // Шапка: "Условия ЗЛП" (объединение 2 строк)
            worksheet.Cells[headerRow1, startCol] = "Условия ЗЛП";
            Excel.Range condHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, startCol], worksheet.Cells[headerRow2, startCol]];
            condHeaderRange.Merge();

            // Шапка: "Коэффициенты при переменных"
            worksheet.Cells[headerRow1, firstVarCol] = "Коэффициенты при переменных";
            Excel.Range coefHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, firstVarCol], worksheet.Cells[headerRow1, lastVarCol]];
            coefHeaderRange.Merge();

            for (int j = 0; j < n; j++)
            {
                worksheet.Cells[headerRow2, firstVarCol + j] = $"X{j + 1}";
            }

            // Шапка: "Знак" (объединение 2 строк)
            worksheet.Cells[headerRow1, signCol] = "Знак";
            Excel.Range signHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, signCol], worksheet.Cells[headerRow2, signCol]];
            signHeaderRange.Merge();

            // Шапка: "Правая часть (b)" (объединение 2 строк)
            worksheet.Cells[headerRow1, rhsCol] = "Правая часть (b)";
            Excel.Range rhsHeaderRange = worksheet.Range[worksheet.Cells[headerRow1, rhsCol], worksheet.Cells[headerRow2, rhsCol]];
            rhsHeaderRange.Merge();

            // Строки ограничений 1..m
            for (int i = 0; i < m; i++)
            {
                int r = firstConstraintRow + i;
                worksheet.Cells[r, startCol] = $"Ограничение {i + 1}";

                for (int j = 0; j < n; j++)
                {
                    worksheet.Cells[r, firstVarCol + j] = a[i, j];
                }

                worksheet.Cells[r, signCol] = signs[i];
                worksheet.Cells[r, rhsCol] = b[i];
            }

            // Строка целевой функции F(X)
            worksheet.Cells[objectiveRow, startCol] = "Целевая функция F(X)";
            for (int j = 0; j < n; j++)
            {
                worksheet.Cells[objectiveRow, firstVarCol + j] = c[j];
            }
            worksheet.Cells[objectiveRow, signCol] = "->";
            worksheet.Cells[objectiveRow, rhsCol] = isMax ? "max" : "min";

            Excel.Range fullTableRange = worksheet.Range[worksheet.Cells[headerRow1, startCol], worksheet.Cells[objectiveRow, rhsCol]];
            fullTableRange.HorizontalAlignment = Excel.XlHAlign.xlHAlignCenter;
            fullTableRange.VerticalAlignment = Excel.XlVAlign.xlVAlignCenter;

            fullTableRange.Borders.LineStyle = Excel.XlLineStyle.xlContinuous;
            fullTableRange.Borders.Weight = Excel.XlBorderWeight.xlThin;
        }
    }
}
