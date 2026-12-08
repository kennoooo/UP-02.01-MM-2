using ClosedXML.Excel;
using Microsoft.Win32;
using System.Data;
using System.Globalization;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace WpfApp1
{
    public partial class MainWindow : Window
    {
        private const int MaxSize = 20;
        private const int MaxIterations = 1000;
        private const double Eps = 1e-9;

        private DataTable _inputTable;
        private DataTable _resultTable;
        private int _cons = 3;   // количество ограничений (строк)
        private int _vars = 2;   // количество переменных (столбцов)
        private string _resultMethod = "";
        private string _resultF = "";
        private string _resultPlan = "";
        private string _resultLog = "";

        public MainWindow()
        {
            InitializeComponent();
            BuildInputGrid(_cons, _vars);
        }

        // ---------- Цель оптимизации (max / min) ----------

        private bool IsMin => CmbGoal.SelectedIndex == 1;

        private string GoalLabel() => IsMin ? "F → min" : "F → max";

        private void UpdateTitle()
        {
            TxtInputTitle.Text = $"Ввод исходных данных (ограничений: {_cons}, переменных: {_vars}). " +
                                 $"{GoalLabel()}, ограничения вида ≤, xj ≥ 0";
        }

        private void CmbGoal_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_inputTable == null) return; // событие приходит при создании окна
            _inputTable.Rows[0][0] = GoalLabel();
            UpdateTitle();
            ResetResult();
        }

        // ---------- Таблица ввода ----------

        private void BuildInputGrid(int cons, int vars)
        {
            _cons = cons;
            _vars = vars;

            _inputTable = new DataTable();
            _inputTable.Columns.Add("Показатель", typeof(string));
            for (int j = 0; j < _vars; j++)
                _inputTable.Columns.Add($"x{j + 1}", typeof(string));
            _inputTable.Columns.Add("Запас (bi)", typeof(string));

            // первая строка - коэффициенты целевой функции F = c1*x1 + ... -> max
            DataRow fRow = _inputTable.NewRow();
            fRow[0] = GoalLabel();
            for (int j = 0; j < _vars; j++)
                fRow[j + 1] = "0";
            fRow[_vars + 1] = "-";
            _inputTable.Rows.Add(fRow);

            // далее - строки ограничений a_i1*x1 + ... <= b_i
            for (int i = 0; i < _cons; i++)
            {
                DataRow row = _inputTable.NewRow();
                row[0] = $"Ограничение {i + 1}";
                for (int j = 0; j <= _vars; j++)
                    row[j + 1] = "0";
                _inputTable.Rows.Add(row);
            }

            RefreshInputGridColumns();
            UpdateTitle();
            ResetResult();
        }

        private void RefreshInputGridColumns()
        {
            InputGrid.Columns.Clear();
            for (int c = 0; c < _inputTable.Columns.Count; c++)
            {
                DataColumn col = _inputTable.Columns[c];
                InputGrid.Columns.Add(new DataGridTextColumn
                {
                    Header = col.ColumnName,
                    Binding = new Binding($"[{col.ColumnName}]"),
                    IsReadOnly = (c == 0)
                });
            }
            InputGrid.ItemsSource = _inputTable.DefaultView;
        }

        private void ResetResult()
        {
            ResultGrid.ItemsSource = null;
            ResultGrid.Columns.Clear();
            _resultTable = null;
            _resultMethod = "";
            _resultF = "";
            _resultPlan = "";
            _resultLog = "";
            TxtLog.Text = "";
            TxtMethodInfo.Text = "Введите данные и нажмите «Решить»";
            TxtTotalCost.Text = "Целевая функция F(x) = 0";
            TxtPlan.Text = "";
        }

        private void BtnCreate_Click(object sender, RoutedEventArgs e)
        {
            if (!int.TryParse(TxtRows.Text.Trim(), out int cons) ||
                !int.TryParse(TxtCols.Text.Trim(), out int vars) ||
                cons < 1 || vars < 1 || cons > MaxSize || vars > MaxSize)
            {
                MessageBox.Show($"Введите целые числа от 1 до {MaxSize} для количества ограничений и переменных.",
                    "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            if (MessageBox.Show("Таблица будет создана заново, введённые данные пропадут. Продолжить?",
                "Новая таблица", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;

            InputGrid.CommitEdit(DataGridEditingUnit.Row, true);
            BuildInputGrid(cons, vars);
        }

        private void BtnClear_Click(object sender, RoutedEventArgs e)
        {
            if (MessageBox.Show("Стереть все введённые данные и результат?",
                "Очистка", MessageBoxButton.YesNo, MessageBoxImage.Question) != MessageBoxResult.Yes)
                return;

            InputGrid.CommitEdit(DataGridEditingUnit.Row, true);
            BuildInputGrid(_cons, _vars);
        }

        // ---------- Чтение и проверка данных ----------

        private static bool TryParseNumber(object value, out double result)
        {
            string text = (Convert.ToString(value) ?? "").Trim().Replace(',', '.');
            if (text.Length == 0)
            {
                result = 0;
                return true;
            }
            return double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out result)
                   && !double.IsNaN(result) && !double.IsInfinity(result);
        }

        private static string Fmt(double v)
        {
            if (Math.Abs(v) < Eps) v = 0;
            return Math.Round(v, 4).ToString("0.####", CultureInfo.CurrentCulture);
        }

        private bool TryReadData(out double[] c, out double[,] a, out double[] b)
        {
            c = new double[_vars];
            a = new double[_cons, _vars];
            b = new double[_cons];

            for (int j = 0; j < _vars; j++)
            {
                if (!TryParseNumber(_inputTable.Rows[0][j + 1], out c[j]))
                    return ShowInputError();
            }

            for (int i = 0; i < _cons; i++)
            {
                for (int j = 0; j < _vars; j++)
                {
                    if (!TryParseNumber(_inputTable.Rows[i + 1][j + 1], out a[i, j]))
                        return ShowInputError();
                }
                if (!TryParseNumber(_inputTable.Rows[i + 1][_vars + 1], out b[i]))
                    return ShowInputError();

                if (b[i] < 0)
                {
                    MessageBox.Show($"Запас ресурса в ограничении {i + 1} отрицательный. " +
                        "Для начального опорного плана все bi должны быть неотрицательными.",
                        "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Error);
                    return false;
                }
            }
            return true;
        }

        private static bool ShowInputError()
        {
            MessageBox.Show("Проверьте корректность введенных чисел. Все значения должны быть числами (целыми или десятичными).",
                "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }

        // ---------- Симплекс-метод ----------

        private void BtnSolve_Click(object sender, RoutedEventArgs e)
        {
            InputGrid.CommitEdit(DataGridEditingUnit.Row, true);
            if (!TryReadData(out double[] c, out double[,] a, out double[] b)) return;
            SolveSimplex(c, a, b);
        }

        private void SolveSimplex(double[] c, double[,] a, double[] b)
        {
            int n = _vars;
            int m = _cons;

            // симплекс-таблица: m строк ограничений + F-строка; n столбцов свободных переменных + столбец свободных членов
            double[,] t = new double[m + 1, n + 1];
            string[] basis = new string[m];
            string[] free = new string[n];

            for (int j = 0; j < n; j++)
            {
                free[j] = $"x{j + 1}";
                // max F: в F-строку пишем -cj; min F заменяем на max(-F), поэтому пишем +cj
                t[m, j] = IsMin ? c[j] : -c[j];
            }
            for (int i = 0; i < m; i++)
            {
                basis[i] = $"x{n + i + 1}";
                for (int j = 0; j < n; j++)
                    t[i, j] = a[i, j];
                t[i, n] = b[i];
            }

            var log = new StringBuilder();
            if (IsMin)
                log.AppendLine("Задача на минимум: решаем эквивалентную задачу F' = -F -> max,\nв F-строке записаны +cj; итоговое F = -F'.\n");
            AppendTable(log, "Таблица 1. Начальный план", BuildTable(t, basis, free));

            int iteration = 1;
            while (true)
            {
                // выбор разрешающего столбца - наименьший отрицательный элемент F-строки
                int k = -1;
                double minValue = -Eps;
                for (int j = 0; j < n; j++)
                {
                    if (t[m, j] < minValue)
                    {
                        minValue = t[m, j];
                        k = j;
                    }
                }

                if (k == -1)
                {
                    log.AppendLine("В F-строке нет отрицательных элементов - план оптимален.");
                    break;
                }

                // выбор разрешающей строки - минимальное симплексное отношение
                int r = -1;
                double bestRatio = double.MaxValue;
                var ratios = new StringBuilder();
                for (int i = 0; i < m; i++)
                {
                    if (t[i, k] > Eps)
                    {
                        double ratio = t[i, n] / t[i, k];
                        ratios.Append($"{basis[i]}: {Fmt(ratio)}; ");
                        if (ratio < bestRatio - Eps)
                        {
                            bestRatio = ratio;
                            r = i;
                        }
                    }
                }

                if (r == -1)
                {
                    log.AppendLine($"В столбце {free[k]} нет положительных элементов - целевая функция не ограничена.");
                    ShowUnbounded(log.ToString());
                    return;
                }

                log.AppendLine($"Разрешающий столбец: {free[k]} (F-строка: {Fmt(t[m, k])}).");
                log.AppendLine($"Симплексные отношения: {ratios}");
                log.AppendLine($"Разрешающая строка: {basis[r]}, разрешающий элемент = {Fmt(t[r, k])}.");
                log.AppendLine();

                t = Pivot(t, r, k, m, n);
                (basis[r], free[k]) = (free[k], basis[r]);

                iteration++;
                if (iteration > MaxIterations)
                {
                    MessageBox.Show("Превышено допустимое число итераций. Возможно зацикливание.",
                        "Ошибка решения", MessageBoxButton.OK, MessageBoxImage.Error);
                    return;
                }

                AppendTable(log, $"Таблица {iteration}. Итерация {iteration - 1}", BuildTable(t, basis, free));
            }

            DisplayResult(t, basis, free, log.ToString());
        }

        // Шаг модифицированных жордановых исключений (формулы пересчета симплекс-таблицы)
        private static double[,] Pivot(double[,] t, int r, int k, int m, int n)
        {
            double p = t[r, k];
            double[,] nt = new double[m + 1, n + 1];
            for (int i = 0; i <= m; i++)
            {
                for (int j = 0; j <= n; j++)
                {
                    if (i == r && j == k) nt[i, j] = 1.0 / p;
                    else if (i == r) nt[i, j] = t[r, j] / p;
                    else if (j == k) nt[i, j] = -t[i, k] / p;
                    else nt[i, j] = t[i, j] - t[i, k] * t[r, j] / p;
                }
            }
            return nt;
        }

        private DataTable BuildTable(double[,] t, string[] basis, string[] free)
        {
            int m = basis.Length;
            int n = free.Length;

            DataTable dt = new DataTable();
            dt.Columns.Add("Базис", typeof(string));
            for (int j = 0; j < n; j++)
                dt.Columns.Add(free[j], typeof(string));
            dt.Columns.Add("Свободные члены", typeof(string));

            for (int i = 0; i < m; i++)
            {
                DataRow row = dt.NewRow();
                row[0] = basis[i];
                for (int j = 0; j <= n; j++)
                    row[j + 1] = Fmt(t[i, j]);
                dt.Rows.Add(row);
            }

            DataRow fRow = dt.NewRow();
            fRow[0] = "F-строка";
            for (int j = 0; j <= n; j++)
                fRow[j + 1] = Fmt(t[m, j]);
            dt.Rows.Add(fRow);
            return dt;
        }

        private static void AppendTable(StringBuilder sb, string title, DataTable dt)
        {
            sb.AppendLine(title);
            foreach (DataColumn col in dt.Columns)
                sb.Append((col.ColumnName.Length > 9 ? "Св.члены" : col.ColumnName).PadRight(10));
            sb.AppendLine();
            foreach (DataRow row in dt.Rows)
            {
                foreach (object cell in row.ItemArray)
                    sb.Append(Convert.ToString(cell).PadRight(10));
                sb.AppendLine();
            }
            sb.AppendLine();
        }

        private void ShowResultGrid(DataTable dt)
        {
            ResultGrid.ItemsSource = null;
            ResultGrid.Columns.Clear();
            foreach (DataColumn col in dt.Columns)
            {
                ResultGrid.Columns.Add(new DataGridTextColumn
                {
                    Header = col.ColumnName,
                    Binding = new Binding($"[{col.ColumnName}]")
                });
            }
            ResultGrid.ItemsSource = dt.DefaultView;
        }

        private void ShowUnbounded(string logText)
        {
            ResultGrid.ItemsSource = null;
            ResultGrid.Columns.Clear();
            _resultTable = null;
            _resultLog = logText;
            _resultMethod = "Симплекс-метод";
            _resultF = "Целевая функция не ограничена, оптимального плана нет";
            _resultPlan = "";
            TxtLog.Text = logText;
            TxtMethodInfo.Text = "Выбран метод: симплекс-метод";
            TxtTotalCost.Text = _resultF;
            TxtPlan.Text = "";
        }

        private void DisplayResult(double[,] t, string[] basis, string[] free, string logText)
        {
            int n = _vars;
            int m = _cons;

            // значения всех переменных x1..x(n+m): базисные равны свободным членам, свободные - нулю
            double[] values = new double[n + m];
            for (int i = 0; i < m; i++)
            {
                int index = int.Parse(basis[i].Substring(1)) - 1;
                values[index] = t[i, n];
            }

            double f = IsMin ? -t[m, n] : t[m, n];

            var plan = new StringBuilder();
            for (int j = 0; j < n; j++)
            {
                if (j > 0) plan.Append("; ");
                plan.Append(Fmt(values[j]));
            }
            var rest = new StringBuilder();
            for (int i = 0; i < m; i++)
            {
                if (i > 0) rest.Append("; ");
                rest.Append(Fmt(values[n + i]));
            }

            DataTable dt = BuildTable(t, basis, free);
            ShowResultGrid(dt);

            _resultTable = dt;
            _resultLog = logText;
            _resultMethod = IsMin ? "Выбран метод: симплекс-метод (поиск минимума)" : "Выбран метод: симплекс-метод (поиск максимума)";
            _resultF = $"Целевая функция F(x) = {Fmt(f)} ({(IsMin ? "минимум" : "максимум")})";
            _resultPlan = $"Оптимальный план X* = ({plan}); остатки ресурсов (дополнительные переменные) = ({rest})";

            TxtLog.Text = logText;
            TxtMethodInfo.Text = _resultMethod;
            TxtTotalCost.Text = _resultF;
            TxtPlan.Text = _resultPlan;
        }

        // ---------- Экспорт в Excel ----------

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            InputGrid.CommitEdit(DataGridEditingUnit.Row, true);
            var dialog = new SaveFileDialog
            {
                Filter = "Excel (*.xlsx)|*.xlsx",
                FileName = "simplex_task.xlsx"
            };
            if (dialog.ShowDialog() != true) return;
            try
            {
                using (var wb = new XLWorkbook())
                {
                    var wsInput = wb.Worksheets.Add("Исходные данные");
                    WriteTable(wsInput, _inputTable);
                    if (_resultTable != null)
                    {
                        var wsResult = wb.Worksheets.Add("Результат");
                        WriteTable(wsResult, _resultTable);
                        int r = _resultTable.Rows.Count + 3;
                        wsResult.Cell(r, 1).Value = _resultMethod;
                        wsResult.Cell(r + 1, 1).Value = _resultF;
                        wsResult.Cell(r + 2, 1).Value = _resultPlan;
                        wsResult.Cell(r, 1).Style.Font.Bold = true;
                        wsResult.Cell(r + 1, 1).Style.Font.Bold = true;
                    }
                    wb.SaveAs(dialog.FileName);
                }
                MessageBox.Show("Данные сохранены в файл.", "Экспорт", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Не удалось сохранить файл (возможно, он открыт в Excel):\n" + ex.Message,
                    "Ошибка экспорта", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private static void WriteTable(IXLWorksheet ws, DataTable dt)
        {
            for (int c = 0; c < dt.Columns.Count; c++)
            {
                var header = ws.Cell(1, c + 1);
                header.Value = dt.Columns[c].ColumnName;
                header.Style.Font.Bold = true;
            }
            for (int r = 0; r < dt.Rows.Count; r++)
            {
                for (int c = 0; c < dt.Columns.Count; c++)
                {
                    string text = Convert.ToString(dt.Rows[r][c]) ?? "";
                    var cell = ws.Cell(r + 2, c + 1);
                    if (c > 0 && TryParseNumber(text, out double number) && text.Trim().Length > 0)
                        cell.Value = number;
                    else
                        cell.Value = text;
                }
            }
            ws.Columns().AdjustToContents();
        }

        // ---------- Импорт из Excel ----------

        private void BtnImport_Click(object sender, RoutedEventArgs e)
        {
            var dialog = new OpenFileDialog { Filter = "Excel (*.xlsx)|*.xlsx" };
            if (dialog.ShowDialog() != true) return;
            try
            {
                string[,] values;
                int cons, vars;
                bool isMin;
                using (var wb = new XLWorkbook(dialog.FileName))
                {
                    var ws = wb.Worksheet(1);
                    var lastRowUsed = ws.LastRowUsed();
                    var lastColUsed = ws.LastColumnUsed();
                    if (lastRowUsed == null || lastColUsed == null)
                        throw new FormatException("Лист пуст.");

                    isMin = ws.Cell(2, 1).GetString().ToLower().Contains("min");

                    // строка 1 - заголовки, строка 2 - F, далее ограничения; столбец 1 - подписи, последний - bi
                    cons = lastRowUsed.RowNumber() - 2;
                    vars = lastColUsed.ColumnNumber() - 2;
                    if (cons < 1 || vars < 1 || cons > MaxSize || vars > MaxSize)
                        throw new FormatException(
                            $"Неверный размер таблицы в файле. Допустимо от 1 до {MaxSize} ограничений и переменных.");

                    values = new string[cons + 1, vars + 1];
                    for (int i = 0; i <= cons; i++)
                    {
                        for (int j = 0; j <= vars; j++)
                        {
                            if (i == 0 && j == vars) continue; // у F-строки нет запаса bi
                            var cell = ws.Cell(i + 2, j + 2);
                            string text = cell.GetString().Trim();
                            if (!TryParseNumber(text, out double parsed))
                                throw new FormatException(
                                    $"Ячейка {cell.Address}: нужно число, а там «{text}».");
                            if (j == vars && parsed < 0)
                                throw new FormatException(
                                    $"Ячейка {cell.Address}: запас ресурса не может быть отрицательным.");
                            values[i, j] = Fmt(parsed);
                        }
                    }
                }

                CmbGoal.SelectedIndex = isMin ? 1 : 0;
                BuildInputGrid(cons, vars);
                TxtRows.Text = cons.ToString();
                TxtCols.Text = vars.ToString();
                for (int i = 0; i <= cons; i++)
                {
                    for (int j = 0; j <= vars; j++)
                    {
                        if (i == 0 && j == vars) continue;
                        _inputTable.Rows[i][j + 1] = values[i, j];
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Не удалось загрузить данные:\n" + ex.Message,
                    "Ошибка импорта", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }
}
