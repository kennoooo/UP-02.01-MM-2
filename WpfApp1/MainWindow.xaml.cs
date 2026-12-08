using ClosedXML.Excel;
using Microsoft.Win32;
using System.Data;
using System.Linq;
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
                                 $"{GoalLabel()}, знак каждого ограничения выбирается в столбце «Знак», xj ≥ 0";
        }

        private void CmbGoal_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_inputTable == null) return; // событие приходит при создании окна
            _inputTable.Rows[0][0] = GoalLabel();
            UpdateTitle();
            ResetResult();
        }

        // ---------- Таблица ввода ----------

        private static readonly string[] SignItems = { "<=", ">=", "=" };

        private void BuildInputGrid(int cons, int vars)
        {
            _cons = cons;
            _vars = vars;

            _inputTable = new DataTable();
            _inputTable.Columns.Add("Показатель", typeof(string));
            for (int j = 0; j < _vars; j++)
                _inputTable.Columns.Add($"x{j + 1}", typeof(string));
            _inputTable.Columns.Add("Знак", typeof(string));
            _inputTable.Columns.Add("Запас (bi)", typeof(string));

            // первая строка - коэффициенты целевой функции F = c1*x1 + ... -> max / min
            DataRow fRow = _inputTable.NewRow();
            fRow[0] = GoalLabel();
            for (int j = 0; j < _vars; j++)
                fRow[j + 1] = "0";
            fRow[_vars + 1] = "";
            fRow[_vars + 2] = "-";
            _inputTable.Rows.Add(fRow);

            // далее - строки ограничений a_i1*x1 + ... (знак) b_i
            for (int i = 0; i < _cons; i++)
            {
                DataRow row = _inputTable.NewRow();
                row[0] = $"Ограничение {i + 1}";
                for (int j = 0; j < _vars; j++)
                    row[j + 1] = "0";
                row[_vars + 1] = "<=";
                row[_vars + 2] = "0";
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
                if (col.ColumnName == "Знак")
                {
                    // выбор знака ограничения из списка: <=, >=, =
                    InputGrid.Columns.Add(new DataGridComboBoxColumn
                    {
                        Header = col.ColumnName,
                        ItemsSource = SignItems,
                        SelectedItemBinding = new Binding($"[{col.ColumnName}]")
                        {
                            Mode = BindingMode.TwoWay,
                            UpdateSourceTrigger = UpdateSourceTrigger.PropertyChanged
                        }
                    });
                }
                else
                {
                    InputGrid.Columns.Add(new DataGridTextColumn
                    {
                        Header = col.ColumnName,
                        Binding = new Binding($"[{col.ColumnName}]"),
                        IsReadOnly = (c == 0)
                    });
                }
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

        // приводит запись знака к одному из "<=", ">=", "="; для неизвестного значения возвращает null
        private static string NormalizeSign(object value)
        {
            string s = (Convert.ToString(value) ?? "").Trim().Replace(" ", "");
            switch (s)
            {
                case "<=":
                case "≤":
                case "=<":
                    return "<=";
                case ">=":
                case "≥":
                case "=>":
                    return ">=";
                case "=":
                case "==":
                    return "=";
                default:
                    return null;
            }
        }

        private bool TryReadData(out double[] c, out double[,] a, out string[] signs, out double[] b)
        {
            c = new double[_vars];
            a = new double[_cons, _vars];
            signs = new string[_cons];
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

                signs[i] = NormalizeSign(_inputTable.Rows[i + 1][_vars + 1]);
                if (signs[i] == null)
                {
                    MessageBox.Show($"В ограничении {i + 1} не выбран знак. Выберите <=, >= или =.",
                        "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Error);
                    return false;
                }

                if (!TryParseNumber(_inputTable.Rows[i + 1][_vars + 2], out b[i]))
                    return ShowInputError();
            }
            return true;
        }

        private static bool ShowInputError()
        {
            MessageBox.Show("Проверьте корректность введенных чисел. Все значения должны быть числами (целыми или десятичными).",
                "Ошибка ввода", MessageBoxButton.OK, MessageBoxImage.Error);
            return false;
        }

        // ---------- Симплекс-метод (с искусственным базисом, двухфазный) ----------
        // Обозначения: x1..xn - исходные переменные, x(n+i) - дополнительная переменная i-го ограничения
        // (остаток для "<=", излишек для ">="), yi - искусственная переменная i-го ограничения.

        private void BtnSolve_Click(object sender, RoutedEventArgs e)
        {
            InputGrid.CommitEdit(DataGridEditingUnit.Row, true);
            if (!TryReadData(out double[] c, out double[,] a, out string[] signs, out double[] b)) return;
            try
            {
                SolveSimplex(c, a, signs, b);
            }
            catch (InvalidOperationException ex)
            {
                MessageBox.Show(ex.Message, "Ошибка решения", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SolveSimplex(double[] c, double[,] a, string[] signs, double[] b)
        {
            int n = _vars;
            int m = _cons;
            var log = new StringBuilder();

            if (IsMin)
                log.AppendLine("Задача на минимум: решаем эквивалентную задачу F' = -F -> max,\nитоговое F = -F'.\n");

            // 1. приводим ограничения к виду bi >= 0
            double[,] A = (double[,])a.Clone();
            double[] B = (double[])b.Clone();
            string[] S = (string[])signs.Clone();
            for (int i = 0; i < m; i++)
            {
                if (B[i] < 0)
                {
                    for (int j = 0; j < n; j++) A[i, j] = -A[i, j];
                    B[i] = -B[i];
                    S[i] = S[i] == "<=" ? ">=" : S[i] == ">=" ? "<=" : "=";
                    log.AppendLine($"Ограничение {i + 1}: bi < 0, обе части умножены на -1, знак стал «{S[i]}».");
                }
            }

            // 2. начальная таблица: свободные переменные x1..xn и излишки ">="-ограничений
            var free = new List<string>();
            for (int j = 0; j < n; j++) free.Add($"x{j + 1}");
            for (int i = 0; i < m; i++)
                if (S[i] == ">=") free.Add($"x{n + i + 1}");

            int cols = free.Count;
            var basis = new List<string>();
            double[,] t = new double[m + 1, cols + 1];
            for (int i = 0; i < m; i++)
            {
                basis.Add(S[i] == "<=" ? $"x{n + i + 1}" : $"y{i + 1}");
                for (int j = 0; j < n; j++) t[i, j] = A[i, j];
                if (S[i] == ">=") t[i, free.IndexOf($"x{n + i + 1}")] = -1;
                t[i, cols] = B[i];
            }

            bool hasArtificial = basis.Any(name => name.StartsWith("y"));
            int tableNo = 1;

            // стоимости для задачи на максимум (для min берём -c)
            Func<string, double> realCost = name =>
            {
                if (name[0] != 'x') return 0;
                int idx = int.Parse(name.Substring(1));
                return idx <= n ? (IsMin ? -c[idx - 1] : c[idx - 1]) : 0;
            };

            bool unbounded;
            if (hasArtificial)
            {
                // ФАЗА 1: максимизируем -(y1 + y2 + ...), то есть ищем допустимый опорный план
                log.AppendLine("ФАЗА 1. Искусственные переменные yi, цель: W = сумма yi -> min.\n");
                SetObjectiveRow(t, basis, free, name => name[0] == 'y' ? -1.0 : 0.0);
                AppendTable(log, "Таблица 1. Начальный план (фаза 1)", BuildTable(t, basis, free, "W-строка"));
                RunSimplex(ref t, basis, free, log, ref tableNo, "W-строка", out unbounded);

                if (t[basis.Count, free.Count] < -1e-7)
                {
                    log.AppendLine("Минимум W > 0: система ограничений несовместна.");
                    ShowNoSolution(log.ToString(), "Система ограничений несовместна, допустимых планов нет");
                    return;
                }

                // выводим оставшиеся искусственные переменные из базиса
                for (int i = 0; i < basis.Count;)
                {
                    if (basis[i][0] == 'y')
                    {
                        int k = -1;
                        for (int j = 0; j < free.Count; j++)
                            if (Math.Abs(t[i, j]) > Eps) { k = j; break; }

                        if (k == -1)
                        {
                            log.AppendLine($"Строка {basis[i]} состоит из нулей - ограничение лишнее, строка удалена.\n");
                            t = RemoveRow(t, i);
                            basis.RemoveAt(i);
                            continue;
                        }

                        log.AppendLine($"Искусственная переменная {basis[i]} осталась в базисе (равна 0): выводим её, разрешающий столбец {free[k]}.\n");
                        t = Pivot(t, i, k);
                        (basis[i], free[k]) = (free[k], basis[i]);
                        t = RemoveColumn(t, k);
                        free.RemoveAt(k);
                    }
                    i++;
                }

                log.AppendLine("ФАЗА 2. Исходная целевая функция, искусственные переменные удалены.\n");
                tableNo++;
                SetObjectiveRow(t, basis, free, realCost);
                AppendTable(log, $"Таблица {tableNo}. Начальный план (фаза 2)", BuildTable(t, basis, free, "F-строка"));
            }
            else
            {
                SetObjectiveRow(t, basis, free, realCost);
                AppendTable(log, "Таблица 1. Начальный план", BuildTable(t, basis, free, "F-строка"));
            }

            if (!RunSimplex(ref t, basis, free, log, ref tableNo, "F-строка", out unbounded) && unbounded)
            {
                ShowNoSolution(log.ToString(), "Целевая функция не ограничена, оптимального плана нет");
                return;
            }

            DisplayResult(t, basis, free, log.ToString());
        }

        // Выполняет итерации симплекс-метода до оптимальности. Возвращает true, если план оптимален.
        private bool RunSimplex(ref double[,] t, List<string> basis, List<string> free, StringBuilder log,
                                ref int tableNo, string rowLabel, out bool unbounded)
        {
            unbounded = false;
            int iteration = 0;
            while (true)
            {
                int m = basis.Count;
                int n = free.Count;

                // разрешающий столбец - наименьший отрицательный элемент последней строки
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
                    log.AppendLine($"В {rowLabel} нет отрицательных элементов - план оптимален.\n");
                    return true;
                }

                // разрешающая строка - минимальное симплексное отношение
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
                    unbounded = true;
                    return false;
                }

                log.AppendLine($"Разрешающий столбец: {free[k]} ({rowLabel}: {Fmt(t[m, k])}).");
                log.AppendLine($"Симплексные отношения: {ratios}");
                log.AppendLine($"Разрешающая строка: {basis[r]}, разрешающий элемент = {Fmt(t[r, k])}.");

                t = Pivot(t, r, k);
                (basis[r], free[k]) = (free[k], basis[r]);

                // искусственная переменная, покинувшая базис, больше не нужна - столбец удаляем
                if (free[k][0] == 'y')
                {
                    log.AppendLine($"Переменная {free[k]} вышла из базиса, её столбец удалён.");
                    t = RemoveColumn(t, k);
                    free.RemoveAt(k);
                }
                log.AppendLine();

                iteration++;
                tableNo++;
                if (iteration > MaxIterations)
                    throw new InvalidOperationException("Превышено допустимое число итераций. Возможно зацикливание.");

                AppendTable(log, $"Таблица {tableNo}. Итерация {iteration}", BuildTable(t, basis, free, rowLabel));
            }
        }

        // Последняя строка: F = F0 - сумма(fk * свободная_k); fk = sum(cost_i * t_ik) - cost_k, F0 = sum(cost_i * b_i)
        private static void SetObjectiveRow(double[,] t, List<string> basis, List<string> free, Func<string, double> cost)
        {
            int m = basis.Count;
            int n = free.Count;
            for (int k = 0; k < n; k++)
            {
                double f = -cost(free[k]);
                for (int i = 0; i < m; i++)
                    f += cost(basis[i]) * t[i, k];
                t[m, k] = f;
            }
            double f0 = 0;
            for (int i = 0; i < m; i++)
                f0 += cost(basis[i]) * t[i, n];
            t[m, n] = f0;
        }

        // Шаг модифицированных жордановых исключений (формулы пересчета симплекс-таблицы)
        private static double[,] Pivot(double[,] t, int r, int k)
        {
            int rows = t.GetLength(0);
            int cols = t.GetLength(1);
            double p = t[r, k];
            double[,] nt = new double[rows, cols];
            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    if (i == r && j == k) nt[i, j] = 1.0 / p;
                    else if (i == r) nt[i, j] = t[r, j] / p;
                    else if (j == k) nt[i, j] = -t[i, k] / p;
                    else nt[i, j] = t[i, j] - t[i, k] * t[r, j] / p;
                }
            }
            return nt;
        }

        private static double[,] RemoveColumn(double[,] t, int k)
        {
            int rows = t.GetLength(0);
            int cols = t.GetLength(1);
            double[,] nt = new double[rows, cols - 1];
            for (int i = 0; i < rows; i++)
                for (int j = 0, q = 0; j < cols; j++)
                    if (j != k) nt[i, q++] = t[i, j];
            return nt;
        }

        private static double[,] RemoveRow(double[,] t, int r)
        {
            int rows = t.GetLength(0);
            int cols = t.GetLength(1);
            double[,] nt = new double[rows - 1, cols];
            for (int i = 0, q = 0; i < rows; i++)
            {
                if (i == r) continue;
                for (int j = 0; j < cols; j++) nt[q, j] = t[i, j];
                q++;
            }
            return nt;
        }

        private DataTable BuildTable(double[,] t, List<string> basis, List<string> free, string lastRowName)
        {
            int m = basis.Count;
            int n = free.Count;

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
            fRow[0] = lastRowName;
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

        private void ShowNoSolution(string logText, string message)
        {
            ResultGrid.ItemsSource = null;
            ResultGrid.Columns.Clear();
            _resultTable = null;
            _resultLog = logText;
            _resultMethod = "Симплекс-метод";
            _resultF = message;
            _resultPlan = "";
            TxtLog.Text = logText;
            TxtMethodInfo.Text = "Выбран метод: симплекс-метод";
            TxtTotalCost.Text = message;
            TxtPlan.Text = "";
        }

        private void DisplayResult(double[,] t, List<string> basis, List<string> free, string logText)
        {
            int n = _vars;
            int m = _cons;
            int rows = basis.Count;
            int cols = free.Count;

            // значения x1..x(n+m): базисные равны свободным членам, свободные - нулю
            double[] values = new double[n + m];
            for (int i = 0; i < rows; i++)
            {
                if (basis[i][0] != 'x') continue;
                int index = int.Parse(basis[i].Substring(1)) - 1;
                values[index] = t[i, cols];
            }

            double f = IsMin ? -t[rows, cols] : t[rows, cols];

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

            DataTable dt = BuildTable(t, basis, free, "F-строка");
            ShowResultGrid(dt);

            _resultTable = dt;
            _resultLog = logText;
            _resultMethod = IsMin ? "Выбран метод: симплекс-метод (поиск минимума)" : "Выбран метод: симплекс-метод (поиск максимума)";
            _resultF = $"Целевая функция F(x) = {Fmt(f)} ({(IsMin ? "минимум" : "максимум")})";
            _resultPlan = $"Оптимальный план X* = ({plan}); дополнительные переменные (остатки и излишки) = ({rest})";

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
                    if (dt.Columns[c].ColumnName == "Знак")
                        cell.SetValue(text);   // знак "=" записываем как текст, а не как формулу
                    else if (c > 0 && TryParseNumber(text, out double number) && text.Trim().Length > 0)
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
                string[,] values;   // [i, j]: j < vars - коэффициенты, j = vars - запас bi
                string[] signs;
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

                    // строка 1 - заголовки, строка 2 - F, далее ограничения;
                    // столбец 1 - подписи, затем x1..xn, знак и запас bi
                    cons = lastRowUsed.RowNumber() - 2;
                    vars = lastColUsed.ColumnNumber() - 3;
                    if (cons < 1 || vars < 1 || cons > MaxSize || vars > MaxSize)
                        throw new FormatException(
                            $"Неверный размер таблицы в файле. Допустимо от 1 до {MaxSize} ограничений и переменных.");

                    values = new string[cons + 1, vars + 1];
                    signs = new string[cons + 1];
                    for (int i = 0; i <= cons; i++)
                    {
                        for (int j = 0; j <= vars; j++)
                        {
                            if (i == 0 && j == vars) continue; // у F-строки нет запаса bi
                            var cell = ws.Cell(i + 2, j == vars ? vars + 3 : j + 2);
                            string text = cell.GetString().Trim();
                            if (!TryParseNumber(text, out double parsed))
                                throw new FormatException(
                                    $"Ячейка {cell.Address}: нужно число, а там «{text}».");
                            values[i, j] = Fmt(parsed);
                        }

                        if (i > 0)
                        {
                            var signCell = ws.Cell(i + 2, vars + 2);
                            signs[i] = NormalizeSign(signCell.GetString());
                            if (signs[i] == null)
                                throw new FormatException(
                                    $"Ячейка {signCell.Address}: знак должен быть <=, >= или =, а там «{signCell.GetString()}».");
                        }
                    }
                }

                CmbGoal.SelectedIndex = isMin ? 1 : 0;
                BuildInputGrid(cons, vars);
                TxtRows.Text = cons.ToString();
                TxtCols.Text = vars.ToString();
                for (int i = 0; i <= cons; i++)
                {
                    for (int j = 0; j < vars; j++)
                        _inputTable.Rows[i][j + 1] = values[i, j];
                    if (i > 0)
                    {
                        _inputTable.Rows[i][vars + 1] = signs[i];
                        _inputTable.Rows[i][vars + 2] = values[i, vars];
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
