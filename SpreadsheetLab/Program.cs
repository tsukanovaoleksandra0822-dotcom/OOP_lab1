using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace SpreadsheetLab
{
    static class CellNameUtils
    {
        public static int ColNameToIndex(string name)
        {
            int col = 0;
            foreach (char c in name) col = col * 26 + (char.ToUpper(c) - 'A' + 1);
            return col - 1;
        }

        public static string ColIndexToName(int index)
        {
            string name = "";
            index++;
            while (index > 0) { index--; name = (char)('A' + index % 26) + name; index /= 26; }
            return name;
        }

        public static (int row, int col) CellNameToCoords(string name)
        {
            int i = 0;
            while (i < name.Length && char.IsLetter(name[i])) i++;
            int col = ColNameToIndex(name.Substring(0, i));
            int row = int.Parse(name.Substring(i)) - 1;
            return (row, col);
        }

        public static string CoordsToCellName(int row, int col) => ColIndexToName(col) + (row + 1);

        public static bool IsCellRef(string s)
        {
            if (string.IsNullOrEmpty(s)) return false;
            int i = 0;
            while (i < s.Length && char.IsLetter(s[i])) i++;
            if (i == 0) return false;
            while (i < s.Length && char.IsDigit(s[i])) i++;
            return i == s.Length;
        }
    }

    class Cell
    {
        private string expression = "";
        private double value = 0;
        private bool hasValue = false;
        private bool hasError = false;
        private string error = "";

        public string GetExpression() => expression;
        public double GetValue() => value;
        public bool HasValueResult() => hasValue;
        public bool HasErrorResult() => hasError;
        public string GetError() => error;

        public void SetExpression(string expr) { expression = expr; hasValue = false; hasError = false; error = ""; }
        public void SetValue(double val) { value = val; hasValue = true; hasError = false; }
        public void SetError(string err) { error = err; hasError = true; hasValue = false; }
        public void Clear() { expression = ""; value = 0; hasValue = false; hasError = false; error = ""; }
    }

    class Spreadsheet
    {
        private int rows, cols;
        private Cell[,] cells;
        private ExpressionParser parser;
        private HashSet<string> calculatingCells = new HashSet<string>();

        public Spreadsheet(int r = 10, int c = 10)
        {
            rows = r; cols = c;
            cells = new Cell[rows, cols];
            for (int i = 0; i < rows; i++)
                for (int j = 0; j < cols; j++) cells[i, j] = new Cell();
            parser = new ExpressionParser(this, calculatingCells);
        }

        public int GetRows() => rows;
        public int GetCols() => cols;
        public Cell GetCell(int r, int c) => cells[r, c];

        public double CalculateCell(int row, int col)
        {
            string name = CellNameUtils.CoordsToCellName(row, col);
            string expr = cells[row, col].GetExpression();
            if (string.IsNullOrEmpty(expr)) { cells[row, col].Clear(); return 0; }
            if (cells[row, col].HasValueResult() && !calculatingCells.Contains(name))
                return cells[row, col].GetValue();
            if (calculatingCells.Contains(name))
                throw new Exception("Циклічне посилання на " + name);
            calculatingCells.Add(name);
            try
            {
                double val = parser.Evaluate(expr);
                cells[row, col].SetValue(val);
                return val;
            }
            catch (Exception e)
            {
                cells[row, col].SetError(e.Message);
                throw;
            }
            finally { calculatingCells.Remove(name); }
        }

        public void SetCell(int row, int col, string expr) { cells[row, col].SetExpression(expr); Recalculate(); }

        public void Recalculate()
        {
            for (int i = 0; i < rows; i++)
            {
                for (int j = 0; j < cols; j++)
                {
                    string e = cells[i, j].GetExpression();
                    if (!string.IsNullOrEmpty(e))
                        cells[i, j].SetExpression(e);
                }
            }

            for (int iter = 0; iter < 100; iter++)
            {
                bool changed = false;
                for (int i = 0; i < rows; i++)
                {
                    for (int j = 0; j < cols; j++)
                    {
                        if (string.IsNullOrEmpty(cells[i, j].GetExpression())) continue;
                        if (cells[i, j].HasValueResult()) continue;
                        try { CalculateCell(i, j); changed = true; } catch { }
                    }
                }
                if (!changed) break;
            }
        }

        public void AddRow(int pos)
        {
            if (pos < 0 || pos > rows) return;
            Cell[,] newCells = new Cell[rows + 1, cols];
            int newRow = 0;
            for (int i = 0; i < rows + 1; i++)
            {
                for (int j = 0; j < cols; j++)
                    newCells[i, j] = (i == pos) ? new Cell() : cells[newRow, j];
                if (i != pos) newRow++;
            }
            cells = newCells; rows++; Recalculate();
        }

        public void AddColumn(int pos)
        {
            if (pos < 0 || pos > cols) return;
            Cell[,] newCells = new Cell[rows, cols + 1];
            for (int i = 0; i < rows; i++)
            {
                int srcCol = 0;
                for (int j = 0; j < cols + 1; j++)
                {
                    newCells[i, j] = (j == pos) ? new Cell() : cells[i, srcCol];
                    if (j != pos) srcCol++;
                }
            }
            cells = newCells; cols++; Recalculate();
        }

        public void DeleteRow(int pos)
        {
            if (pos < 0 || pos >= rows || rows <= 1) return;
            Cell[,] newCells = new Cell[rows - 1, cols];
            int newRow = 0;
            for (int i = 0; i < rows; i++)
            {
                if (i == pos) continue;
                for (int j = 0; j < cols; j++) newCells[newRow, j] = cells[i, j];
                newRow++;
            }
            cells = newCells; rows--; Recalculate();
        }

        public void DeleteColumn(int pos)
        {
            if (pos < 0 || pos >= cols || cols <= 1) return;
            Cell[,] newCells = new Cell[rows, cols - 1];
            for (int i = 0; i < rows; i++)
            {
                int newCol = 0;
                for (int j = 0; j < cols; j++)
                {
                    if (j == pos) continue;
                    newCells[i, newCol] = cells[i, j]; newCol++;
                }
            }
            cells = newCells; cols--; Recalculate();
        }

        public void Save(string filename)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine($"{rows} {cols}");
            for (int i = 0; i < rows; i++)
                for (int j = 0; j < cols; j++)
                {
                    string e = cells[i, j].GetExpression();
                    if (!string.IsNullOrEmpty(e)) sb.AppendLine($"{CellNameUtils.CoordsToCellName(i, j)} {e}");
                }
            File.WriteAllText(filename, sb.ToString());
        }

        public void Load(string filename)
        {
            string[] lines = File.ReadAllLines(filename);
            if (lines.Length == 0) throw new Exception("Порожній файл");
            string[] parts = lines[0].Split(' ');
            rows = int.Parse(parts[0]); cols = int.Parse(parts[1]);
            cells = new Cell[rows, cols];
            for (int i = 0; i < rows; i++)
                for (int j = 0; j < cols; j++) cells[i, j] = new Cell();
            for (int k = 1; k < lines.Length; k++)
            {
                if (string.IsNullOrWhiteSpace(lines[k])) continue;
                string[] p = lines[k].Split(' ', 2);
                if (p.Length < 2) continue;
                var (row, col) = CellNameUtils.CellNameToCoords(p[0]);
                if (row >= 0 && row < rows && col >= 0 && col < cols) cells[row, col].SetExpression(p[1]);
            }
            Recalculate();
        }
    }

    class ExpressionParser
    {
        private string expr = "";
        private int pos = 0;
        private Spreadsheet sheet;
        private HashSet<string> calculatingCells;

        public ExpressionParser(Spreadsheet s = null, HashSet<string> calc = null) { sheet = s; calculatingCells = calc; }
        public void SetSheet(Spreadsheet s) => sheet = s;
        public void SetCalculatingCells(HashSet<string> c) => calculatingCells = c;

        private void SkipSpaces() { while (pos < expr.Length && char.IsWhiteSpace(expr[pos])) pos++; }
        private bool IsAtEnd() { SkipSpaces(); return pos >= expr.Length; }
        private char Peek() { SkipSpaces(); return pos < expr.Length ? expr[pos] : '\0'; }
        private char Get() { SkipSpaces(); if (pos < expr.Length) return expr[pos++]; throw new Exception("Несподіваний кінець виразу"); }

        private bool Match(string s){
            SkipSpaces();
            if (pos + s.Length <= expr.Length && expr.Substring(pos, s.Length).Equals(s, StringComparison.OrdinalIgnoreCase))
            {
                if (char.IsLetter(s[0]) && pos + s.Length < expr.Length && char.IsLetterOrDigit(expr[pos + s.Length]))
                    return false;
                pos += s.Length;
                return true;
            }
            return false;
        }

        private double ParseExpression()
        {
            double result = ParseTerm();
            while (Peek() == '+' || Peek() == '-') { char op = Get(); double right = ParseTerm(); result = (op == '+') ? result + right : result - right; }
            return result;
        }

        private double ParseTerm()
        {
            double result = ParsePower();
            while (true)
            {
                if (Match("*")) result *= ParsePower();
                else if (Match("/")) { double r = ParsePower(); if (r == 0) throw new Exception("Ділення на нуль"); result /= r; }
                else if (Match("mod")) { double r = ParsePower(); if (r == 0) throw new Exception("Ділення на нуль в mod"); result = (int)result % (int)r; }
                else if (Match("div")) { double r = ParsePower(); if (r == 0) throw new Exception("Ділення на нуль в div"); result = (int)result / (int)r; }
                else break;
            }
            return result;
        }

        private double ParsePower()
        {
            double result = ParseUnary();
            if (Peek() == '^') { Get(); double right = ParsePower(); result = Math.Pow(result, right); }
            return result;
        }

        private double ParseUnary()
        {
            if (Peek() == '+') { Get(); return ParseUnary(); }
            if (Peek() == '-') { Get(); return -ParseUnary(); }
            return ParsePrimary();
        }

        private double ParsePrimary()
        {
            char c = Peek();
            if (c == '(') { Get(); double result = ParseExpression(); if (Peek() != ')') throw new Exception("Очікувалась ')'"); Get(); return result; }
            if (char.IsDigit(c) || (c == '.' && pos + 1 < expr.Length && char.IsDigit(expr[pos + 1]))) return ParseNumber();
            if (char.IsLetter(c))
            {
                string id = ParseIdentifier();
                string lowerId = id.ToLower();
                if (lowerId == "mmax" || lowerId == "mmin")
                {
                    if (Peek() != '(') throw new Exception("Очікувалась '(' після " + id);
                    Get();
                    List<double> args = new List<double>();
                    args.Add(ParseExpression());
                    while (Peek() == ',') { Get(); args.Add(ParseExpression()); }
                    if (Peek() != ')') throw new Exception("Очікувалась ')'");
                    Get();
                    return (lowerId == "mmax") ? args.Max() : args.Min();
                }
                if (sheet != null && CellNameUtils.IsCellRef(id))
                {
                    var (row, col) = CellNameUtils.CellNameToCoords(id);
                    if (row < 0 || row >= sheet.GetRows() || col < 0 || col >= sheet.GetCols())
                        throw new Exception("Клітинка " + id + " поза межами таблиці");
                    string cellName = CellNameUtils.CoordsToCellName(row, col);
                    if (calculatingCells != null && calculatingCells.Contains(cellName))
                        throw new Exception("Циклічне посилання на " + cellName);
                    return sheet.CalculateCell(row, col);
                }
                throw new Exception("Невідомий ідентифікатор: " + id);
            }
            throw new Exception("Несподіваний символ: '" + c + "'");
        }

        private double ParseNumber()
        {
            int start = pos;
            while (pos < expr.Length && (char.IsDigit(expr[pos]) || expr[pos] == '.')) pos++;
            if (pos == start) throw new Exception("Очікувалось число");
            try { return double.Parse(expr.Substring(start, pos - start), CultureInfo.InvariantCulture); }
            catch { throw new Exception("Некоректне число"); }
        }

        private string ParseIdentifier()
        {
            int start = pos;
            while (pos < expr.Length && char.IsLetterOrDigit(expr[pos])) pos++;
            if (pos == start) throw new Exception("Очікувався ідентифікатор");
            return expr.Substring(start, pos - start);
        }

        public double Evaluate(string expression)
        {
            expr = expression; pos = 0;
            double result = ParseExpression();
            SkipSpaces();
            if (!IsAtEnd()) throw new Exception("Зайві символи після виразу");
            return result;
        }

        public bool Validate(string expression, out string errorMsg)
        {
            errorMsg = "";
            try
            {
                expr = expression; pos = 0;
                ParseExpression();
                SkipSpaces();
                if (!IsAtEnd()) { errorMsg = "Зайві символи в позиції " + (pos + 1); return false; }
                return true;
            }
            catch (Exception e) { errorMsg = "Позиція " + (pos + 1) + ": " + e.Message; return false; }
        }
    }

    class UI
    {
        private Spreadsheet sheet;
        private bool showExpressionMode;

        public UI() { sheet = new Spreadsheet(10, 10); showExpressionMode = true; }

        public void Run()
        {
            Console.OutputEncoding = Encoding.UTF8;
            Console.WriteLine("===== ЕЛЕКТРОННА ТАБЛИЦЯ (Варіант 16) =====");
            Console.WriteLine("Операції: + - * / mod div ^ унарні+/- mmax mmin\n");
            int choice;
            do
            {
                ShowMenu();
                Console.Write("Ваш вибір: ");
                string input = Console.ReadLine();
                if (!int.TryParse(input, out choice)) { Console.WriteLine("Невірний вибір.\n"); continue; }
                switch (choice)
                {
                    case 1: ShowTable(); break; case 2: EditCell(); break; case 3: AddRow(); break;
                    case 4: AddColumn(); break; case 5: DeleteRow(); break; case 6: DeleteColumn(); break;
                    case 7: SaveFile(); break; case 8: LoadFile(); break; case 9: ToggleMode(); break;
                    case 10: Help(); break; case 11: About(); break;
                    case 0: Console.WriteLine("До побачення!"); break;
                    default: Console.WriteLine("Невірний вибір.\n"); break;
                }
                Console.WriteLine();
            } while (choice != 0);
        }

        private void ShowMenu()
        {
            Console.WriteLine("========== ГОЛОВНЕ МЕНЮ ==========");
            Console.WriteLine("1. Показати таблицю"); Console.WriteLine("2. Редагувати клітинку");
            Console.WriteLine("3. Додати рядок"); Console.WriteLine("4. Додати стовпець");
            Console.WriteLine("5. Видалити рядок"); Console.WriteLine("6. Видалити стовпець");
            Console.WriteLine("7. Зберегти у файл"); Console.WriteLine("8. Завантажити з файлу");
            Console.WriteLine($"9. Перемкнути режим (зараз: {(showExpressionMode ? "ВИРАЗ" : "ЗНАЧЕННЯ")})");
            Console.WriteLine("10. Допомога"); Console.WriteLine("11. Про програму");
            Console.WriteLine("0. Вихід"); Console.WriteLine("==================================");
        }

        private void ShowTable()
        {
            int w = 14;
            Console.Write("     ");
            for (int j = 0; j < sheet.GetCols(); j++) Console.Write(CellNameUtils.ColIndexToName(j).PadLeft(w));
            Console.WriteLine();
            Console.Write("     ");
            for (int j = 0; j < sheet.GetCols(); j++) Console.Write(new string('-', w));
            Console.WriteLine();
            for (int i = 0; i < sheet.GetRows(); i++)
            {
                Console.Write((i + 1).ToString().PadLeft(4) + " |");
                for (int j = 0; j < sheet.GetCols(); j++)
                {
                    Cell c = sheet.GetCell(i, j);
                    string d;
                    if (string.IsNullOrEmpty(c.GetExpression())) d = "";
                    else if (showExpressionMode) d = c.GetExpression();
                    else if (c.HasErrorResult()) d = "[Помилка]";
                    else if (c.HasValueResult()) d = c.GetValue().ToString("F4");
                    else d = "?";
                    if (d.Length > w - 2) d = d.Substring(0, w - 3) + "..";
                    Console.Write(d.PadLeft(w));
                }
                Console.WriteLine();
            }
        }

        private void EditCell()
        {
            Console.Write("Ім'я клітинки (напр. A1): "); string name = Console.ReadLine();
            if (!CellNameUtils.IsCellRef(name)) { Console.WriteLine("Некоректне ім'я."); return; }
            var (row, col) = CellNameUtils.CellNameToCoords(name);
            if (row < 0 || row >= sheet.GetRows() || col < 0 || col >= sheet.GetCols())
            { Console.WriteLine("Клітинка поза межами таблиці."); return; }
            Console.WriteLine("Поточний вираз: " + sheet.GetCell(row, col).GetExpression());
            Console.Write("Новий вираз (порожній = очистити): "); string expr = Console.ReadLine();
            if (string.IsNullOrEmpty(expr)) { sheet.GetCell(row, col).Clear(); sheet.Recalculate(); Console.WriteLine("Клітинку очищено."); return; }
            ExpressionParser tmp = new ExpressionParser();
            if (!tmp.Validate(expr, out string err)) { Console.WriteLine("Синтаксична помилка: " + err); return; }
            sheet.SetCell(row, col, expr);
            Console.Write("Клітинку оновлено. ");
            Cell c = sheet.GetCell(row, col);
            if (c.HasErrorResult()) Console.WriteLine("Помилка: " + c.GetError());
            else if (c.HasValueResult()) Console.WriteLine("Значення: " + c.GetValue());
        }

        private void AddRow()
        {
            Console.Write($"Номер рядка для вставки (1-{sheet.GetRows() + 1}): ");
            int p = int.Parse(Console.ReadLine()) - 1;
            if (p < 0 || p > sheet.GetRows()) { Console.WriteLine("Невірний номер."); return; }
            sheet.AddRow(p); Console.WriteLine("Рядок додано.");
        }

        private void AddColumn()
        {
            Console.Write($"Номер стовпця для вставки (1-{sheet.GetCols() + 1}): ");
            int p = int.Parse(Console.ReadLine()) - 1;
            if (p < 0 || p > sheet.GetCols()) { Console.WriteLine("Невірний номер."); return; }
            sheet.AddColumn(p); Console.WriteLine("Стовпець додано.");
        }

        private void DeleteRow()
        {
            Console.Write($"Номер рядка для видалення (1-{sheet.GetRows()}): ");
            int p = int.Parse(Console.ReadLine()) - 1;
            if (p < 0 || p >= sheet.GetRows()) { Console.WriteLine("Невірний номер."); return; }
            sheet.DeleteRow(p); Console.WriteLine("Рядок видалено.");
        }

        private void DeleteColumn()
        {
            Console.Write($"Номер стовпця для видалення (1-{sheet.GetCols()}): ");
            int p = int.Parse(Console.ReadLine()) - 1;
            if (p < 0 || p >= sheet.GetCols()) { Console.WriteLine("Невірний номер."); return; }
            sheet.DeleteColumn(p); Console.WriteLine("Стовпець видалено.");
        }

        private void SaveFile()
        {
            Console.Write("Ім'я файлу: "); string f = Console.ReadLine();
            try { sheet.Save(f); Console.WriteLine("Збережено: " + f); }
            catch (Exception e) { Console.WriteLine("Помилка: " + e.Message); }
        }

        private void LoadFile()
        {
            Console.Write("Ім'я файлу: "); string f = Console.ReadLine();
            try { sheet.Load(f); Console.WriteLine("Завантажено: " + f); }
            catch (Exception e) { Console.WriteLine("Помилка: " + e.Message); }
        }

        private void ToggleMode() { showExpressionMode = !showExpressionMode; Console.WriteLine("Режим: " + (showExpressionMode ? "ВИРАЗ" : "ЗНАЧЕННЯ")); }

        private void Help()
        {
            Console.WriteLine("========== ДОПОМОГА ==========");
            Console.WriteLine("Операції: + - * / mod div ^"); Console.WriteLine("Унарні: +x, -x");
            Console.WriteLine("Функції: mmax(x1,x2,...), mmin(x1,x2,...)");
            Console.WriteLine("Посилання: A1, B3, AA10"); Console.WriteLine("Дужки: (вираз)\n");
            Console.WriteLine("Приклади:"); Console.WriteLine("  5+3*2       -> 11");
            Console.WriteLine("  A1+B1       -> сума A1 і B1"); Console.WriteLine("  mmax(1,5,3) -> 5");
            Console.WriteLine("  2^3^2       -> 512"); Console.WriteLine("  7 mod 3     -> 1");
            Console.WriteLine("  7 div 3     -> 2"); Console.WriteLine("  -5+3        -> -2");
            Console.WriteLine("==============================");
        }

        private void About()
        {
            Console.WriteLine("========== ПРО ПРОГРАМУ ==========");
            Console.WriteLine("Електронна таблиця (аналог Excel)");
            Console.WriteLine("Лабораторна робота №1 з ООП");
            Console.WriteLine("Варіант 16"); Console.WriteLine("Мова: C#");
            Console.WriteLine("==================================");
        }
    }

    class Program { static void Main(string[] args) { UI ui = new UI(); ui.Run(); } }
}