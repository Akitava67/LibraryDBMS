using System;
using System.Data;
using System.Drawing;
using System.Windows.Forms;
using ClosedXML.Excel; // Подключаем библиотеку для Excel

namespace WinFormsApp10 // Убедитесь, что здесь ваше название проекта!
{
    public partial class Form1 : Form
    {
        DataTable booksTable;
        DataTable readersTable;
        DataTable loansTable;
        TabControl tabControl;

        // Элементы для фильтрации
        TextBox txtFilter;

        public Form1()
        {
            this.Text = "СУБД Библиотеки";
            this.Size = new Size(950, 650);
            this.StartPosition = FormStartPosition.CenterScreen;

            InitializeDatabase();
            CreateUI();
        }

        private void InitializeDatabase()
        {
            // 1. ТАБЛИЦА "КНИГИ"
            booksTable = new DataTable("Books");
            booksTable.Columns.Add("ID", typeof(int));
            booksTable.Columns.Add("Название", typeof(string));
            booksTable.Columns.Add("Автор", typeof(string));
            booksTable.Columns.Add("ISBN", typeof(string));
            booksTable.Columns.Add("Год", typeof(int));

            booksTable.Rows.Add(1, "Война и мир", "Л.Н. Толстой", "978-5-04-116986-0", 1869);
            booksTable.Rows.Add(2, "Преступление и наказание", "Ф.М. Достоевский", "978-5-04-116987-7", 1866);
            booksTable.Rows.Add(3, "Мастер и Маргарита", "М.А. Булгаков", "978-5-04-116988-4", 1967);
            booksTable.Rows.Add(4, "Евгений Онегин", "А.С. Пушкин", "978-5-04-116989-1", 1833);
            booksTable.Rows.Add(5, "Мертвые души", "Н.В. Гоголь", "978-5-04-116990-7", 1842);
            booksTable.Rows.Add(6, "Отцы и дети", "И.С. Тургенев", "978-5-04-116991-4", 1862);
            booksTable.Rows.Add(7, "Герой нашего времени", "М.Ю. Лермонтов", "978-5-04-116992-1", 1840);
            booksTable.Rows.Add(8, "Тихий Дон", "М.А. Шолохов", "978-5-04-116993-8", 1940);
            booksTable.Rows.Add(9, "Палата № 6", "А.П. Чехов", "978-5-04-116994-5", 1892);
            booksTable.Rows.Add(10, "Двенадцать стульев", "И. Ильф, Е. Петров", "978-5-04-116995-2", 1928);

            // 2. ТАБЛИЦА "ЧИТАТЕЛИ"
            readersTable = new DataTable("Readers");
            readersTable.Columns.Add("ID", typeof(int));
            readersTable.Columns.Add("ФИО", typeof(string));
            readersTable.Columns.Add("Телефон", typeof(string));
            readersTable.Columns.Add("Номер билета", typeof(string));

            readersTable.Rows.Add(1, "Иванов Иван Иванович", "+7-900-111-22-33", "Б-001");
            readersTable.Rows.Add(2, "Петров Петр Петрович", "+7-900-222-33-44", "Б-002");
            readersTable.Rows.Add(3, "Сидорова Анна Сергеевна", "+7-900-333-44-55", "Б-003");
            readersTable.Rows.Add(4, "Кузнецов Алексей Владимирович", "+7-900-444-55-66", "Б-004");
            readersTable.Rows.Add(5, "Смирнова Ольга Игоревна", "+7-900-555-66-77", "Б-005");
            readersTable.Rows.Add(6, "Попов Дмитрий Андреевич", "+7-900-666-77-88", "Б-006");
            readersTable.Rows.Add(7, "Васильева Елена Николаевна", "+7-900-777-88-99", "Б-007");
            readersTable.Rows.Add(8, "Соколов Михаил Юрьевич", "+7-900-888-99-00", "Б-008");
            readersTable.Rows.Add(9, "Михайлова Татьяна Львовна", "+7-900-999-00-11", "Б-009");
            readersTable.Rows.Add(10, "Новиков Артем Олегович", "+7-900-000-11-22", "Б-010");

            // 3. ТАБЛИЦА "ВЫДАЧИ"
            loansTable = new DataTable("Loans");
            loansTable.Columns.Add("ID", typeof(int));
            loansTable.Columns.Add("ID_Книги", typeof(int));
            loansTable.Columns.Add("ID_Читателя", typeof(int));
            loansTable.Columns.Add("Дата_выдачи", typeof(DateTime));
            loansTable.Columns.Add("Дата_возврата", typeof(DateTime));

            loansTable.Rows.Add(1, 1, 1, DateTime.Now.AddDays(-10), DateTime.Now.AddDays(20));
            loansTable.Rows.Add(2, 3, 2, DateTime.Now.AddDays(-5), DateTime.Now.AddDays(25));
            loansTable.Rows.Add(3, 2, 3, DateTime.Now.AddDays(-15), DateTime.Now.AddDays(15));
            loansTable.Rows.Add(4, 5, 4, DateTime.Now.AddDays(-2), DateTime.Now.AddDays(28));
            loansTable.Rows.Add(5, 4, 5, DateTime.Now.AddDays(-20), DateTime.Now.AddDays(10));
        }

        private void CreateUI()
        {
            FlowLayoutPanel actionPanel = new FlowLayoutPanel();
            actionPanel.Dock = DockStyle.Top;
            actionPanel.Height = 50;
            actionPanel.Padding = new Padding(10, 10, 10, 0);
            actionPanel.BackColor = Color.LightGray;

            Button btnAdd = new Button { Text = "Добавить", Width = 100, Height = 30 };
            Button btnEdit = new Button { Text = "Изменить", Width = 100, Height = 30, BackColor = Color.LightYellow };
            Button btnDelete = new Button { Text = "Удалить", Width = 100, Height = 30 };
            Button btnSave = new Button { Text = "Сохранить", Width = 100, Height = 30, BackColor = Color.LightGreen };
            Button btnExport = new Button { Text = "В Excel", Width = 100, Height = 30, BackColor = Color.LightBlue };

            btnAdd.Click += BtnAdd_Click;
            btnEdit.Click += BtnEdit_Click;
            btnDelete.Click += BtnDelete_Click;
            btnSave.Click += BtnSave_Click;
            btnExport.Click += BtnExport_Click;

            actionPanel.Controls.Add(btnAdd);
            actionPanel.Controls.Add(btnEdit);
            actionPanel.Controls.Add(btnDelete);
            actionPanel.Controls.Add(btnSave);
            actionPanel.Controls.Add(btnExport);

            FlowLayoutPanel searchPanel = new FlowLayoutPanel();
            searchPanel.Dock = DockStyle.Top;
            searchPanel.Height = 45;
            searchPanel.Padding = new Padding(10, 5, 10, 0);
            searchPanel.BackColor = Color.WhiteSmoke;

            Label lblFilter = new Label { Text = "Поиск:", Width = 50, Height = 30, TextAlign = ContentAlignment.MiddleLeft };
            txtFilter = new TextBox { Width = 200, Height = 30 };
            Button btnSearch = new Button { Text = "Найти", Width = 80, Height = 30 };
            Button btnReset = new Button { Text = "Сброс", Width = 80, Height = 30 };

            btnSearch.Click += BtnSearch_Click;
            btnReset.Click += BtnReset_Click;

            searchPanel.Controls.Add(lblFilter);
            searchPanel.Controls.Add(txtFilter);
            searchPanel.Controls.Add(btnSearch);
            searchPanel.Controls.Add(btnReset);

            tabControl = new TabControl();
            tabControl.Dock = DockStyle.Fill;
            tabControl.SelectedIndexChanged += (s, e) => BtnReset_Click(null, null);

            tabControl.TabPages.Add(CreateTab("Таблица: Книги", booksTable));
            tabControl.TabPages.Add(CreateTab("Таблица: Читатели", readersTable));
            tabControl.TabPages.Add(CreateTab("Таблица: Выдачи", loansTable));

            // Сначала добавляем таблицу (она займет всё оставшееся место)
            this.Controls.Add(tabControl);
            // Затем панели сверху. Последняя добавленная панель будет самой верхней.
            this.Controls.Add(searchPanel);
            this.Controls.Add(actionPanel);
        }

        private TabPage CreateTab(string title, DataTable table)
        {
            TabPage tab = new TabPage(title);
            DataGridView grid = new DataGridView();
            grid.Name = "mainGrid"; // Даем имя для поиска
            grid.Dock = DockStyle.Fill;
            grid.DataSource = table;

            grid.ReadOnly = true;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.AllowUserToAddRows = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.MultiSelect = false;

            tab.Controls.Add(grid);
            return tab;
        }

        private void BtnSearch_Click(object sender, EventArgs e)
        {
            string searchText = txtFilter.Text.Trim().Replace("'", "''"); // Экранируем кавычки
            if (string.IsNullOrEmpty(searchText)) return;

            DataTable table = GetCurrentTable();
            DataGridView grid = GetCurrentGrid();

            // Настраиваем фильтр в зависимости от таблицы
            if (table.TableName == "Books")
            {
                table.DefaultView.RowFilter = $"Название LIKE '%{searchText}%' OR Автор LIKE '%{searchText}%'";
            }
            else if (table.TableName == "Readers")
            {
                table.DefaultView.RowFilter = $"ФИО LIKE '%{searchText}%' OR [Номер билета] LIKE '%{searchText}%'";
            }
            else if (table.TableName == "Loans")
            {
                // Для чисел ищем точное совпадение (ID книги или читателя)
                table.DefaultView.RowFilter = $"ID_Книги = {searchText} OR ID_Читателя = {searchText}";
            }
        }

        private void BtnReset_Click(object sender, EventArgs e)
        {
            txtFilter.Text = "";
            if (GetCurrentTable() != null)
            {
                GetCurrentTable().DefaultView.RowFilter = ""; // Сбрасываем фильтр
            }
        }

        private void BtnExport_Click(object sender, EventArgs e)
        {
            DataTable table = GetCurrentTable();
            if (table == null) return;

            using (SaveFileDialog sfd = new SaveFileDialog())
            {
                sfd.Filter = "Excel файл (*.xlsx)|*.xlsx";
                sfd.FileName = $"{tabControl.SelectedTab.Text.Replace("Таблица: ", "")}_{DateTime.Now:yyyyMMdd}.xlsx";

                if (sfd.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        using (var workbook = new XLWorkbook())
                        {
                            // Создаем лист
                            var worksheet = workbook.Worksheets.Add(table.TableName);

                            // Заголовки
                            for (int i = 0; i < table.Columns.Count; i++)
                            {
                                worksheet.Cell(1, i + 1).Value = table.Columns[i].ColumnName;
                                worksheet.Cell(1, i + 1).Style.Font.Bold = true;
                                worksheet.Cell(1, i + 1).Style.Fill.BackgroundColor = XLColor.LightGray;
                            }

                            // Данные (экспортируем только то, что видно после фильтрации)
                            DataView view = table.DefaultView;
                            for (int r = 0; r < view.Count; r++)
                            {
                                for (int c = 0; c < table.Columns.Count; c++)
                                {
                                    worksheet.Cell(r + 2, c + 1).Value = view[r][c]?.ToString();
                                }
                            }

                            worksheet.Columns().AdjustToContents();
                            workbook.SaveAs(sfd.FileName);
                        }

                        MessageBox.Show("Файл Excel успешно сохранен!", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Ошибка при экспорте: " + ex.Message, "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                }
            }
        }

        private void BtnAdd_Click(object sender, EventArgs e)
        {
            DataTable currentTable = GetCurrentTable();
            DataGridView currentGrid = GetCurrentGrid();
            if (currentTable == null) return;

            int maxId = 0;
            foreach (DataRow row in currentTable.Rows)
            {
                int id = Convert.ToInt32(row["ID"]);
                if (id > maxId) maxId = id;
            }

            DataRow newRow = currentTable.NewRow();
            newRow["ID"] = maxId + 1;

            if (currentTable.TableName == "Books")
            {
                newRow["Название"] = "Новая книга";
                newRow["Автор"] = "Неизвестен";
                newRow["ISBN"] = "000-0-00-000000-0";
                newRow["Год"] = DateTime.Now.Year;
            }
            else if (currentTable.TableName == "Readers")
            {
                newRow["ФИО"] = "Новый читатель";
                newRow["Телефон"] = "+7-000-000-00-00";
                newRow["Номер билета"] = $"Б-{new Random().Next(100, 999)}";
            }
            else if (currentTable.TableName == "Loans")
            {
                newRow["ID_Книги"] = 1;
                newRow["ID_Читателя"] = 1;
                newRow["Дата_выдачи"] = DateTime.Now;
                newRow["Дата_возврата"] = DateTime.Now.AddDays(14);
            }

            currentTable.Rows.Add(newRow);
            currentGrid.ClearSelection();
            currentGrid.Rows[currentGrid.Rows.Count - 1].Selected = true;
        }

        private void BtnEdit_Click(object sender, EventArgs e)
        {
            DataTable currentTable = GetCurrentTable();
            DataGridView currentGrid = GetCurrentGrid();

            if (currentTable == null || currentGrid.CurrentRow == null) return;

            int rowIndex = currentGrid.CurrentRow.Index;
            DataRow rowToEdit = currentTable.DefaultView[rowIndex].Row; // Обращаемся через View, так как может быть фильтр

            Form editForm = new Form();
            editForm.Text = $"Редактирование ID: {rowToEdit["ID"]}";
            editForm.Size = new Size(400, 150 + currentTable.Columns.Count * 30);
            editForm.StartPosition = FormStartPosition.CenterParent;
            editForm.FormBorderStyle = FormBorderStyle.FixedDialog;
            editForm.MaximizeBox = false;
            editForm.MinimizeBox = false;

            int yPos = 20;
            var controls = new System.Collections.Generic.Dictionary<string, Control>();

            foreach (DataColumn col in currentTable.Columns)
            {
                if (col.ColumnName == "ID") continue;

                Label lbl = new Label() { Text = col.ColumnName + ":", Left = 20, Top = yPos, Width = 100 };
                Control input;

                if (col.DataType == typeof(DateTime))
                    input = new DateTimePicker() { Left = 130, Top = yPos - 3, Width = 200, Value = Convert.ToDateTime(rowToEdit[col]) };
                else
                    input = new TextBox() { Left = 130, Top = yPos, Width = 200, Text = rowToEdit[col].ToString() };

                controls.Add(col.ColumnName, input);
                editForm.Controls.Add(lbl);
                editForm.Controls.Add(input);
                yPos += 30;
            }

            Button btnOk = new Button() { Text = "Сохранить", Left = 130, Top = yPos, Width = 100, DialogResult = DialogResult.OK };
            Button btnCancel = new Button() { Text = "Отмена", Left = 240, Top = yPos, Width = 100, DialogResult = DialogResult.Cancel };
            editForm.Controls.Add(btnOk);
            editForm.Controls.Add(btnCancel);

            if (editForm.ShowDialog() == DialogResult.OK)
            {
                try
                {
                    foreach (DataColumn col in currentTable.Columns)
                    {
                        if (col.ColumnName == "ID") continue;
                        Control input = controls[col.ColumnName];

                        if (input is DateTimePicker dtp) rowToEdit[col] = dtp.Value;
                        else rowToEdit[col] = Convert.ChangeType(input.Text, col.DataType);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Ошибка ввода: " + ex.Message, "Ошибка");
                }
            }
        }

        private void BtnDelete_Click(object sender, EventArgs e)
        {
            DataTable currentTable = GetCurrentTable();
            DataGridView currentGrid = GetCurrentGrid();
            if (currentTable == null || currentGrid.CurrentRow == null) return;

            if (MessageBox.Show("Удалить запись?", "Подтверждение", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes)
            {
                // ВАЖНО: При удалении с фильтром нужно удалять через DataView
                int rowIndex = currentGrid.CurrentRow.Index;
                currentTable.DefaultView[rowIndex].Row.Delete();
            }
        }

        private void BtnSave_Click(object sender, EventArgs e)
        {
            booksTable.AcceptChanges();
            readersTable.AcceptChanges();
            loansTable.AcceptChanges();
            MessageBox.Show("Изменения сохранены!", "Успех");
        }

        private DataTable GetCurrentTable()
        {
            if (tabControl.SelectedTab.Text.Contains("Книги")) return booksTable;
            if (tabControl.SelectedTab.Text.Contains("Читатели")) return readersTable;
            if (tabControl.SelectedTab.Text.Contains("Выдачи")) return loansTable;
            return null;
        }

        private DataGridView GetCurrentGrid()
        {
            return (DataGridView)tabControl.SelectedTab.Controls["mainGrid"];
        }
    }
}