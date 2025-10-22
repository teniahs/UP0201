using iTextSharp.text;
using iTextSharp.text.pdf;
using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;
using PdfFont = iTextSharp.text.Font;
using WinFormsFont = System.Drawing.Font;

namespace MasterPolInformationSystem
{
    public partial class Form1 : Form
    {
        private Panel menuPanel;
        private Panel contentPanel;
        private DataGridView currentDataGridView;
        private PictureBox logoHeader;

        private int? SafeParseInt(string value)
        {
            if (string.IsNullOrWhiteSpace(value))
                return null;

            if (int.TryParse(value, out int result))
                return result;

            return null;
        }

        public Form1()
        {
            InitializeComponent();
            ApplyStyle();
            CreateMainLayout();
            LoadPartners();
        }

        private void ApplyStyle()
        {
            this.BackColor = Color.White;
            this.Font = new System.Drawing.Font("Segoe UI", 9);
            this.Size = new Size(1200, 700);
            this.StartPosition = FormStartPosition.CenterScreen;

            string role = CurrentUser.IsAdmin ? "Администратор" : "Сотрудник";
            this.Text = $"Информационная система 'Мастер Пол' - {CurrentUser.FullName} ({role})";
        }

        private void CreateMainLayout()
        {
            // Панель меню
            menuPanel = new Panel();
            menuPanel.BackColor = Color.FromArgb(244, 232, 211);
            menuPanel.Size = new Size(200, 700);
            menuPanel.Location = new Point(0, 0);
            this.Controls.Add(menuPanel);

            // Контентная панель
            contentPanel = new Panel();
            contentPanel.BackColor = Color.White;
            contentPanel.Size = new Size(1000, 700);
            contentPanel.Location = new Point(200, 0);
            this.Controls.Add(contentPanel);

            // ЛОГОТИП В ПРАВОМ ВЕРХНЕМ УГЛУ из Resources.resx
            logoHeader = new PictureBox();
            try
            {
                // Используем изображение из ресурсов
                if (Properties.Resources.logo != null)
                {
                    logoHeader.Image = Properties.Resources.logo;
                }
                else
                {
                    // Запасной вариант если логотип не найден
                    CreateTextLogoHeader(logoHeader);
                }
            }
            catch
            {
                CreateTextLogoHeader(logoHeader);
            }

            logoHeader.SizeMode = PictureBoxSizeMode.Zoom;

            // Логотип в правом верхнем углу
            logoHeader.Size = new Size(180, 72);
            int x = menuPanel.Width - logoHeader.Width - 10;
            logoHeader.Location = new Point(x, 10);
            menuPanel.Controls.Add(logoHeader);

            CreateMenuButtons();
        }

        private void CreateTextLogoHeader(PictureBox logo)
        {
            logo.Size = new Size(150, 60);
            logo.BackColor = Color.FromArgb(103, 186, 128);
            logo.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

                // Используем полное имя для Rectangle
                e.Graphics.FillRectangle(new SolidBrush(Color.FromArgb(103, 186, 128)),
                                       new System.Drawing.Rectangle(0, 0, logo.Width, logo.Height));

                StringFormat format = new StringFormat();
                format.Alignment = StringAlignment.Center;
                format.LineAlignment = StringAlignment.Center;

                // Используем полное имя для Font
                System.Drawing.Font mainFont = new System.Drawing.Font("Segoe UI", 12, System.Drawing.FontStyle.Bold);
                e.Graphics.DrawString("MASTER POL", mainFont, Brushes.White,
                                    new RectangleF(0, 0, logo.Width, logo.Height), format);
            };
        }

        private void CreateMenuButtons()
        {
            var menuItems = new List<string> { "Партнеры", "Продукция", "Материалы", "Поставщики" };

            if (CurrentUser.IsAdmin)
            {
                menuItems.Add("Сотрудники");
            }

            menuItems.AddRange(new[] { "Производственные заявки", "История продаж", "Отчеты", "Расчет скидок" });

            if (CurrentUser.IsAdmin)
            {
                menuItems.Add("Импорт/Экспорт");
            }

            // Начальная позиция кнопок (ниже логотипа)
            int startY = 90; // Логотип 60px + 10px отступ + 20px промежуток = 90px

            for (int i = 0; i < menuItems.Count; i++)
            {
                Button menuButton = new Button();
                menuButton.Text = menuItems[i];
                menuButton.Size = new Size(180, 40);
                menuButton.Location = new Point(10, startY + i * 50);
                menuButton.BackColor = Color.White;
                menuButton.FlatStyle = FlatStyle.Flat;
                menuButton.Tag = menuItems[i];
                menuButton.Click += MenuButton_Click;
                menuPanel.Controls.Add(menuButton);
            }

            Button btnLogout = new Button();
            btnLogout.Text = "Выход";
            btnLogout.Size = new Size(180, 40);
            btnLogout.Location = new Point(10, 600);
            btnLogout.BackColor = Color.LightCoral;
            btnLogout.ForeColor = Color.White;
            btnLogout.FlatStyle = FlatStyle.Flat;
            btnLogout.Click += (s, e) =>
            {
                this.Close();
                new LoginForm().Show();
            };
            menuPanel.Controls.Add(btnLogout);
        }

        private void MenuButton_Click(object sender, EventArgs e)
        {
            Button clickedButton = (Button)sender;
            string formName = clickedButton.Tag.ToString();

            ClearContentPanel();

            switch (formName)
            {
                case "Партнеры": LoadPartners(); break;
                case "Продукция": LoadProducts(); break;
                case "Материалы": LoadMaterials(); break;
                case "Поставщики": LoadSuppliers(); break;
                case "Сотрудники": LoadEmployees(); break;
                case "Производственные заявки": LoadProductionOrders(); break;
                case "История продаж": LoadSalesHistory(); break;
                case "Отчеты": ShowReports(); break;
                case "Расчет скидок": ShowDiscountCalculation(); break;
                //case "Управление данными": ShowDataManagement(); break;
                case "Импорт/Экспорт": ShowImportExport(); break;
            }
        }

        private void ClearContentPanel()
        {
            contentPanel.Controls.Clear();
            currentDataGridView = null;

            // Удаляем панель поиска если существует
            if (contentPanel.Controls.ContainsKey("pnlSearch"))
            {
                contentPanel.Controls.RemoveByKey("pnlSearch");
            }
        }

        // ========== УНИВЕРСАЛЬНЫЙ ПОИСК ==========
        private void AddSearchToCurrentGrid(string tableName, string[] searchColumns)
        {
            if (contentPanel.Controls.ContainsKey("pnlSearch"))
            {
                contentPanel.Controls.RemoveByKey("pnlSearch");
            }

            Panel searchPanel = new Panel();
            searchPanel.Name = "pnlSearch";
            searchPanel.Size = new Size(300, 40);
            searchPanel.Location = new Point(650, 75);
            searchPanel.BackColor = Color.Transparent;
            contentPanel.Controls.Add(searchPanel);

            TextBox txtSearch = new TextBox();
            txtSearch.Size = new Size(200, 25);
            txtSearch.Location = new Point(0, 5);
            txtSearch.Text = "Поиск...";
            txtSearch.ForeColor = Color.Gray;
            txtSearch.Enter += (s, e) =>
            {
                if (txtSearch.Text == "Поиск...")
                {
                    txtSearch.Text = "";
                    txtSearch.ForeColor = SystemColors.WindowText;
                }
            };
            txtSearch.Leave += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtSearch.Text))
                {
                    txtSearch.Text = "Поиск...";
                    txtSearch.ForeColor = Color.Gray;
                }
            };
            txtSearch.TextChanged += (s, e) =>
            {
                string searchText = txtSearch.Text == "Поиск..." ? "" : txtSearch.Text;
                SearchInTable(tableName, searchColumns, searchText);
            };

            Button btnClearSearch = new Button();
            btnClearSearch.Text = "X";
            btnClearSearch.Size = new Size(30, 25);
            btnClearSearch.Location = new Point(205, 5);
            btnClearSearch.BackColor = Color.LightGray;
            btnClearSearch.Click += (s, e) =>
            {
                txtSearch.Text = "Поиск...";
                txtSearch.ForeColor = Color.Gray;
                LoadTableData(tableName);
            };

            searchPanel.Controls.Add(txtSearch);
            searchPanel.Controls.Add(btnClearSearch);
        }

        private void SearchInTable(string tableName, string[] searchColumns, string searchText)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(searchText))
                {
                    LoadTableData(tableName);
                    return;
                }

                string whereClause = string.Join(" OR ", searchColumns.Select(col => $"{col} LIKE @search"));
                string query = $"SELECT * FROM {tableName} WHERE {whereClause}";

                var parameters = new SqlParameter[] { new SqlParameter("@search", $"%{searchText}%") };
                var result = DatabaseHelper.ExecuteQuery(query, parameters);
                currentDataGridView.DataSource = result;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка поиска: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadTableData(string tableName)
        {
            try
            {
                var query = $"SELECT * FROM {tableName}";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ========== ПАРТНЕРЫ ==========
        private void LoadPartners()
        {
            Label title = new Label();
            title.Text = "Партнеры";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(300, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Panel toolPanel = new Panel();
            toolPanel.Size = new Size(950, 50);
            toolPanel.Location = new Point(20, 70);
            toolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(toolPanel);

            // Кнопки только для администраторов
            if (CurrentUser.IsAdmin)
            {
                Button btnAdd = new Button();
                btnAdd.Text = "Добавить партнера";
                btnAdd.Size = new Size(150, 30);
                btnAdd.Location = new Point(10, 10);
                btnAdd.BackColor = Color.FromArgb(103, 186, 128);
                btnAdd.ForeColor = Color.White;
                btnAdd.Click += (s, e) => ShowPartnerForm();
                toolPanel.Controls.Add(btnAdd);

                Button btnDelete = new Button();
                btnDelete.Text = "Удалить выделенное";
                btnDelete.Size = new Size(150, 30);
                btnDelete.Location = new Point(170, 10);
                btnDelete.BackColor = Color.LightCoral;
                btnDelete.ForeColor = Color.White;
                btnDelete.Click += (s, e) => DeleteSelectedPartner();
                toolPanel.Controls.Add(btnDelete);

                Button btnUpdate = new Button();
                btnUpdate.Text = "Обновить";
                btnUpdate.Size = new Size(100, 30);
                btnUpdate.Location = new Point(330, 10);
                btnUpdate.BackColor = Color.FromArgb(65, 105, 225);
                btnUpdate.ForeColor = Color.White;
                btnUpdate.Click += (s, e) => ShowUpdateFormForSelectedRow();
                toolPanel.Controls.Add(btnUpdate);
            }

            currentDataGridView = new DataGridView();
            currentDataGridView.Size = new Size(950, 500);
            currentDataGridView.Location = new Point(20, 130);
            currentDataGridView.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            currentDataGridView.ReadOnly = !CurrentUser.IsAdmin; // Только чтение для сотрудников
            currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            currentDataGridView.ScrollBars = ScrollBars.Both;
            currentDataGridView.AllowUserToAddRows = false;
            contentPanel.Controls.Add(currentDataGridView);

            // Двойной клик только для администраторов
            if (CurrentUser.IsAdmin)
            {
                currentDataGridView.CellDoubleClick += (s, e) =>
                {
                    if (e.RowIndex >= 0)
                    {
                        int partnerId = Convert.ToInt32(currentDataGridView.Rows[e.RowIndex].Cells["partner_id"].Value);
                        ShowPartnerForm(partnerId);
                    }
                };
            }

            // Добавляем поиск
            AddSearchToCurrentGrid("partners", new[] { "company_name", "inn", "director_name", "legal_address" });

            LoadPartnersData();
        }

        private void LoadPartnersData()
        {
            try
            {
                var query = "SELECT * FROM partners";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();

                // Автоматическая настройка заголовков
                foreach (DataGridViewColumn column in currentDataGridView.Columns)
                {
                    column.HeaderText = GetRussianColumnName(column.Name);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            if (currentDataGridView != null)
            {
                currentDataGridView.DefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 8);
                currentDataGridView.ColumnHeadersDefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 9, System.Drawing.FontStyle.Bold);
            }
        }

        private string GetRussianColumnName(string englishName)
        {
            var translations = new Dictionary<string, string>
    {
        {"partner_id", "ID"}, {"company_name", "Название компании"}, {"inn", "ИНН"},
        {"legal_address", "Юридический адрес"}, {"contact_info", "Контакты"},
        {"director_name", "Директор"}, {"rating", "Рейтинг"},
        {"total_sales_volume", "Объем продаж"}, {"created_at", "Дата создания"},
        {"product_id", "ID"}, {"article", "Артикул"}, {"product_type", "Тип продукции"},
        {"name", "Название"}, {"description", "Описание"}, {"price", "Цена"},
        {"package_size", "Размер упаковки"}, {"weight_without_package", "Вес без упаковки"},
        {"weight_with_package", "Вес с упаковкой"}, {"standard_number", "Стандартный номер"},
        {"production_time", "Время производства"}, {"cost_price", "Себестоимость"},
        {"workshop_number", "Номер цеха"}, {"workers_count", "Количество рабочих"},
        {"material_id", "ID"}, {"material_type", "Тип материала"}, {"supplier_id", "ID поставщика"},
        {"package_quantity", "Количество в упаковке"}, {"unit", "Единица измерения"},
        {"stock_quantity", "Количество на складе"}, {"min_quantity", "Минимальное количество"},
        {"employee_id", "ID"}, {"full_name", "ФИО"}, {"birth_date", "Дата рождения"},
        {"passport_data", "Паспортные данные"}, {"bank_details", "Банковские реквизиты"},
        {"has_family", "Наличие семьи"}, {"health_status", "Состояние здоровья"},
        {"access_level", "Уровень доступа"}, {"login", "Логин"}, {"password_hash", "Хеш пароля"},
        {"order_id", "ID заявки"}, {"partner_name", "Партнер"}, {"product_name", "Продукция"},
        {"employee_name", "Сотрудник"}, {"order_date", "Дата заявки"},
        {"production_date", "Дата производства"}, {"quantity", "Количество"},
        {"status", "Статус"}, {"priority", "Приоритет"},
        {"sale_id", "ID продажи"}, {"sale_date", "Дата продажи"}, {"amount", "Сумма"},
        {"discount_percent", "Скидка %"}, {"supplier_name", "Поставщик"}
    };

            return translations.ContainsKey(englishName) ? translations[englishName] : englishName;
        }

        private void ShowPartnerForm(int partnerId = 0)
        {
            Form partnerForm = new Form();
            partnerForm.Text = partnerId == 0 ? "Добавление партнера" : "Редактирование партнера";
            partnerForm.Size = new Size(450, 570); // увеличили высоту для всех полей
            partnerForm.StartPosition = FormStartPosition.CenterParent;
            partnerForm.BackColor = Color.White;

            // Создаем все обязательные поля
            TextBox txtCompanyName = CreateLabeledTextBox(partnerForm, "Название компании*:", 20, 20, "");
            TextBox txtINN = CreateLabeledTextBox(partnerForm, "ИНН*:", 20, 80, "");
            TextBox txtAddress = CreateLabeledTextBox(partnerForm, "Юридический адрес*:", 20, 140, "");
            TextBox txtContact = CreateLabeledTextBox(partnerForm, "Контактная информация*:", 20, 200, "");
            TextBox txtDirector = CreateLabeledTextBox(partnerForm, "ФИО директора*:", 20, 260, "");
            NumericUpDown numRating = CreateLabeledNumeric(partnerForm, "Рейтинг*:", 20, 320, 0, 0, 100);

            // Добавляем поле для общего объема продаж (обязательное)
            NumericUpDown numTotalSales = CreateLabeledNumeric(partnerForm, "Начальный объем продаж*:", 20, 380, 0, 0, 10000000);

            // Добавляем подпись об обязательных полях
            Label lblRequired = new Label();
            lblRequired.Text = "* - обязательные поля";
            lblRequired.ForeColor = Color.Red;
            lblRequired.Size = new Size(200, 20);
            lblRequired.Location = new Point(20, 440);
            partnerForm.Controls.Add(lblRequired);

            // Загрузка данных для редактирования
            if (partnerId > 0)
            {
                try
                {
                    var query = "SELECT company_name, inn, legal_address, contact_info, director_name, rating, total_sales_volume FROM partners WHERE partner_id = @partnerId";
                    var parameters = new SqlParameter[] { new SqlParameter("@partnerId", partnerId) };
                    var result = DatabaseHelper.ExecuteQuery(query, parameters);

                    if (result.Rows.Count > 0)
                    {
                        var row = result.Rows[0];
                        txtCompanyName.Text = row["company_name"].ToString();
                        txtINN.Text = row["inn"].ToString();
                        txtAddress.Text = row["legal_address"].ToString();
                        txtContact.Text = row["contact_info"].ToString();
                        txtDirector.Text = row["director_name"].ToString();
                        numRating.Value = Convert.ToInt32(row["rating"]);
                        numTotalSales.Value = Convert.ToDecimal(row["total_sales_volume"]);
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            Button btnSave = new Button();
            btnSave.Text = "Сохранить";
            btnSave.Size = new Size(120, 35);
            btnSave.Location = new Point(120, 480);
            btnSave.BackColor = Color.FromArgb(103, 186, 128);
            btnSave.ForeColor = Color.White;
            btnSave.Click += (s, e) =>
            {
                // Проверяем, что все обязательные поля заполнены
                if (string.IsNullOrWhiteSpace(txtCompanyName.Text) ||
                    string.IsNullOrWhiteSpace(txtINN.Text) ||
                    string.IsNullOrWhiteSpace(txtAddress.Text) ||
                    string.IsNullOrWhiteSpace(txtContact.Text) ||
                    string.IsNullOrWhiteSpace(txtDirector.Text))
                {
                    MessageBox.Show("Заполните все обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (partnerId == 0)
                {
                    SavePartner(txtCompanyName.Text, txtINN.Text, txtAddress.Text,
                               txtContact.Text, txtDirector.Text, (int)numRating.Value, (decimal)numTotalSales.Value, partnerForm);
                }
                else
                {
                    UpdatePartner(partnerId, txtCompanyName.Text, txtINN.Text, txtAddress.Text,
                                 txtContact.Text, txtDirector.Text, (int)numRating.Value, (decimal)numTotalSales.Value, partnerForm);
                }
            };
            partnerForm.Controls.Add(btnSave);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 480);
            btnCancel.BackColor = Color.FromArgb(252, 40, 71);
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => partnerForm.Close();
            partnerForm.Controls.Add(btnCancel);

            partnerForm.ShowDialog();
        }

        private void SavePartner(string companyName, string inn, string address, string contact, string director, int rating, decimal totalSalesVolume, Form form)
        {
            try
            {
                // Сначала получим максимальный partner_id
                int newPartnerId = 1;
                var maxIdQuery = "SELECT ISNULL(MAX(partner_id), 0) + 1 FROM partners";
                var maxIdResult = DatabaseHelper.ExecuteScalar(maxIdQuery);
                newPartnerId = Convert.ToInt32(maxIdResult);

                var query = @"INSERT INTO partners (partner_id, company_name, inn, legal_address, contact_info, director_name, rating, total_sales_volume, created_at) 
                     VALUES (@partnerId, @companyName, @inn, @address, @contact, @director, @rating, @totalSalesVolume, @createdAt)";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@partnerId", newPartnerId),
            new SqlParameter("@companyName", companyName.Trim()),
            new SqlParameter("@inn", inn.Trim()),
            new SqlParameter("@address", address.Trim()),
            new SqlParameter("@contact", contact.Trim()),
            new SqlParameter("@director", director.Trim()),
            new SqlParameter("@rating", rating),
            new SqlParameter("@totalSalesVolume", totalSalesVolume),
            new SqlParameter("@createdAt", DateTime.Now)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                MessageBox.Show("Партнер успешно добавлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadPartnersData();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void UpdatePartner(int partnerId, string companyName, string inn, string address, string contact, string director, int rating, decimal totalSalesVolume, Form form)
        {
            try
            {
                var query = @"UPDATE partners SET company_name = @companyName, inn = @inn, legal_address = @address, 
                     contact_info = @contact, director_name = @director, rating = @rating, total_sales_volume = @totalSalesVolume
                     WHERE partner_id = @partnerId";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@companyName", companyName),
            new SqlParameter("@inn", inn),
            new SqlParameter("@address", address ?? ""),
            new SqlParameter("@contact", contact ?? ""),
            new SqlParameter("@director", director ?? ""),
            new SqlParameter("@rating", rating),
            new SqlParameter("@totalSalesVolume", totalSalesVolume),
            new SqlParameter("@partnerId", partnerId)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                MessageBox.Show("Партнер успешно обновлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadPartnersData();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка обновления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedPartner()
        {
            if (currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите партнера для удаления", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            int partnerId = Convert.ToInt32(selectedRow.Cells["partner_id"].Value);
            string companyName = selectedRow.Cells["company_name"].Value.ToString();

            var result = MessageBox.Show($"Вы уверены, что хотите удалить партнера '{companyName}'?", "Подтверждение удаления",
                                       MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    var query = "DELETE FROM partners WHERE partner_id = @partnerId";
                    var parameters = new SqlParameter[] { new SqlParameter("@partnerId", partnerId) };

                    DatabaseHelper.ExecuteNonQuery(query, parameters);
                    MessageBox.Show("Партнер успешно удален", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadPartnersData();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ========== ПРОДУКЦИЯ ==========
        private void LoadProducts()
        {
            Label title = new Label();
            title.Text = "Продукция";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(300, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Panel toolPanel = new Panel();
            toolPanel.Size = new Size(950, 50);
            toolPanel.Location = new Point(20, 70);
            toolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(toolPanel);

            if (CurrentUser.IsAdmin)
            {
                Button btnAdd = new Button();
                btnAdd.Text = "Добавить продукцию";
                btnAdd.Size = new Size(150, 30);
                btnAdd.Location = new Point(10, 10);
                btnAdd.BackColor = Color.FromArgb(103, 186, 128);
                btnAdd.ForeColor = Color.White;
                btnAdd.Click += (s, e) => ShowProductForm();
                toolPanel.Controls.Add(btnAdd);

                Button btnDelete = new Button();
                btnDelete.Text = "Удалить выделенное";
                btnDelete.Size = new Size(150, 30);
                btnDelete.Location = new Point(170, 10);
                btnDelete.BackColor = Color.LightCoral;
                btnDelete.ForeColor = Color.White;
                btnDelete.Click += (s, e) => DeleteSelectedProduct();
                toolPanel.Controls.Add(btnDelete);

                Button btnUpdate = new Button();
                btnUpdate.Text = "Обновить";
                btnUpdate.Size = new Size(100, 30);
                btnUpdate.Location = new Point(330, 10);
                btnUpdate.BackColor = Color.FromArgb(65, 105, 225);
                btnUpdate.ForeColor = Color.White;
                btnUpdate.Click += (s, e) => ShowUpdateFormForSelectedRow();
                toolPanel.Controls.Add(btnUpdate);
            }

            currentDataGridView = new DataGridView();
            currentDataGridView.Size = new Size(950, 500);
            currentDataGridView.Location = new Point(20, 130);
            currentDataGridView.ReadOnly = !CurrentUser.IsAdmin;
            currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            currentDataGridView.ScrollBars = ScrollBars.Both;
            currentDataGridView.AllowUserToAddRows = false;
            contentPanel.Controls.Add(currentDataGridView);

            if (CurrentUser.IsAdmin)
            {
                currentDataGridView.CellDoubleClick += (s, e) =>
                {
                    if (e.RowIndex >= 0)
                    {
                        int productId = Convert.ToInt32(currentDataGridView.Rows[e.RowIndex].Cells["product_id"].Value);
                        ShowProductForm(productId);
                    }
                };
            }

            // Добавляем поиск
            AddSearchToCurrentGrid("products", new[] { "article", "product_type", "name", "description" });

            LoadProductsData();
        }

        private void LoadProductsData()
        {
            try
            {
                // УБРАТЬ created_at ИЗ ЗАПРОСА
                var query = @"SELECT product_id, article, product_type, name, description, price, 
                             package_size, weight_without_package, weight_with_package, cost_price, workshop_number 
                      FROM products";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки продукции: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            if (currentDataGridView != null)
            {
                currentDataGridView.DefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 8);
                currentDataGridView.ColumnHeadersDefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 9, System.Drawing.FontStyle.Bold);
            }
        }

        private void ShowProductForm(int productId = 0)
        {
            Form productForm = new Form();
            productForm.Text = productId == 0 ? "Добавление продукции" : "Редактирование продукции";
            productForm.Size = new Size(500, 780);
            productForm.StartPosition = FormStartPosition.CenterParent;
            productForm.BackColor = Color.White;

            // ТОЛЬКО ТЕ ПОЛЯ, КОТОРЫЕ ЕСТЬ В БАЗЕ
            TextBox txtArticle = CreateLabeledTextBox(productForm, "Артикул*:", 20, 20, "");
            TextBox txtProductType = CreateLabeledTextBox(productForm, "Тип продукции*:", 20, 80, "");
            TextBox txtName = CreateLabeledTextBox(productForm, "Название*:", 20, 140, "");
            TextBox txtDescription = CreateLabeledTextBox(productForm, "Описание:", 20, 200, "");
            NumericUpDown numPrice = CreateLabeledIntegerNumeric(productForm, "Цена*:", 20, 260, 0, 0, 1000000);
            TextBox txtPackageSize = CreateLabeledTextBox(productForm, "Размер упаковки:", 20, 320, "");
            NumericUpDown numWeightWithout = CreateLabeledIntegerNumeric(productForm, "Вес без упаковки (кг):", 20, 380, 0, 0, 10000);
            NumericUpDown numWeightWith = CreateLabeledIntegerNumeric(productForm, "Вес с упаковкой (кг):", 20, 440, 0, 0, 10000);
            NumericUpDown numCostPrice = CreateLabeledIntegerNumeric(productForm, "Себестоимость:", 20, 500, 0, 0, 1000000);
            TextBox txtWorkshopNumber = CreateLabeledTextBox(productForm, "Номер цеха:", 20, 560, "");

            // Подпись об обязательных полях
            Label lblRequired = new Label();
            lblRequired.Text = "* - обязательные поля";
            lblRequired.ForeColor = Color.Red;
            lblRequired.Size = new Size(200, 20);
            lblRequired.Location = new Point(20, 620);
            productForm.Controls.Add(lblRequired);

            Button btnSave = new Button();
            btnSave.Text = "Сохранить";
            btnSave.Size = new Size(120, 35);
            btnSave.Location = new Point(120, 660);
            btnSave.BackColor = Color.FromArgb(103, 186, 128);
            btnSave.ForeColor = Color.White;
            btnSave.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtArticle.Text) ||
                    string.IsNullOrWhiteSpace(txtProductType.Text) ||
                    string.IsNullOrWhiteSpace(txtName.Text) ||
                    numPrice.Value == 0)
                {
                    MessageBox.Show("Заполните все обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Убираем лишние поля
                int? weightWithout = numWeightWithout.Value > 0 ? (int)numWeightWithout.Value : (int?)null;
                int? weightWith = numWeightWith.Value > 0 ? (int)numWeightWith.Value : (int?)null;
                int? costPrice = numCostPrice.Value > 0 ? (int)numCostPrice.Value : (int?)null;

                if (productId == 0)
                {
                    SaveProduct(
                        txtArticle.Text,
                        txtProductType.Text,
                        txtName.Text,
                        txtDescription.Text,
                        numPrice.Value,
                        txtPackageSize.Text,
                        weightWithout,
                        weightWith,
                        costPrice?.ToString(),
                        txtWorkshopNumber.Text,
                        productForm
                    );
                }
                else
                {
                    UpdateProduct(
                        productId,
                        txtArticle.Text,
                        txtProductType.Text,
                        txtName.Text,
                        txtDescription.Text,
                        numPrice.Value,
                        txtPackageSize.Text,
                        weightWithout,
                        weightWith,
                        costPrice?.ToString(),
                        txtWorkshopNumber.Text,
                        productForm
                    );
                }
            };
            productForm.Controls.Add(btnSave);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 660);
            btnCancel.BackColor = Color.FromArgb(252, 40, 71);
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => productForm.Close();
            productForm.Controls.Add(btnCancel);

            productForm.ShowDialog();
        }

        private void SaveProduct(string article, string productType, string name, string description,
                        decimal price, string packageSize, int? weightWithout,
                        int? weightWith, string costPrice, string workshopNumber, Form form)
        {
            try
            {
                // Получаем максимальный product_id
                int newProductId = 1;
                var maxIdQuery = "SELECT ISNULL(MAX(product_id), 0) + 1 FROM products";
                var maxIdResult = DatabaseHelper.ExecuteScalar(maxIdQuery);
                newProductId = Convert.ToInt32(maxIdResult);

                // Преобразуем decimal в int (отбрасываем дробную часть)
                int priceInt = (int)price;
                int? weightWithoutInt = weightWithout.HasValue ? (int)weightWithout.Value : (int?)null;
                int? weightWithInt = weightWith.HasValue ? (int)weightWith.Value : (int?)null;
                int? costPriceInt = SafeParseInt(costPrice);

                // УБРАТЬ created_at ИЗ ЗАПРОСА
                var query = @"INSERT INTO products (product_id, article, product_type, name, description, price, 
                     package_size, weight_without_package, weight_with_package, cost_price, workshop_number) 
                     VALUES (@productId, @article, @productType, @name, @description, @price,
                     @packageSize, @weightWithout, @weightWith, @costPrice, @workshopNumber)";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@productId", newProductId),
            new SqlParameter("@article", article.Trim()),
            new SqlParameter("@productType", productType.Trim()),
            new SqlParameter("@name", name.Trim()),
            new SqlParameter("@description", description ?? ""),
            new SqlParameter("@price", priceInt),
            new SqlParameter("@packageSize", packageSize ?? ""),
            new SqlParameter("@weightWithout", weightWithoutInt ?? (object)DBNull.Value),
            new SqlParameter("@weightWith", weightWithInt ?? (object)DBNull.Value),
            new SqlParameter("@costPrice", costPriceInt ?? (object)DBNull.Value),
            new SqlParameter("@workshopNumber", workshopNumber ?? "")
                    // УБРАТЬ параметр @createdAt
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                MessageBox.Show("Продукция успешно добавлена", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadProductsData();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void UpdateProduct(int productId, string article, string productType, string name, string description,
                  decimal price, string packageSize, int? weightWithout, int? weightWith,
                  string costPrice, string workshopNumber, Form form)
        {
            if (string.IsNullOrWhiteSpace(article) || string.IsNullOrWhiteSpace(name) || price == 0)
            {
                MessageBox.Show("Заполните обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                int priceInt = (int)price;
                int? costPriceInt = SafeParseInt(costPrice);

                var query = @"UPDATE products SET article = @article, product_type = @productType, name = @name, 
                     description = @description, price = @price, package_size = @packageSize,
                     weight_without_package = @weightWithout, weight_with_package = @weightWith,
                     cost_price = @costPrice, workshop_number = @workshopNumber
                     WHERE product_id = @productId";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@article", article),
            new SqlParameter("@productType", productType ?? ""),
            new SqlParameter("@name", name),
            new SqlParameter("@description", description ?? ""),
            new SqlParameter("@price", priceInt),
            new SqlParameter("@packageSize", packageSize ?? ""),
            new SqlParameter("@weightWithout", weightWithout ?? (object)DBNull.Value),
            new SqlParameter("@weightWith", weightWith ?? (object)DBNull.Value),
            new SqlParameter("@costPrice", costPriceInt ?? (object)DBNull.Value),
            new SqlParameter("@workshopNumber", workshopNumber ?? ""),
            new SqlParameter("@productId", productId)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                MessageBox.Show("Продукция успешно обновлена", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadProductsData();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка обновления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedProduct()
        {
            if (currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите продукт для удаления", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            int productId = Convert.ToInt32(selectedRow.Cells["product_id"].Value);
            string productName = selectedRow.Cells["name"].Value.ToString();

            var result = MessageBox.Show($"Вы уверены, что хотите удалить продукт '{productName}'?", "Подтверждение удаления",
                                       MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    var query = "DELETE FROM products WHERE product_id = @productId";
                    var parameters = new SqlParameter[] { new SqlParameter("@productId", productId) };

                    DatabaseHelper.ExecuteNonQuery(query, parameters);
                    MessageBox.Show("Продукт успешно удален", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadProductsData();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ========== МАТЕРИАЛЫ ==========
        private void LoadMaterials()
        {
            Label title = new Label();
            title.Text = "Материалы";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(300, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Panel toolPanel = new Panel();
            toolPanel.Size = new Size(950, 50);
            toolPanel.Location = new Point(20, 70);
            toolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(toolPanel);

            if (CurrentUser.IsAdmin)
            {
                Button btnAdd = new Button();
                btnAdd.Text = "Добавить материал";
                btnAdd.Size = new Size(150, 30);
                btnAdd.Location = new Point(10, 10);
                btnAdd.BackColor = Color.FromArgb(103, 186, 128);
                btnAdd.ForeColor = Color.White;
                btnAdd.Click += (s, e) => ShowMaterialForm();
                toolPanel.Controls.Add(btnAdd);

                Button btnDelete = new Button();
                btnDelete.Text = "Удалить выделенное";
                btnDelete.Size = new Size(150, 30);
                btnDelete.Location = new Point(170, 10);
                btnDelete.BackColor = Color.LightCoral;
                btnDelete.ForeColor = Color.White;
                btnDelete.Click += (s, e) => DeleteSelectedMaterial();
                toolPanel.Controls.Add(btnDelete);

                Button btnUpdate = new Button();
                btnUpdate.Text = "Обновить";
                btnUpdate.Size = new Size(100, 30);
                btnUpdate.Location = new Point(330, 10);
                btnUpdate.BackColor = Color.FromArgb(65, 105, 225);
                btnUpdate.ForeColor = Color.White;
                btnUpdate.Click += (s, e) => ShowUpdateFormForSelectedRow();
                toolPanel.Controls.Add(btnUpdate);
            }

            currentDataGridView = new DataGridView();
            currentDataGridView.Size = new Size(950, 500);
            currentDataGridView.Location = new Point(20, 130);
            currentDataGridView.ReadOnly = !CurrentUser.IsAdmin;
            currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            currentDataGridView.ScrollBars = ScrollBars.Both;
            currentDataGridView.AllowUserToAddRows = false;
            contentPanel.Controls.Add(currentDataGridView);

            if (CurrentUser.IsAdmin)
            {
                currentDataGridView.CellDoubleClick += (s, e) =>
                {
                    if (e.RowIndex >= 0)
                    {
                        int materialId = Convert.ToInt32(currentDataGridView.Rows[e.RowIndex].Cells["material_id"].Value);
                        ShowMaterialForm(materialId);
                    }
                };
            }

            // Добавляем поиск
            AddSearchToCurrentGrid("materials", new[] { "material_type", "name", "description", "unit" });

            try
            {
                var query = @"SELECT m.*, s.company_name as supplier_name 
                      FROM materials m 
                      LEFT JOIN suppliers s ON m.supplier_id = s.supplier_id";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки материалов: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowMaterialForm(int materialId = 0)
        {
            Form materialForm = new Form();
            materialForm.Text = materialId == 0 ? "Добавление материала" : "Редактирование материала";
            materialForm.Size = new Size(450, 670);
            materialForm.StartPosition = FormStartPosition.CenterParent;
            materialForm.BackColor = Color.White;

            // Обязательные поля
            TextBox txtMaterialType = CreateLabeledTextBox(materialForm, "Тип материала*:", 20, 20, "");
            TextBox txtName = CreateLabeledTextBox(materialForm, "Название*:", 20, 80, "");
            TextBox txtPrice = CreateLabeledTextBox(materialForm, "Цена*:", 20, 140, "");

            // Поставщик
            ComboBox cmbSupplier = new ComboBox();
            cmbSupplier.Size = new Size(300, 25);
            cmbSupplier.Location = new Point(20, 215);
            cmbSupplier.DropDownStyle = ComboBoxStyle.DropDownList;
            materialForm.Controls.Add(cmbSupplier);

            Label lblSupplier = new Label();
            lblSupplier.Text = "Поставщик*:";
            lblSupplier.Size = new Size(200, 20);
            lblSupplier.Location = new Point(20, 195);
            materialForm.Controls.Add(lblSupplier);

            // Дополнительные поля
            TextBox txtPackageQuantity = CreateLabeledTextBox(materialForm, "Количество в упаковке:", 20, 260, "0");
            TextBox txtUnit = CreateLabeledTextBox(materialForm, "Единица измерения:", 20, 320, "");
            TextBox txtDescription = CreateLabeledTextBox(materialForm, "Описание:", 20, 380, "");
            TextBox txtStockQuantity = CreateLabeledTextBox(materialForm, "Количество на складе:", 20, 440, "0");
            TextBox txtMinQuantity = CreateLabeledTextBox(materialForm, "Минимальное количество:", 20, 500, "0");

            // Загрузка поставщиков
            try
            {
                var suppliers = DatabaseHelper.ExecuteQuery("SELECT supplier_id, company_name FROM suppliers");
                cmbSupplier.DisplayMember = "company_name";
                cmbSupplier.ValueMember = "supplier_id";
                cmbSupplier.DataSource = suppliers;

                if (suppliers.Rows.Count > 0)
                    cmbSupplier.SelectedIndex = 0;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки поставщиков: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            // Подпись об обязательных полях
            Label lblRequired = new Label();
            lblRequired.Text = "* - обязательные поля";
            lblRequired.ForeColor = Color.Red;
            lblRequired.Size = new Size(200, 20);
            lblRequired.Location = new Point(20, 540);
            materialForm.Controls.Add(lblRequired);

            Button btnSave = new Button();
            btnSave.Text = "Сохранить";
            btnSave.Size = new Size(120, 35);
            btnSave.Location = new Point(120, 580);
            btnSave.BackColor = Color.FromArgb(103, 186, 128);
            btnSave.ForeColor = Color.White;
            btnSave.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtMaterialType.Text) ||
                    string.IsNullOrWhiteSpace(txtName.Text) ||
                    string.IsNullOrWhiteSpace(txtPrice.Text) ||
                    cmbSupplier.SelectedValue == null)
                {
                    MessageBox.Show("Заполните все обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (materialId == 0)
                {
                    SaveMaterial(txtMaterialType.Text, txtName.Text,
                               Convert.ToInt32(cmbSupplier.SelectedValue),
                               txtPackageQuantity.Text, txtUnit.Text, txtDescription.Text,
                               txtPrice.Text, txtStockQuantity.Text, txtMinQuantity.Text, materialForm);
                }
                else
                {
                    UpdateMaterial(materialId, txtMaterialType.Text, txtName.Text,
                                 Convert.ToInt32(cmbSupplier.SelectedValue),
                                 txtPackageQuantity.Text, txtUnit.Text, txtDescription.Text,
                                 txtPrice.Text, txtStockQuantity.Text, txtMinQuantity.Text, materialForm);
                }
            };

            // Загрузка данных для редактирования
            if (materialId > 0)
            {
                try
                {
                    var query = @"SELECT material_type, name, supplier_id, package_quantity, unit, 
                             description, price, stock_quantity, min_quantity 
                      FROM materials WHERE material_id = @materialId";
                    var parameters = new SqlParameter[] { new SqlParameter("@materialId", materialId) };
                    var result = DatabaseHelper.ExecuteQuery(query, parameters);

                    if (result.Rows.Count > 0)
                    {
                        var row = result.Rows[0];
                        txtMaterialType.Text = row["material_type"].ToString();
                        txtName.Text = row["name"].ToString();

                        // Установка поставщика
                        var supplierId = Convert.ToInt32(row["supplier_id"]);
                        foreach (DataRowView item in cmbSupplier.Items)
                        {
                            if (Convert.ToInt32(item["supplier_id"]) == supplierId)
                            {
                                cmbSupplier.SelectedItem = item;
                                break;
                            }
                        }

                        txtPackageQuantity.Text = row["package_quantity"].ToString();
                        txtUnit.Text = row["unit"].ToString();
                        txtDescription.Text = row["description"].ToString();
                        txtPrice.Text = row["price"].ToString();
                        txtStockQuantity.Text = row["stock_quantity"].ToString();
                        txtMinQuantity.Text = row["min_quantity"].ToString();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
            materialForm.Controls.Add(btnSave);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 580);
            btnCancel.BackColor = Color.FromArgb(252, 40, 71);
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => materialForm.Close();
            materialForm.Controls.Add(btnCancel);

            materialForm.ShowDialog();
        }

        private void SaveMaterial(string materialType, string name, int supplierId, string packageQuantity,
                        string unit, string description, string price, string stockQuantity, string minQuantity, Form form)
        {
            try
            {
                // Получаем максимальный material_id
                int newMaterialId = 1;
                var maxIdQuery = "SELECT ISNULL(MAX(material_id), 0) + 1 FROM materials";
                var maxIdResult = DatabaseHelper.ExecuteScalar(maxIdQuery);
                newMaterialId = Convert.ToInt32(maxIdResult);

                if (!decimal.TryParse(price, out decimal priceValue))
                {
                    MessageBox.Show("Введите корректную цену", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (!int.TryParse(packageQuantity, out int packageQty)) packageQty = 0;
                if (!int.TryParse(stockQuantity, out int stockQty)) stockQty = 0;
                if (!int.TryParse(minQuantity, out int minQty)) minQty = 0;

                var query = @"INSERT INTO materials (material_id, material_type, name, supplier_id, package_quantity, unit, 
                     description, price, stock_quantity, min_quantity, created_at) 
                     VALUES (@materialId, @materialType, @name, @supplierId, @packageQuantity, @unit, @description, 
                     @price, @stockQuantity, @minQuantity, @createdAt)";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@materialId", newMaterialId),
            new SqlParameter("@materialType", materialType.Trim()),
            new SqlParameter("@name", name.Trim()),
            new SqlParameter("@supplierId", supplierId),
            new SqlParameter("@packageQuantity", packageQty),
            new SqlParameter("@unit", unit ?? ""),
            new SqlParameter("@description", description ?? ""),
            new SqlParameter("@price", priceValue),
            new SqlParameter("@stockQuantity", stockQty),
            new SqlParameter("@minQuantity", minQty),
            new SqlParameter("@createdAt", DateTime.Now)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                MessageBox.Show("Материал успешно добавлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadMaterials();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void UpdateMaterial(int materialId, string materialType, string name, int supplierId,
    string packageQuantity, string unit, string description, string price,
    string stockQuantity, string minQuantity, Form form)
        {
            try
            {
                if (!decimal.TryParse(price, out decimal priceValue))
                {
                    MessageBox.Show("Введите корректную цену", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (!int.TryParse(packageQuantity, out int packageQty)) packageQty = 0;
                if (!int.TryParse(stockQuantity, out int stockQty)) stockQty = 0;
                if (!int.TryParse(minQuantity, out int minQty)) minQty = 0;

                var query = @"UPDATE materials SET material_type = @materialType, name = @name, 
                     supplier_id = @supplierId, package_quantity = @packageQuantity, 
                     unit = @unit, description = @description, price = @price,
                     stock_quantity = @stockQuantity, min_quantity = @minQuantity
                     WHERE material_id = @materialId";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@materialType", materialType.Trim()),
            new SqlParameter("@name", name.Trim()),
            new SqlParameter("@supplierId", supplierId),
            new SqlParameter("@packageQuantity", packageQty),
            new SqlParameter("@unit", unit ?? ""),
            new SqlParameter("@description", description ?? ""),
            new SqlParameter("@price", priceValue),
            new SqlParameter("@stockQuantity", stockQty),
            new SqlParameter("@minQuantity", minQty),
            new SqlParameter("@materialId", materialId)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);
                MessageBox.Show("Материал успешно обновлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadMaterials();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка обновления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedMaterial()
        {
            if (currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите материал для удаления", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            int materialId = Convert.ToInt32(selectedRow.Cells["material_id"].Value);
            string materialName = selectedRow.Cells["name"].Value.ToString();

            var result = MessageBox.Show($"Вы уверены, что хотите удалить материал '{materialName}'?", "Подтверждение удаления",
                                       MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    var query = "DELETE FROM materials WHERE material_id = @materialId";
                    var parameters = new SqlParameter[] { new SqlParameter("@materialId", materialId) };

                    DatabaseHelper.ExecuteNonQuery(query, parameters);
                    MessageBox.Show("Материал успешно удален", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadMaterials();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ========== ПОСТАВЩИКИ ==========
        private void LoadSuppliers()
        {
            Label title = new Label();
            title.Text = "Поставщики";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(300, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Panel toolPanel = new Panel();
            toolPanel.Size = new Size(950, 50);
            toolPanel.Location = new Point(20, 70);
            toolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(toolPanel);

            if (CurrentUser.IsAdmin)
            {
                Button btnAdd = new Button();
                btnAdd.Text = "Добавить поставщика";
                btnAdd.Size = new Size(150, 30);
                btnAdd.Location = new Point(10, 10);
                btnAdd.BackColor = Color.FromArgb(103, 186, 128);
                btnAdd.ForeColor = Color.White;
                btnAdd.Click += (s, e) => ShowSupplierForm();
                toolPanel.Controls.Add(btnAdd);

                Button btnDelete = new Button();
                btnDelete.Text = "Удалить выделенное";
                btnDelete.Size = new Size(150, 30);
                btnDelete.Location = new Point(170, 10);
                btnDelete.BackColor = Color.LightCoral;
                btnDelete.ForeColor = Color.White;
                btnDelete.Click += (s, e) => DeleteSelectedSupplier();
                toolPanel.Controls.Add(btnDelete);

                Button btnUpdate = new Button();
                btnUpdate.Text = "Обновить";
                btnUpdate.Size = new Size(100, 30);
                btnUpdate.Location = new Point(330, 10);
                btnUpdate.BackColor = Color.FromArgb(65, 105, 225);
                btnUpdate.ForeColor = Color.White;
                btnUpdate.Click += (s, e) => ShowUpdateFormForSelectedRow();
                toolPanel.Controls.Add(btnUpdate);
            }

            currentDataGridView = new DataGridView();
            currentDataGridView.Size = new Size(950, 500);
            currentDataGridView.Location = new Point(20, 130);
            currentDataGridView.ReadOnly = !CurrentUser.IsAdmin;
            currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            currentDataGridView.ScrollBars = ScrollBars.Both;
            currentDataGridView.AllowUserToAddRows = false;
            contentPanel.Controls.Add(currentDataGridView);

            if (CurrentUser.IsAdmin)
            {
                currentDataGridView.CellDoubleClick += (s, e) =>
                {
                    if (e.RowIndex >= 0)
                    {
                        int supplierId = Convert.ToInt32(currentDataGridView.Rows[e.RowIndex].Cells["supplier_id"].Value);
                        ShowSupplierForm(supplierId);
                    }
                };
            }

            // Добавляем поиск
            AddSearchToCurrentGrid("suppliers", new[] { "company_name", "inn", "contact_info" });

            try
            {
                var query = "SELECT * FROM suppliers";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки поставщиков: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowSupplierForm(int supplierId = 0)
        {
            Form supplierForm = new Form();
            supplierForm.Text = supplierId == 0 ? "Добавление поставщика" : "Редактирование поставщика";
            supplierForm.Size = new Size(450, 330);
            supplierForm.StartPosition = FormStartPosition.CenterParent;
            supplierForm.BackColor = Color.White;

            // Все обязательные поля
            TextBox txtCompanyName = CreateLabeledTextBox(supplierForm, "Название компании*:", 20, 20, "");
            TextBox txtINN = CreateLabeledTextBox(supplierForm, "ИНН*:", 20, 80, "");
            TextBox txtContactInfo = CreateLabeledTextBox(supplierForm, "Контактная информация*:", 20, 140, "");

            // Загрузка данных для редактирования
            if (supplierId > 0)
            {
                try
                {
                    var query = "SELECT company_name, inn, contact_info FROM suppliers WHERE supplier_id = @supplierId";
                    var parameters = new SqlParameter[] { new SqlParameter("@supplierId", supplierId) };
                    var result = DatabaseHelper.ExecuteQuery(query, parameters);

                    if (result.Rows.Count > 0)
                    {
                        var row = result.Rows[0];
                        txtCompanyName.Text = row["company_name"].ToString();
                        txtINN.Text = row["inn"].ToString();
                        txtContactInfo.Text = row["contact_info"].ToString();
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            // Подпись об обязательных полях
            Label lblRequired = new Label();
            lblRequired.Text = "* - обязательные поля";
            lblRequired.ForeColor = Color.Red;
            lblRequired.Size = new Size(200, 20);
            lblRequired.Location = new Point(20, 200);
            supplierForm.Controls.Add(lblRequired);

            Button btnSave = new Button();
            btnSave.Text = "Сохранить";
            btnSave.Size = new Size(120, 35);
            btnSave.Location = new Point(120, 240);
            btnSave.BackColor = Color.FromArgb(103, 186, 128);
            btnSave.ForeColor = Color.White;
            btnSave.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtCompanyName.Text) ||
                    string.IsNullOrWhiteSpace(txtINN.Text) ||
                    string.IsNullOrWhiteSpace(txtContactInfo.Text))
                {
                    MessageBox.Show("Заполните все обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (supplierId == 0)
                {
                    SaveSupplier(txtCompanyName.Text, txtINN.Text, txtContactInfo.Text, supplierForm);
                }
                else
                {
                    UpdateSupplier(supplierId, txtCompanyName.Text, txtINN.Text, txtContactInfo.Text, supplierForm);
                }
            };
            supplierForm.Controls.Add(btnSave);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 240);
            btnCancel.BackColor = Color.FromArgb(252, 40, 71);
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => supplierForm.Close();
            supplierForm.Controls.Add(btnCancel);

            supplierForm.ShowDialog();
        }

        private void SaveSupplier(string companyName, string inn, string contactInfo, Form form)
        {
            try
            {
                int newSupplierId = 1;
                var maxIdQuery = "SELECT ISNULL(MAX(supplier_id), 0) + 1 FROM suppliers";
                var maxIdResult = DatabaseHelper.ExecuteScalar(maxIdQuery);
                newSupplierId = Convert.ToInt32(maxIdResult);

                var query = @"INSERT INTO suppliers (supplier_id, company_name, inn, contact_info, created_at) 
                     VALUES (@supplierId, @companyName, @inn, @contactInfo, @createdAt)";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@supplierId", newSupplierId),
            new SqlParameter("@companyName", companyName.Trim()),
            new SqlParameter("@inn", inn.Trim()),
            new SqlParameter("@contactInfo", contactInfo.Trim()),
            new SqlParameter("@createdAt", DateTime.Now) // Добавлено
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);
                MessageBox.Show("Поставщик успешно добавлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadSuppliers();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void UpdateSupplier(int supplierId, string companyName, string inn, string contactInfo, Form form)
        {
            try
            {
                var query = @"UPDATE suppliers SET company_name = @companyName, inn = @inn, 
                     contact_info = @contactInfo WHERE supplier_id = @supplierId";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@companyName", companyName.Trim()),
            new SqlParameter("@inn", inn.Trim()),
            new SqlParameter("@contactInfo", contactInfo.Trim()),
            new SqlParameter("@supplierId", supplierId)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);
                MessageBox.Show("Поставщик успешно обновлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadSuppliers();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка обновления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedSupplier()
        {
            if (currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите поставщика для удаления", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            int supplierId = Convert.ToInt32(selectedRow.Cells["supplier_id"].Value);
            string companyName = selectedRow.Cells["company_name"].Value.ToString();

            var result = MessageBox.Show($"Вы уверены, что хотите удалить поставщика '{companyName}'?", "Подтверждение удаления",
                                       MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    var query = "DELETE FROM suppliers WHERE supplier_id = @supplierId";
                    var parameters = new SqlParameter[] { new SqlParameter("@supplierId", supplierId) };

                    DatabaseHelper.ExecuteNonQuery(query, parameters);
                    MessageBox.Show("Поставщик успешно удален", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadSuppliers();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ========== СОТРУДНИКИ ==========
        private void LoadEmployees()
        {
            // Сотрудники могут только просматривать, редактирование только для админов
            Label title = new Label();
            title.Text = "Сотрудники";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(300, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Panel toolPanel = new Panel();
            toolPanel.Size = new Size(950, 50);
            toolPanel.Location = new Point(20, 70);
            toolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(toolPanel);

            // Только администраторы могут управлять сотрудниками
            if (CurrentUser.IsAdmin)
            {
                Button btnAdd = new Button();
                btnAdd.Text = "Добавить сотрудника";
                btnAdd.Size = new Size(150, 30);
                btnAdd.Location = new Point(10, 10);
                btnAdd.BackColor = Color.FromArgb(103, 186, 128);
                btnAdd.ForeColor = Color.White;
                btnAdd.Click += (s, e) => ShowEmployeeForm();
                toolPanel.Controls.Add(btnAdd);

                Button btnDelete = new Button();
                btnDelete.Text = "Удалить выделенное";
                btnDelete.Size = new Size(150, 30);
                btnDelete.Location = new Point(170, 10);
                btnDelete.BackColor = Color.LightCoral;
                btnDelete.ForeColor = Color.White;
                btnDelete.Click += (s, e) => DeleteSelectedEmployee();
                toolPanel.Controls.Add(btnDelete);

                Button btnUpdate = new Button();
                btnUpdate.Text = "Обновить";
                btnUpdate.Size = new Size(100, 30);
                btnUpdate.Location = new Point(330, 10);
                btnUpdate.BackColor = Color.FromArgb(65, 105, 225);
                btnUpdate.ForeColor = Color.White;
                btnUpdate.Click += (s, e) => ShowUpdateFormForSelectedRow();
                toolPanel.Controls.Add(btnUpdate);
            }

            currentDataGridView = new DataGridView();
            currentDataGridView.Size = new Size(950, 500);
            currentDataGridView.Location = new Point(20, 130);
            currentDataGridView.ReadOnly = !CurrentUser.IsAdmin; // Только чтение для сотрудников
            currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            currentDataGridView.ScrollBars = ScrollBars.Both;
            currentDataGridView.AllowUserToAddRows = false;
            contentPanel.Controls.Add(currentDataGridView);

            // Двойной клик только для администраторов
            if (CurrentUser.IsAdmin)
            {
                currentDataGridView.CellDoubleClick += (s, e) =>
                {
                    if (e.RowIndex >= 0)
                    {
                        int employeeId = Convert.ToInt32(currentDataGridView.Rows[e.RowIndex].Cells["employee_id"].Value);
                        ShowEmployeeForm(employeeId);
                    }
                };
            }

            // Добавляем поиск для всех пользователей
            AddSearchToCurrentGrid("employees", new[] { "full_name", "login", "access_level", "health_status" });

            try
            {
                var query = @"SELECT employee_id, full_name, birth_date, passport_data, 
                             bank_details, has_family, health_status, access_level, login 
                      FROM employees";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки сотрудников: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void LoadEmployeesData()
        {
            try
            {
                var query = @"SELECT employee_id, full_name, birth_date, passport_data, 
                             bank_details, has_family, health_status, access_level, login 
                      FROM employees";
                var result = DatabaseHelper.ExecuteQuery(query);

                // Обрабатываем поле has_family перед отображением
                foreach (DataRow row in result.Rows)
                {
                    if (row["has_family"] == DBNull.Value)
                    {
                        row["has_family"] = false;
                    }
                    else if (row["has_family"] is string hasFamilyString)
                    {
                        // Если значение хранится как строка
                        row["has_family"] = hasFamilyString.ToLower() == "true" || hasFamilyString == "1";
                    }
                }

                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();

                // Настраиваем отображение boolean значений
                if (currentDataGridView.Columns.Contains("has_family"))
                {
                    currentDataGridView.Columns["has_family"].HeaderText = "Наличие семьи";
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки сотрудников: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowEmployeeForm(int employeeId = 0)
        {
            Form employeeForm = new Form();
            employeeForm.Text = employeeId == 0 ? "Добавление сотрудника" : "Редактирование сотрудника";
            employeeForm.Size = new Size(450, 650);
            employeeForm.StartPosition = FormStartPosition.CenterParent;
            employeeForm.BackColor = Color.White;

            // Обязательные поля - ЗАМЕНИТЬ PlaceholderTextBox на TextBox
            TextBox txtFullName = CreateLabeledTextBox(employeeForm, "ФИО*:", 20, 20, "");
            DateTimePicker dtpBirthDate = CreateLabeledDateTimePicker(employeeForm, "Дата рождения*:", 20, 80);
            TextBox txtPassport = CreateLabeledTextBox(employeeForm, "Паспортные данные*:", 20, 140, "");
            TextBox txtBankDetails = CreateLabeledTextBox(employeeForm, "Банковские реквизиты*:", 20, 200, "");
            TextBox txtLogin = CreateLabeledTextBox(employeeForm, "Логин*:", 20, 260, "");
            TextBox txtPassword = CreateLabeledTextBox(employeeForm, "Пароль*:", 20, 320, "");
            txtPassword.UseSystemPasswordChar = true;

            // Дополнительные поля
            CheckBox chkHasFamily = CreateLabeledCheckBox(employeeForm, "Наличие семьи:", 20, 380);
            TextBox txtHealth = CreateLabeledTextBox(employeeForm, "Состояние здоровья:", 20, 410, "");
            ComboBox cmbAccessLevel = CreateLabeledComboBox(employeeForm, "Уровень доступа*:", 20, 470, new string[] { "employee", "admin" });

            // Загрузка данных для редактирования
            if (employeeId > 0)
            {
                try
                {
                    var query = @"SELECT full_name, birth_date, passport_data, bank_details, 
                             has_family, health_status, access_level, login 
                      FROM employees WHERE employee_id = @employeeId";
                    var parameters = new SqlParameter[] { new SqlParameter("@employeeId", employeeId) };
                    var result = DatabaseHelper.ExecuteQuery(query, parameters);

                    if (result.Rows.Count > 0)
                    {
                        var row = result.Rows[0];
                        txtFullName.Text = row["full_name"].ToString();
                        dtpBirthDate.Value = Convert.ToDateTime(row["birth_date"]);
                        txtPassport.Text = row["passport_data"].ToString();
                        txtBankDetails.Text = row["bank_details"].ToString();

                        // Безопасное преобразование has_family
                        if (row["has_family"] != DBNull.Value)
                        {
                            if (row["has_family"] is bool hasFamilyBool)
                            {
                                chkHasFamily.Checked = hasFamilyBool;
                            }
                            else if (row["has_family"] is string hasFamilyString)
                            {
                                chkHasFamily.Checked = hasFamilyString.ToLower() == "true" || hasFamilyString == "1";
                            }
                            else if (row["has_family"] is int hasFamilyInt)
                            {
                                chkHasFamily.Checked = hasFamilyInt == 1;
                            }
                        }
                        else
                        {
                            chkHasFamily.Checked = false;
                        }

                        txtHealth.Text = row["health_status"].ToString();

                        // Устанавливаем уровень доступа
                        string accessLevel = row["access_level"].ToString();
                        if (cmbAccessLevel.Items.Contains(accessLevel))
                        {
                            cmbAccessLevel.SelectedItem = accessLevel;
                        }
                        else
                        {
                            cmbAccessLevel.SelectedIndex = 0;
                        }

                        txtLogin.Text = row["login"].ToString();
                        txtPassword.Text = ""; // Очищаем поле пароля
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }

            // Подпись об обязательных полях
            Label lblRequired = new Label();
            lblRequired.Text = "* - обязательные поля";
            lblRequired.ForeColor = Color.Red;
            lblRequired.Size = new Size(200, 20);
            lblRequired.Location = new Point(20, 520);
            employeeForm.Controls.Add(lblRequired);

            Button btnSave = new Button();
            btnSave.Text = "Сохранить";
            btnSave.Size = new Size(120, 35);
            btnSave.Location = new Point(120, 560);
            btnSave.BackColor = Color.FromArgb(103, 186, 128);
            btnSave.ForeColor = Color.White;
            btnSave.Click += (s, e) =>
            {
                if (string.IsNullOrWhiteSpace(txtFullName.Text) ||
                    string.IsNullOrWhiteSpace(txtPassport.Text) ||
                    string.IsNullOrWhiteSpace(txtBankDetails.Text) ||
                    string.IsNullOrWhiteSpace(txtLogin.Text))
                {
                    MessageBox.Show("Заполните все обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                // Для редактирования проверяем пароль только если он введен и не является placeholder
                string password = "";
                if (employeeId > 0)
                {
                    password = (txtPassword.Text == "********" || string.IsNullOrWhiteSpace(txtPassword.Text)) ? null : txtPassword.Text;
                }
                else
                {
                    password = string.IsNullOrWhiteSpace(txtPassword.Text) ? null : txtPassword.Text;
                }

                if (employeeId == 0)
                {
                    if (string.IsNullOrEmpty(password))
                    {
                        MessageBox.Show("Введите пароль для нового сотрудника", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    SaveEmployee(txtFullName.Text, dtpBirthDate.Value, txtPassport.Text, txtBankDetails.Text,
                               chkHasFamily.Checked, txtHealth.Text, cmbAccessLevel.SelectedItem.ToString(),
                               txtLogin.Text, password, employeeForm);
                }
                else
                {
                    UpdateEmployee(employeeId, txtFullName.Text, dtpBirthDate.Value, txtPassport.Text, txtBankDetails.Text,
                                 chkHasFamily.Checked, txtHealth.Text, cmbAccessLevel.SelectedItem.ToString(),
                                 txtLogin.Text, password, employeeForm);
                }
            };
            employeeForm.Controls.Add(btnSave);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 560);
            btnCancel.BackColor = Color.FromArgb(252, 40, 71);
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => employeeForm.Close();
            employeeForm.Controls.Add(btnCancel);

            employeeForm.ShowDialog();
        }

        private void UpdateEmployee(int employeeId, string fullName, DateTime birthDate, string passport, string bankDetails,
                          bool hasFamily, string health, string accessLevel, string login, string password, Form form)
        {
            try
            {
                string query;
                SqlParameter[] parameters;

                if (string.IsNullOrEmpty(password))
                {
                    // Обновляем без пароля
                    query = @"UPDATE employees SET full_name = @fullName, birth_date = @birthDate, 
                     passport_data = @passport, bank_details = @bankDetails, has_family = @hasFamily,
                     health_status = @health, access_level = @accessLevel, login = @login
                     WHERE employee_id = @employeeId";

                    parameters = new SqlParameter[]
                    {
                new SqlParameter("@fullName", fullName.Trim()),
                new SqlParameter("@birthDate", birthDate),
                new SqlParameter("@passport", passport.Trim()),
                new SqlParameter("@bankDetails", bankDetails.Trim()),
                new SqlParameter("@hasFamily", hasFamily),
                new SqlParameter("@health", health ?? ""),
                new SqlParameter("@accessLevel", accessLevel),
                new SqlParameter("@login", login.Trim()),
                new SqlParameter("@employeeId", employeeId)
                    };
                }
                else
                {
                    // Обновляем с паролем
                    query = @"UPDATE employees SET full_name = @fullName, birth_date = @birthDate, 
                     passport_data = @passport, bank_details = @bankDetails, has_family = @hasFamily,
                     health_status = @health, access_level = @accessLevel, login = @login,
                     password_hash = @password
                     WHERE employee_id = @employeeId";

                    parameters = new SqlParameter[]
                    {
                new SqlParameter("@fullName", fullName.Trim()),
                new SqlParameter("@birthDate", birthDate),
                new SqlParameter("@passport", passport.Trim()),
                new SqlParameter("@bankDetails", bankDetails.Trim()),
                new SqlParameter("@hasFamily", hasFamily),
                new SqlParameter("@health", health ?? ""),
                new SqlParameter("@accessLevel", accessLevel),
                new SqlParameter("@login", login.Trim()),
                new SqlParameter("@password", password),
                new SqlParameter("@employeeId", employeeId)
                    };
                }

                DatabaseHelper.ExecuteNonQuery(query, parameters);
                MessageBox.Show("Сотрудник успешно обновлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadEmployees();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка обновления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void SaveEmployee(string fullName, DateTime birthDate, string passport, string bankDetails,
                        bool hasFamily, string health, string accessLevel, string login, string password, Form form)
        {
            try
            {
                // Получаем максимальный employee_id
                int newEmployeeId = 1;
                var maxIdQuery = "SELECT ISNULL(MAX(employee_id), 0) + 1 FROM employees";
                var maxIdResult = DatabaseHelper.ExecuteScalar(maxIdQuery);
                newEmployeeId = Convert.ToInt32(maxIdResult);

                var query = @"INSERT INTO employees (employee_id, full_name, birth_date, passport_data, bank_details, 
                                 has_family, health_status, access_level, login, password_hash, created_at) 
                     VALUES (@employeeId, @fullName, @birthDate, @passport, @bankDetails, @hasFamily, @health, @accessLevel, @login, @password, @createdAt)";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@employeeId", newEmployeeId),
            new SqlParameter("@fullName", fullName.Trim()),
            new SqlParameter("@birthDate", birthDate),
            new SqlParameter("@passport", passport.Trim()),
            new SqlParameter("@bankDetails", bankDetails.Trim()),
            new SqlParameter("@hasFamily", hasFamily),
            new SqlParameter("@health", health ?? ""),
            new SqlParameter("@accessLevel", accessLevel),
            new SqlParameter("@login", login.Trim()),
            new SqlParameter("@password", password),
            new SqlParameter("@createdAt", DateTime.Now)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                MessageBox.Show("Сотрудник успешно добавлен", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadEmployees();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedEmployee()
        {
            if (currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите сотрудника для удаления", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            int employeeId = Convert.ToInt32(selectedRow.Cells["employee_id"].Value);
            string employeeName = selectedRow.Cells["full_name"].Value.ToString();

            var result = MessageBox.Show($"Вы уверены, что хотите удалить сотрудника '{employeeName}'?", "Подтверждение удаления",
                                       MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    var query = "DELETE FROM employees WHERE employee_id = @employeeId";
                    var parameters = new SqlParameter[] { new SqlParameter("@employeeId", employeeId) };

                    DatabaseHelper.ExecuteNonQuery(query, parameters);
                    MessageBox.Show("Сотрудник успешно удален", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadEmployees();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ========== ПРОИЗВОДСТВЕННЫЕ ЗАЯВКИ ==========
        private void LoadProductionOrders()
        {
            Label title = new Label();
            title.Text = "Производственные заявки";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(350, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Panel toolPanel = new Panel();
            toolPanel.Size = new Size(950, 50);
            toolPanel.Location = new Point(20, 70);
            toolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(toolPanel);

            // Только администраторы могут добавлять заявки
            if (CurrentUser.IsAdmin)
            {
                Button btnAdd = new Button();
                btnAdd.Text = "Добавить заявку";
                btnAdd.Size = new Size(150, 30);
                btnAdd.Location = new Point(10, 10);
                btnAdd.BackColor = Color.FromArgb(103, 186, 128);
                btnAdd.ForeColor = Color.White;
                btnAdd.Click += (s, e) => ShowProductionOrderForm();
                toolPanel.Controls.Add(btnAdd);

                Button btnDelete = new Button();
                btnDelete.Text = "Удалить выделенное";
                btnDelete.Size = new Size(150, 30);
                btnDelete.Location = new Point(170, 10);
                btnDelete.BackColor = Color.LightCoral;
                btnDelete.ForeColor = Color.White;
                btnDelete.Click += (s, e) => DeleteSelectedProductionOrder();
                toolPanel.Controls.Add(btnDelete);
            }

            currentDataGridView = new DataGridView();
            currentDataGridView.Size = new Size(950, 500);
            currentDataGridView.Location = new Point(20, 130);
            currentDataGridView.ReadOnly = true; // Всегда только чтение для заявок
            currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            currentDataGridView.ScrollBars = ScrollBars.Both;
            currentDataGridView.AllowUserToAddRows = false;
            contentPanel.Controls.Add(currentDataGridView);

            // Добавляем поиск
            AddSearchToCurrentGrid("production_orders", new[] { "status", "priority" });

            try
            {
                var query = @"SELECT 
                po.order_id as 'ID',
                p.company_name as 'Partner',
                pr.name as 'Product', 
                e.full_name as 'Employee',
                FORMAT(po.order_date, 'dd.MM.yyyy') as 'Order Date',
                FORMAT(po.production_date, 'dd.MM.yyyy') as 'Prod Date',
                po.quantity as 'Qty',
                UPPER(LEFT(po.status, 1)) + LOWER(SUBSTRING(po.status, 2, LEN(po.status))) as 'Status',
                UPPER(LEFT(po.priority, 1)) + LOWER(SUBSTRING(po.priority, 2, LEN(po.priority))) as 'Priority'
            FROM production_orders po
            LEFT JOIN partners p ON po.partner_id = p.partner_id
            LEFT JOIN products pr ON po.product_id = pr.product_id
            LEFT JOIN employees e ON po.employee_id = e.employee_id
            ORDER BY po.order_date DESC";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки заявок: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowProductionOrderForm(int orderId = 0)
        {
            Form orderForm = new Form();
            orderForm.Text = orderId == 0 ? "Добавление заявки" : "Редактирование заявки";
            orderForm.Size = new Size(400, 450);
            orderForm.StartPosition = FormStartPosition.CenterParent;
            orderForm.BackColor = Color.White;

            // Комбобоксы для выбора партнера, продукции и сотрудника
            ComboBox cmbPartner = new ComboBox();
            cmbPartner.Size = new Size(300, 25);
            cmbPartner.Location = new Point(20, 45);
            cmbPartner.DropDownStyle = ComboBoxStyle.DropDownList;
            orderForm.Controls.Add(cmbPartner);

            Label lblPartner = new Label();
            lblPartner.Text = "Партнер:";
            lblPartner.Size = new Size(200, 20);
            lblPartner.Location = new Point(20, 25);
            orderForm.Controls.Add(lblPartner);

            ComboBox cmbProduct = new ComboBox();
            cmbProduct.Size = new Size(300, 25);
            cmbProduct.Location = new Point(20, 105);
            cmbProduct.DropDownStyle = ComboBoxStyle.DropDownList;
            orderForm.Controls.Add(cmbProduct);

            Label lblProduct = new Label();
            lblProduct.Text = "Продукция:";
            lblProduct.Size = new Size(200, 20);
            lblProduct.Location = new Point(20, 85);
            orderForm.Controls.Add(lblProduct);

            ComboBox cmbEmployee = new ComboBox();
            cmbEmployee.Size = new Size(300, 25);
            cmbEmployee.Location = new Point(20, 165);
            cmbEmployee.DropDownStyle = ComboBoxStyle.DropDownList;
            orderForm.Controls.Add(cmbEmployee);

            Label lblEmployee = new Label();
            lblEmployee.Text = "Сотрудник:";
            lblEmployee.Size = new Size(200, 20);
            lblEmployee.Location = new Point(20, 145);
            orderForm.Controls.Add(lblEmployee);

            // Загрузка данных в комбобоксы
            try
            {
                var partners = DatabaseHelper.ExecuteQuery("SELECT partner_id, company_name FROM partners");
                cmbPartner.DisplayMember = "company_name";
                cmbPartner.ValueMember = "partner_id";
                cmbPartner.DataSource = partners;

                var products = DatabaseHelper.ExecuteQuery("SELECT product_id, name FROM products");
                cmbProduct.DisplayMember = "name";
                cmbProduct.ValueMember = "product_id";
                cmbProduct.DataSource = products;

                var employees = DatabaseHelper.ExecuteQuery("SELECT employee_id, full_name FROM employees");
                cmbEmployee.DisplayMember = "full_name";
                cmbEmployee.ValueMember = "employee_id";
                cmbEmployee.DataSource = employees;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            DateTimePicker dtpOrderDate = CreateLabeledDateTimePicker(orderForm, "Дата заявки:", 20, 205);
            DateTimePicker dtpProductionDate = CreateLabeledDateTimePicker(orderForm, "Дата производства:", 20, 265);
            TextBox txtQuantity = CreateLabeledTextBox(orderForm, "Количество:", 20, 325, "");
            ComboBox cmbStatus = CreateLabeledComboBox(orderForm, "Статус:", 20, 385, new string[] { "new", "in_progress", "completed", "cancelled" });
            ComboBox cmbPriority = CreateLabeledComboBox(orderForm, "Приоритет:", 20, 445, new string[] { "low", "normal", "high", "urgent" });

            Button btnSave = new Button();
            btnSave.Text = "Сохранить";
            btnSave.Size = new Size(120, 35);
            btnSave.Location = new Point(120, 505);
            btnSave.BackColor = Color.FromArgb(103, 186, 128);
            btnSave.ForeColor = Color.White;
            btnSave.Click += (s, e) =>
            {
                SaveProductionOrder(
                    cmbPartner.SelectedValue != null ? Convert.ToInt32(cmbPartner.SelectedValue) : 0,
                    cmbProduct.SelectedValue != null ? Convert.ToInt32(cmbProduct.SelectedValue) : 0,
                    cmbEmployee.SelectedValue != null ? Convert.ToInt32(cmbEmployee.SelectedValue) : 0,
                    dtpOrderDate.Value, dtpProductionDate.Value, txtQuantity.Text,
                    cmbStatus.SelectedItem.ToString(), cmbPriority.SelectedItem.ToString(), orderForm);
            };
            orderForm.Controls.Add(btnSave);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 505);
            btnCancel.BackColor = Color.FromArgb(252, 40, 71);
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => orderForm.Close();
            orderForm.Controls.Add(btnCancel);

            orderForm.ShowDialog();
        }

        private void SaveProductionOrder(int partnerId, int productId, int employeeId, DateTime orderDate,
                               DateTime productionDate, string quantity, string status, string priority, Form form)
        {
            if (partnerId == 0 || productId == 0 || employeeId == 0 || string.IsNullOrWhiteSpace(quantity))
            {
                MessageBox.Show("Заполните обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                if (!int.TryParse(quantity, out int quantityValue))
                {
                    MessageBox.Show("Введите корректное количество", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var query = @"INSERT INTO production_orders (partner_id, product_id, employee_id, order_date, 
                     production_date, quantity, status, priority, created_at) 
                     VALUES (@partnerId, @productId, @employeeId, @orderDate, @productionDate, 
                     @quantity, @status, @priority, @createdAt)";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@partnerId", partnerId),
            new SqlParameter("@productId", productId),
            new SqlParameter("@employeeId", employeeId),
            new SqlParameter("@orderDate", orderDate),
            new SqlParameter("@productionDate", productionDate),
            new SqlParameter("@quantity", quantityValue),
            new SqlParameter("@status", status),
            new SqlParameter("@priority", priority),
            new SqlParameter("@createdAt", DateTime.Now)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                MessageBox.Show("Заявка успешно добавлена", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadProductionOrders();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedProductionOrder()
        {
            if (currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите заявку для удаления", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            int orderId = Convert.ToInt32(selectedRow.Cells["order_id"].Value);

            var result = MessageBox.Show($"Вы уверены, что хотите удалить заявку #{orderId}?", "Подтверждение удаления",
                                       MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    var query = "DELETE FROM production_orders WHERE order_id = @orderId";
                    var parameters = new SqlParameter[] { new SqlParameter("@orderId", orderId) };

                    DatabaseHelper.ExecuteNonQuery(query, parameters);
                    MessageBox.Show("Заявка успешно удалена", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadProductionOrders();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ========== ИСТОРИЯ ПРОДАЖ ==========
        private void LoadSalesHistory()
        {
            Label title = new Label();
            title.Text = "История продаж";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(300, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Panel toolPanel = new Panel();
            toolPanel.Size = new Size(950, 50);
            toolPanel.Location = new Point(20, 70);
            toolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(toolPanel);

            // Только администраторы могут добавлять продажи
            if (CurrentUser.IsAdmin)
            {
                Button btnAdd = new Button();
                btnAdd.Text = "Добавить продажу";
                btnAdd.Size = new Size(150, 30);
                btnAdd.Location = new Point(10, 10);
                btnAdd.BackColor = Color.FromArgb(103, 186, 128);
                btnAdd.ForeColor = Color.White;
                btnAdd.Click += (s, e) => ShowSaleForm();
                toolPanel.Controls.Add(btnAdd);

                Button btnDelete = new Button();
                btnDelete.Text = "Удалить выделенное";
                btnDelete.Size = new Size(150, 30);
                btnDelete.Location = new Point(170, 10);
                btnDelete.BackColor = Color.LightCoral;
                btnDelete.ForeColor = Color.White;
                btnDelete.Click += (s, e) => DeleteSelectedSale();
                toolPanel.Controls.Add(btnDelete);
            }

            currentDataGridView = new DataGridView();
            currentDataGridView.Size = new Size(950, 500);
            currentDataGridView.Location = new Point(20, 130);
            currentDataGridView.ReadOnly = true; // Всегда только чтение для истории
            currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
            currentDataGridView.ScrollBars = ScrollBars.Both;
            currentDataGridView.AllowUserToAddRows = false;
            contentPanel.Controls.Add(currentDataGridView);

            // Добавляем поиск
            AddSearchToCurrentGrid("sales_history", new[] { "sale_date", "quantity", "amount" });

            try
            {
                var query = @"SELECT 
                sh.sale_id as 'ID',
                p.company_name as 'Partner',
                pr.name as 'Product', 
                e.full_name as 'Employee',
                FORMAT(sh.sale_date, 'dd.MM.yyyy') as 'Sale Date',
                sh.quantity as 'Qty',
                FORMAT(sh.amount, 'N0') as 'Amount',
                CONCAT(sh.discount_percent, '%') as 'Discount'
            FROM sales_history sh
            LEFT JOIN partners p ON sh.partner_id = p.partner_id
            LEFT JOIN products pr ON sh.product_id = pr.product_id
            LEFT JOIN employees e ON sh.employee_id = e.employee_id
            ORDER BY sh.sale_date DESC";
                var result = DatabaseHelper.ExecuteQuery(query);
                currentDataGridView.DataSource = result;
                ConfigureDataGridViewWithScroll();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки истории продаж: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowSaleForm(int saleId = 0)
        {
            Form saleForm = new Form();
            saleForm.Text = saleId == 0 ? "Добавление продажи" : "Редактирование продажи";
            saleForm.Size = new Size(400, 450);
            saleForm.StartPosition = FormStartPosition.CenterParent;
            saleForm.BackColor = Color.White;

            // Комбобоксы для выбора партнера, продукции и сотрудника
            ComboBox cmbPartner = new ComboBox();
            cmbPartner.Size = new Size(300, 25);
            cmbPartner.Location = new Point(20, 45);
            cmbPartner.DropDownStyle = ComboBoxStyle.DropDownList;
            saleForm.Controls.Add(cmbPartner);

            Label lblPartner = new Label();
            lblPartner.Text = "Партнер:";
            lblPartner.Size = new Size(200, 20);
            lblPartner.Location = new Point(20, 25);
            saleForm.Controls.Add(lblPartner);

            ComboBox cmbProduct = new ComboBox();
            cmbProduct.Size = new Size(300, 25);
            cmbProduct.Location = new Point(20, 105);
            cmbProduct.DropDownStyle = ComboBoxStyle.DropDownList;
            saleForm.Controls.Add(cmbProduct);

            Label lblProduct = new Label();
            lblProduct.Text = "Продукция:";
            lblProduct.Size = new Size(200, 20);
            lblProduct.Location = new Point(20, 85);
            saleForm.Controls.Add(lblProduct);

            ComboBox cmbEmployee = new ComboBox();
            cmbEmployee.Size = new Size(300, 25);
            cmbEmployee.Location = new Point(20, 165);
            cmbEmployee.DropDownStyle = ComboBoxStyle.DropDownList;
            saleForm.Controls.Add(cmbEmployee);

            Label lblEmployee = new Label();
            lblEmployee.Text = "Сотрудник:";
            lblEmployee.Size = new Size(200, 20);
            lblEmployee.Location = new Point(20, 145);
            saleForm.Controls.Add(lblEmployee);

            // Загрузка данных в комбобоксы
            try
            {
                var partners = DatabaseHelper.ExecuteQuery("SELECT partner_id, company_name FROM partners");
                cmbPartner.DisplayMember = "company_name";
                cmbPartner.ValueMember = "partner_id";
                cmbPartner.DataSource = partners;

                var products = DatabaseHelper.ExecuteQuery("SELECT product_id, name, price FROM products");
                cmbProduct.DisplayMember = "name";
                cmbProduct.ValueMember = "product_id";
                cmbProduct.DataSource = products;

                var employees = DatabaseHelper.ExecuteQuery("SELECT employee_id, full_name FROM employees");
                cmbEmployee.DisplayMember = "full_name";
                cmbEmployee.ValueMember = "employee_id";
                cmbEmployee.DataSource = employees;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки данных: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            DateTimePicker dtpSaleDate = CreateLabeledDateTimePicker(saleForm, "Дата продажи:", 20, 205);
            TextBox txtQuantity = CreateLabeledTextBox(saleForm, "Количество:", 20, 265, "");
            TextBox txtDiscount = CreateLabeledTextBox(saleForm, "Скидка (%):", 20, 325, "0");

            Button btnSave = new Button();
            btnSave.Text = "Сохранить";
            btnSave.Size = new Size(120, 35);
            btnSave.Location = new Point(120, 385);
            btnSave.BackColor = Color.FromArgb(103, 186, 128);
            btnSave.ForeColor = Color.White;
            btnSave.Click += (s, e) =>
            {
                SaveSale(
                    cmbPartner.SelectedValue != null ? Convert.ToInt32(cmbPartner.SelectedValue) : 0,
                    cmbProduct.SelectedValue != null ? Convert.ToInt32(cmbProduct.SelectedValue) : 0,
                    cmbEmployee.SelectedValue != null ? Convert.ToInt32(cmbEmployee.SelectedValue) : 0,
                    dtpSaleDate.Value, txtQuantity.Text, txtDiscount.Text, saleForm);
            };
            saleForm.Controls.Add(btnSave);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 385);
            btnCancel.BackColor = Color.FromArgb(252, 40, 71);
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => saleForm.Close();
            saleForm.Controls.Add(btnCancel);

            saleForm.ShowDialog();
        }

        private void SaveSale(int partnerId, int productId, int employeeId, DateTime saleDate,
                    string quantity, string discount, Form form)
        {
            if (partnerId == 0 || productId == 0 || employeeId == 0 || string.IsNullOrWhiteSpace(quantity))
            {
                MessageBox.Show("Заполните обязательные поля", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                if (!int.TryParse(quantity, out int quantityValue))
                {
                    MessageBox.Show("Введите корректное количество", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                if (!int.TryParse(discount, out int discountValue)) discountValue = 0;

                // Получаем цену продукта
                var priceQuery = "SELECT price FROM products WHERE product_id = @productId";
                var priceParams = new SqlParameter[] { new SqlParameter("@productId", productId) };
                var priceResult = DatabaseHelper.ExecuteQuery(priceQuery, priceParams);

                if (priceResult.Rows.Count == 0)
                {
                    MessageBox.Show("Продукт не найден", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    return;
                }

                decimal price = Convert.ToDecimal(priceResult.Rows[0]["price"]);
                decimal amount = price * quantityValue * (100 - discountValue) / 100;

                var query = @"INSERT INTO sales_history (partner_id, product_id, employee_id, sale_date, 
                     quantity, amount, discount_percent, created_at) 
                     VALUES (@partnerId, @productId, @employeeId, @saleDate, @quantity, @amount, @discount, @createdAt)";

                var parameters = new SqlParameter[]
                {
            new SqlParameter("@partnerId", partnerId),
            new SqlParameter("@productId", productId),
            new SqlParameter("@employeeId", employeeId),
            new SqlParameter("@saleDate", saleDate),
            new SqlParameter("@quantity", quantityValue),
            new SqlParameter("@amount", amount),
            new SqlParameter("@discount", discountValue),
            new SqlParameter("@createdAt", DateTime.Now)
                };

                DatabaseHelper.ExecuteNonQuery(query, parameters);

                // Обновляем общий объем продаж партнера
                var updatePartnerQuery = @"UPDATE partners SET total_sales_volume = total_sales_volume + @amount 
                                 WHERE partner_id = @partnerId";
                var updateParams = new SqlParameter[]
                {
            new SqlParameter("@amount", amount),
            new SqlParameter("@partnerId", partnerId)
                };
                DatabaseHelper.ExecuteNonQuery(updatePartnerQuery, updateParams);

                MessageBox.Show("Продажа успешно добавлена", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                form.Close();
                LoadSalesHistory();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteSelectedSale()
        {
            if (currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите продажу для удаления", "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            int saleId = Convert.ToInt32(selectedRow.Cells["sale_id"].Value);

            var result = MessageBox.Show($"Вы уверены, что хотите удалить продажу #{saleId}?", "Подтверждение удаления",
                                       MessageBoxButtons.YesNo, MessageBoxIcon.Question);

            if (result == DialogResult.Yes)
            {
                try
                {
                    var query = "DELETE FROM sales_history WHERE sale_id = @saleId";
                    var parameters = new SqlParameter[] { new SqlParameter("@saleId", saleId) };

                    DatabaseHelper.ExecuteNonQuery(query, parameters);
                    MessageBox.Show("Продажа успешно удалена", "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    LoadSalesHistory();
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Ошибка удаления: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // ========== ОТЧЕТЫ ==========
        private void ShowReports()
        {
            Label title = new Label();
            title.Text = "Отчеты и аналитика";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(300, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            string[] reports = {
                "Отчет по реализации продукции",
                "Отчет по остаткам на складе",
                "Аналитический отчет по партнерам",
                "Аналитический отчет по поставщикам",
                "Отчет по производственным заявкам",
                "Отчет по сотрудникам"
            };

            for (int i = 0; i < reports.Length; i++)
            {
                Button btnReport = new Button();
                btnReport.Text = reports[i];
                btnReport.Size = new Size(300, 40);
                btnReport.Location = new Point(20, 80 + i * 50);
                btnReport.BackColor = Color.FromArgb(103, 186, 128);
                btnReport.ForeColor = Color.White;

                string reportName = reports[i];
                btnReport.Click += (s, e) => GenerateReport(reportName);

                contentPanel.Controls.Add(btnReport);
            }
        }

        private void GenerateReport(string reportName)
        {
            try
            {
                string query = "";
                string title = "";

                switch (reportName)
                {
                    case "Отчет по реализации продукции":
                        query = @"SELECT 
                    p.name as 'Product', 
                    SUM(sh.quantity) as 'Qty', 
                    FORMAT(SUM(sh.amount), 'N0') as 'Amount',
                    CONCAT(CAST(AVG(CAST(sh.discount_percent AS DECIMAL(5,2))) AS DECIMAL(5,2)), '%') as 'Avg Disc'
                FROM sales_history sh
                JOIN products p ON sh.product_id = p.product_id
                GROUP BY p.name
                ORDER BY SUM(sh.amount) DESC";
                        title = "Product Sales Report";
                        break;

                    case "Отчет по остаткам на складе":
                        query = @"SELECT 
                    name as 'Material', 
                    material_type as 'Type', 
                    stock_quantity as 'Qty',
                    unit as 'Unit', 
                    min_quantity as 'Min Stock',
                    CASE 
                        WHEN stock_quantity < min_quantity THEN 'Low Stock' 
                        ELSE 'Normal' 
                    END as 'Status'
                FROM materials
                ORDER BY Status, Qty";
                        title = "Warehouse Stock Report";
                        break;

                    case "Аналитический отчет по партнерам":
                        query = @"SELECT 
                    company_name as 'Partner', 
                    director_name as 'Director', 
                    rating as 'Rating',
                    FORMAT(total_sales_volume, 'N0') as 'Sales Vol',
                    CASE 
                        WHEN total_sales_volume < 10000 THEN '0%'
                        WHEN total_sales_volume < 50000 THEN '5%' 
                        WHEN total_sales_volume < 300000 THEN '10%'
                        ELSE '15%'
                    END as 'Discount'
                FROM partners
                ORDER BY total_sales_volume DESC";
                        title = "Partners Analytics Report";
                        break;

                    case "Аналитический отчет по поставщикам":
                        query = @"SELECT 
                    s.company_name as 'Supplier', 
                    s.inn as 'INN', 
                    COUNT(m.material_id) as 'Mat Count',
                    SUM(m.stock_quantity) as 'Total Stock'
                FROM suppliers s
                LEFT JOIN materials m ON s.supplier_id = m.supplier_id
                GROUP BY s.company_name, s.inn
                ORDER BY COUNT(m.material_id) DESC";
                        title = "Suppliers Analytics Report";
                        break;

                    case "Отчет по производственным заявкам":
                        query = @"SELECT 
                    po.order_id as 'ID', 
                    p.company_name as 'Partner', 
                    pr.name as 'Product', 
                    po.quantity as 'Qty',
                    UPPER(LEFT(po.status, 1)) + LOWER(SUBSTRING(po.status, 2, LEN(po.status))) as 'Status', 
                    FORMAT(po.order_date, 'dd.MM.yyyy') as 'Order Date',
                    FORMAT(po.production_date, 'dd.MM.yyyy') as 'Prod Date'
                FROM production_orders po
                JOIN partners p ON po.partner_id = p.partner_id
                JOIN products pr ON po.product_id = pr.product_id
                ORDER BY po.order_date DESC";
                        title = "Production Orders Report";
                        break;

                    case "Отчет по сотрудникам":
                        query = @"SELECT 
                    full_name as 'Employee', 
                    access_level as 'Role', 
                    health_status as 'Health',
                    CASE 
                        WHEN has_family = 1 THEN 'Yes' 
                        WHEN has_family = 'true' THEN 'Yes'
                        ELSE 'No' 
                    END as 'Family'
                FROM employees
                ORDER BY access_level, full_name";
                        title = "Employees Report";
                        break;
                }

                var result = DatabaseHelper.ExecuteQuery(query);
                ShowDataInGrid(result, title);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка генерации отчета: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowDataInGrid(DataTable data, string title)
        {
            ClearContentPanel();

            Label reportTitle = new Label();
            reportTitle.Text = title;
            reportTitle.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            reportTitle.Size = new Size(400, 40);
            reportTitle.Location = new Point(20, 20);
            contentPanel.Controls.Add(reportTitle);

            // Панель инструментов для отчета
            Panel reportToolPanel = new Panel();
            reportToolPanel.Size = new Size(950, 50);
            reportToolPanel.Location = new Point(20, 70);
            reportToolPanel.BackColor = Color.FromArgb(244, 232, 211);
            contentPanel.Controls.Add(reportToolPanel);

            // Кнопка сохранения в текстовый файл
            Button btnSaveReport = new Button();
            btnSaveReport.Text = "Сохранить отчет";
            btnSaveReport.Size = new Size(150, 30);
            btnSaveReport.Location = new Point(10, 10);
            btnSaveReport.BackColor = Color.FromArgb(103, 186, 128);
            btnSaveReport.ForeColor = Color.White;
            btnSaveReport.Click += (s, e) => SaveReportToPdf(data, title);
            reportToolPanel.Controls.Add(btnSaveReport);

            // Информация о количестве записей
            Label recordCount = new Label();
            recordCount.Text = $"Всего записей: {data.Rows.Count}";
            recordCount.Size = new Size(150, 30);
            recordCount.Location = new Point(170, 15);
            recordCount.TextAlign = ContentAlignment.MiddleLeft;
            reportToolPanel.Controls.Add(recordCount);

            DataGridView grid = new DataGridView();
            grid.Size = new Size(950, 450);
            grid.Location = new Point(20, 130);
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.DataSource = data;
            grid.ReadOnly = true;
            grid.AllowUserToAddRows = false;
            grid.RowHeadersVisible = false;

            // Красивое оформление таблицы
            grid.BackgroundColor = Color.White;
            grid.BorderStyle = BorderStyle.Fixed3D;
            grid.AlternatingRowsDefaultCellStyle.BackColor = Color.FromArgb(245, 245, 245);
            grid.DefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            grid.ColumnHeadersDefaultCellStyle.BackColor = Color.FromArgb(103, 186, 128);
            grid.ColumnHeadersDefaultCellStyle.ForeColor = Color.White;
            grid.ColumnHeadersDefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            grid.EnableHeadersVisualStyles = false;

            contentPanel.Controls.Add(grid);
        }

        private void SaveReportToPdf(DataTable data, string title)
        {
            try
            {
                SaveFileDialog saveFileDialog = new SaveFileDialog();
                saveFileDialog.Filter = "PDF файлы|*.pdf";
                saveFileDialog.Title = "Сохранить отчет в PDF";
                saveFileDialog.FileName = $"{title.Replace(" ", "_")}_{DateTime.Now:yyyyMMdd_HHmmss}.pdf";
                saveFileDialog.DefaultExt = ".pdf";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    CreatePdfReport(data, title, saveFileDialog.FileName);
                    MessageBox.Show($"PDF отчет успешно сохранен!\nФайл: {saveFileDialog.FileName}",
                                  "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка сохранения PDF: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private string GetEnglishTitle(string russianText)
        {
            var translations = new Dictionary<string, string>
    {
        {"Отчет по реализации продукции", "Product Sales Report"},
        {"Отчет по остаткам на складе", "Warehouse Stock Report"},
        {"Аналитический отчет по партнерам", "Partners Analytics Report"},
        {"Аналитический отчет по поставщикам", "Suppliers Analytics Report"},
        {"Отчет по производственным заявкам", "Production Orders Report"},
        {"Отчет по сотрудникам", "Employees Report"},
        {"Warehouse Stock Report", "Warehouse Stock Report"}
    };

            return translations.ContainsKey(russianText) ? translations[russianText] : russianText;
        }

        private void CreatePdfReport(DataTable data, string title, string filePath)
        {
            iTextSharp.text.Document document = new iTextSharp.text.Document(iTextSharp.text.PageSize.A4.Rotate(), 15, 15, 20, 20);

            try
            {
                iTextSharp.text.pdf.PdfWriter writer = iTextSharp.text.pdf.PdfWriter.GetInstance(document, new FileStream(filePath, FileMode.Create));
                document.Open();

                // Шрифты
                iTextSharp.text.Font titleFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA_BOLD, 14);
                iTextSharp.text.Font headerFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA_BOLD, 10);
                iTextSharp.text.Font normalFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA, 9);
                iTextSharp.text.Font infoFont = iTextSharp.text.FontFactory.GetFont(iTextSharp.text.FontFactory.HELVETICA_OBLIQUE, 9);

                // Заголовок
                iTextSharp.text.Paragraph mainHeader = new iTextSharp.text.Paragraph("MASTER POL INFORMATION SYSTEM", headerFont);
                mainHeader.Alignment = iTextSharp.text.Element.ALIGN_CENTER;
                mainHeader.SpacingAfter = 5;
                document.Add(mainHeader);

                // Название отчета
                string englishTitle = GetEnglishTitle(title);
                iTextSharp.text.Paragraph reportTitle = new iTextSharp.text.Paragraph(englishTitle.ToUpper(), titleFont);
                reportTitle.Alignment = iTextSharp.text.Element.ALIGN_CENTER;
                reportTitle.SpacingAfter = 8;
                document.Add(reportTitle);

                // Информация
                iTextSharp.text.Paragraph info = new iTextSharp.text.Paragraph();
                info.Add(new iTextSharp.text.Chunk($"Report Date: {DateTime.Now:dd.MM.yyyy HH:mm} | ", infoFont));
                info.Add(new iTextSharp.text.Chunk($"Total Records: {data.Rows.Count}", infoFont));
                info.SpacingAfter = 12;
                document.Add(info);

                // Создаем таблицу
                iTextSharp.text.pdf.PdfPTable table = new iTextSharp.text.pdf.PdfPTable(data.Columns.Count);
                table.WidthPercentage = 100;
                table.SpacingBefore = 8;
                table.SpacingAfter = 15;
                table.DefaultCell.Padding = 4;

                // Настройка ширины колонок для полного отображения текста
                float[] columnWidths = GetColumnWidthsForFullText(title, data.Columns.Count);
                if (columnWidths != null)
                {
                    table.SetWidths(columnWidths);
                }

                // Заголовки таблицы
                foreach (DataColumn column in data.Columns)
                {
                    string englishColumnName = GetEnglishColumnName(column.ColumnName);

                    iTextSharp.text.pdf.PdfPCell headerCell = new iTextSharp.text.pdf.PdfPCell(new iTextSharp.text.Phrase(englishColumnName, headerFont));
                    headerCell.BackgroundColor = new iTextSharp.text.BaseColor(103, 186, 128);
                    headerCell.HorizontalAlignment = iTextSharp.text.Element.ALIGN_CENTER;
                    headerCell.VerticalAlignment = iTextSharp.text.Element.ALIGN_MIDDLE;
                    headerCell.Padding = 5;
                    headerCell.BorderWidth = 0.5f;
                    headerCell.BorderColor = iTextSharp.text.BaseColor.WHITE;
                    table.AddCell(headerCell);
                }

                // Данные таблицы - БЕЗ ОБРЕЗАНИЯ ТЕКСТА
                bool alternate = false;
                foreach (DataRow row in data.Rows)
                {
                    for (int i = 0; i < data.Columns.Count; i++)
                    {
                        string value = row[i]?.ToString() ?? "";

                        // Форматируем только числовые значения, текст оставляем как есть
                        if (decimal.TryParse(value, out decimal numericValue))
                        {
                            if (data.Columns[i].ColumnName.Contains("Amount") || data.Columns[i].ColumnName.Contains("Price") || data.Columns[i].ColumnName.Contains("Sales"))
                            {
                                value = numericValue.ToString("N0");
                            }
                            else if (data.Columns[i].ColumnName.Contains("Discount"))
                            {
                                value = numericValue.ToString("N1") + "%";
                            }
                            else if (data.Columns[i].ColumnName.Contains("Rating"))
                            {
                                value = numericValue.ToString("N0");
                            }
                            else
                            {
                                value = numericValue.ToString("N0");
                            }
                        }

                        iTextSharp.text.pdf.PdfPCell cell = new iTextSharp.text.pdf.PdfPCell(new iTextSharp.text.Phrase(value, normalFont));

                        // Выравнивание
                        if (data.Columns[i].ColumnName.Contains("Quantity") ||
                            data.Columns[i].ColumnName.Contains("Amount") ||
                            data.Columns[i].ColumnName.Contains("Price") ||
                            data.Columns[i].ColumnName.Contains("Sales") ||
                            data.Columns[i].ColumnName.Contains("Rating") ||
                            data.Columns[i].ColumnName.Contains("Discount"))
                        {
                            cell.HorizontalAlignment = iTextSharp.text.Element.ALIGN_RIGHT;
                        }
                        else
                        {
                            cell.HorizontalAlignment = iTextSharp.text.Element.ALIGN_LEFT;
                        }

                        cell.VerticalAlignment = iTextSharp.text.Element.ALIGN_MIDDLE;
                        cell.Padding = 4;
                        cell.BorderWidth = 0.3f;
                        cell.BorderColor = new iTextSharp.text.BaseColor(180, 180, 180);

                        // Перенос текста в ячейках
                        cell.NoWrap = false;

                        if (alternate)
                        {
                            cell.BackgroundColor = new iTextSharp.text.BaseColor(248, 248, 248);
                        }

                        table.AddCell(cell);
                    }
                    alternate = !alternate;
                }

                document.Add(table);

                // Футер
                iTextSharp.text.Paragraph footer = new iTextSharp.text.Paragraph(
                    "Report generated automatically in Master Pol Information System",
                    infoFont);
                footer.Alignment = iTextSharp.text.Element.ALIGN_CENTER;
                document.Add(footer);
            }
            catch (Exception ex)
            {
                throw new Exception($"Error creating PDF: {ex.Message}");
            }
            finally
            {
                document.Close();
            }
        }

        private float[] GetColumnWidthsForFullText(string reportTitle, int columnCount)
        {
            if (reportTitle.Contains("Warehouse Stock"))
            {
                return new float[] { 3f, 2f, 1f, 1f, 1f, 1.5f }; // Material, Type, Qty, Unit, Min Stock, Status
            }
            else if (reportTitle.Contains("Product Sales"))
            {
                return new float[] { 4f, 1f, 1.5f, 1.5f }; // Product, Qty, Amount, Avg Discount
            }
            else if (reportTitle.Contains("Partners"))
            {
                return new float[] { 3f, 2.5f, 1f, 1.5f, 1f }; // Partner, Director, Rating, Sales Volume, Discount
            }
            else if (reportTitle.Contains("Suppliers"))
            {
                return new float[] { 3f, 1.5f, 1f, 1f }; // Supplier, INN, Materials Count, Total Stock
            }
            else if (reportTitle.Contains("Production Orders"))
            {
                return new float[] { 1f, 2f, 2.5f, 1f, 1.5f, 1.5f, 1.5f }; // ID, Partner, Product, Qty, Status, Order Date, Prod Date
            }
            else if (reportTitle.Contains("Employees"))
            {
                return new float[] { 3f, 1.5f, 2f, 1f }; // Employee, Role, Health, Family
            }

            // Равномерное распределение для остальных отчетов
            float equalWidth = 10f / columnCount;
            return Enumerable.Repeat(equalWidth, columnCount).ToArray();
        }

        // ========== РАСЧЕТ СКИДОК ==========
        private void ShowDiscountCalculation()
        {
            Label title = new Label();
            title.Text = "Расчет скидок для партнеров";
            title.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            title.Size = new Size(400, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            Label description = new Label();
            description.Text = "Система скидок:\n" +
                             "• До 10,000 руб. - 0%\n" +
                             "• От 10,000 до 50,000 руб. - 5%\n" +
                             "• От 50,000 до 300,000 руб. - 10%\n" +
                             "• Более 300,000 руб. - 15%";
            description.Size = new Size(400, 100);
            description.Location = new Point(20, 70);
            contentPanel.Controls.Add(description);

            Label lblPartner = new Label();
            lblPartner.Text = "Выберите партнера:";
            lblPartner.Size = new Size(150, 20);
            lblPartner.Location = new Point(20, 180);
            contentPanel.Controls.Add(lblPartner);

            ComboBox cmbPartners = new ComboBox();
            cmbPartners.Size = new Size(300, 25);
            cmbPartners.Location = new Point(20, 200);
            cmbPartners.DropDownStyle = ComboBoxStyle.DropDownList;
            contentPanel.Controls.Add(cmbPartners);

            Label lblResult = new Label();
            lblResult.Text = "Результат расчета:";
            lblResult.Size = new Size(200, 20);
            lblResult.Location = new Point(20, 240);
            lblResult.Visible = false;
            contentPanel.Controls.Add(lblResult);

            // Изменения здесь: увеличиваем высоту TextBox и включаем переносы
            TextBox txtResult = new TextBox();
            txtResult.Size = new Size(400, 120); // Увеличили высоту
            txtResult.Location = new Point(20, 260);
            txtResult.Multiline = true; // Включаем многострочность
            txtResult.ReadOnly = true;
            txtResult.Visible = false;
            txtResult.ScrollBars = ScrollBars.Vertical; // Добавляем скролл при необходимости
            txtResult.Font = new System.Drawing.Font("Segoe UI", 9); // Устанавливаем шрифт
            contentPanel.Controls.Add(txtResult);

            try
            {
                var query = "SELECT partner_id, company_name, total_sales_volume FROM partners";
                var partners = DatabaseHelper.ExecuteQuery(query);

                cmbPartners.DisplayMember = "company_name";
                cmbPartners.ValueMember = "partner_id";
                cmbPartners.DataSource = partners;
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка загрузки партнеров: {ex.Message}", "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }

            Button btnCalculate = new Button();
            btnCalculate.Text = "Рассчитать скидку";
            btnCalculate.Size = new Size(150, 30);
            btnCalculate.Location = new Point(20, 400);
            btnCalculate.BackColor = Color.FromArgb(103, 186, 128);
            btnCalculate.ForeColor = Color.White;
            btnCalculate.Click += (s, e) =>
            {
                if (cmbPartners.SelectedItem != null)
                {
                    var row = (cmbPartners.SelectedItem as DataRowView)?.Row;
                    if (row != null)
                    {
                        string companyName = row["company_name"].ToString();
                        decimal totalSales = Convert.ToDecimal(row["total_sales_volume"]);
                        int discount = CalculateDiscount(totalSales);
                        string discountText = CalculateDiscountText(totalSales);

                        lblResult.Visible = true;
                        txtResult.Visible = true;

                        // Изменения здесь: добавляем переносы строк
                        txtResult.Text = $"Партнер: {companyName}\r\n" +
                                       $"Общий объем продаж: {totalSales:N2} руб.\r\n" +
                                       $"Размер скидки: {discount}%\r\n" +
                                       $"\r\n{discountText}"; // Добавляем пустую строку для разделения
                    }
                }
            };
            contentPanel.Controls.Add(btnCalculate);
        }

        private int CalculateDiscount(decimal totalSales)
        {
            if (totalSales < 10000) return 0;
            if (totalSales < 50000) return 5;
            if (totalSales < 300000) return 10;
            return 15;
        }

        private string CalculateDiscountText(decimal totalSales)
        {
            if (totalSales < 10000)
                return $"До скидки 5% осталось: {10000 - totalSales:N2} руб.";
            if (totalSales < 50000)
                return $"До скидки 10% осталось: {50000 - totalSales:N2} руб.";
            if (totalSales < 300000)
                return $"До скидки 15% осталось: {300000 - totalSales:N2} руб.";
            return "Достигнут максимальный уровень скидки";
        }

        // ========== ИМПОРТ/ЭКСПОРТ ==========
        private void ShowImportExport()
        {
            if (!CurrentUser.IsAdmin)
            {
                MessageBox.Show("Доступ запрещен. Только для администраторов.", "Ошибка",
                              MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            Label title = new Label();
            title.Text = "Импорт/Экспорт данных (CSV)";
            title.Font = new System.Drawing.Font("Segoe UI", 16, FontStyle.Bold);
            title.Size = new Size(350, 40);
            title.Location = new Point(20, 20);
            contentPanel.Controls.Add(title);

            // Экспорт
            Button btnExport = new Button();
            btnExport.Text = "Экспорт в CSV";
            btnExport.Size = new Size(200, 40);
            btnExport.Location = new Point(20, 80);
            btnExport.BackColor = Color.FromArgb(103, 186, 128);
            btnExport.ForeColor = Color.White;
            btnExport.Click += (s, e) => ExportToCSV();
            contentPanel.Controls.Add(btnExport);

            // Импорт
            Button btnImport = new Button();
            btnImport.Text = "Импорт из CSV";
            btnImport.Size = new Size(200, 40);
            btnImport.Location = new Point(20, 140);
            btnImport.BackColor = Color.FromArgb(65, 105, 225);
            btnImport.ForeColor = Color.White;
            btnImport.Click += (s, e) => ImportFromCSV();
            contentPanel.Controls.Add(btnImport);
        }

        private void ExportToCSV()
        {
            try
            {
                SaveFileDialog saveFileDialog = new SaveFileDialog();
                saveFileDialog.Filter = "CSV файлы|*.csv";
                saveFileDialog.Title = "Экспорт данных в CSV";
                saveFileDialog.FileName = $"MasterPol_Export_{DateTime.Now:yyyyMMdd_HHmmss}.csv";

                if (saveFileDialog.ShowDialog() == DialogResult.OK)
                {
                    using (var writer = new StreamWriter(saveFileDialog.FileName, false, System.Text.Encoding.UTF8))
                    {
                        // Добавляем заголовок файла
                        writer.WriteLine($"# Экспорт данных MasterPol от {DateTime.Now:dd.MM.yyyy HH:mm}");
                        writer.WriteLine($"# Сгенерировано пользователем: {CurrentUser.FullName}");
                        writer.WriteLine();

                        // Таблицы для экспорта
                        var exportTables = new[]
                        {
                    new { Table = "partners", Name = "ПАРТНЕРЫ", Columns = new[] { "partner_id", "company_name", "inn", "legal_address", "contact_info", "director_name", "rating", "total_sales_volume" } },
                    new { Table = "products", Name = "ПРОДУКЦИЯ", Columns = new[] { "product_id", "article", "product_type", "name", "description", "price", "package_size", "weight_without_package", "weight_with_package", "cost_price", "workshop_number" } },
                    new { Table = "materials", Name = "МАТЕРИАЛЫ", Columns = new[] { "material_id", "material_type", "name", "supplier_id", "package_quantity", "unit", "description", "price", "stock_quantity", "min_quantity" } },
                    new { Table = "suppliers", Name = "ПОСТАВЩИКИ", Columns = new[] { "supplier_id", "company_name", "inn", "contact_info" } },
                    new { Table = "employees", Name = "СОТРУДНИКИ", Columns = new[] { "employee_id", "full_name", "birth_date", "passport_data", "bank_details", "has_family", "health_status", "access_level", "login" } }
                };

                        foreach (var tableInfo in exportTables)
                        {
                            writer.WriteLine($"# ТАБЛИЦА: {tableInfo.Name}");

                            // Получаем данные
                            var query = $"SELECT {string.Join(", ", tableInfo.Columns)} FROM {tableInfo.Table}";
                            var data = DatabaseHelper.ExecuteQuery(query);

                            if (data.Rows.Count > 0)
                            {
                                // Русские заголовки
                                var russianHeaders = tableInfo.Columns.Select(col => GetRussianColumnName(col));
                                writer.WriteLine(string.Join(";", russianHeaders));

                                // Данные
                                foreach (DataRow row in data.Rows)
                                {
                                    var values = tableInfo.Columns.Select(col =>
                                    {
                                        var value = row[col];
                                        if (value == DBNull.Value) return "";
                                        return $"\"{value.ToString().Replace("\"", "\"\"")}\"";
                                    });
                                    writer.WriteLine(string.Join(";", values));
                                }
                            }
                            else
                            {
                                writer.WriteLine("# Нет данных");
                            }

                            writer.WriteLine(); // Разделитель между таблицами
                            writer.WriteLine();
                        }
                    }

                    MessageBox.Show($"Данные успешно экспортированы!\nФайл: {saveFileDialog.FileName}",
                                  "Успех", MessageBoxButtons.OK, MessageBoxIcon.Information);

                    // Открываем файл
                    try
                    {
                        System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo
                        {
                            FileName = saveFileDialog.FileName,
                            UseShellExecute = true
                        });
                    }
                    catch (Exception openEx)
                    {
                        MessageBox.Show($"Файл сохранен, но не удалось открыть его: {openEx.Message}",
                                      "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка экспорта: {ex.Message}", "Ошибка",
                              MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ImportFromCSV()
        {
            try
            {
                OpenFileDialog openFileDialog = new OpenFileDialog();
                openFileDialog.Filter = "CSV файлы|*.csv";
                openFileDialog.Title = "Импорт данных из CSV";

                if (openFileDialog.ShowDialog() == DialogResult.OK)
                {
                    // Показываем форму выбора таблицы для импорта
                    ShowImportTableSelection(openFileDialog.FileName);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка импорта: {ex.Message}", "Ошибка",
                              MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowImportTableSelection(string filePath)
        {
            Form importForm = new Form();
            importForm.Text = "Импорт данных из CSV";
            importForm.Size = new Size(400, 300);
            importForm.StartPosition = FormStartPosition.CenterParent;
            importForm.BackColor = Color.White;

            Label lblInfo = new Label();
            lblInfo.Text = "Выберите таблицу для импорта:";
            lblInfo.Size = new Size(350, 30);
            lblInfo.Location = new Point(20, 20);
            lblInfo.Font = new System.Drawing.Font("Segoe UI", 10, FontStyle.Bold);
            importForm.Controls.Add(lblInfo);

            ComboBox cmbTables = new ComboBox();
            cmbTables.Size = new Size(350, 25);
            cmbTables.Location = new Point(20, 60);
            cmbTables.DropDownStyle = ComboBoxStyle.DropDownList;

            // Доступные таблицы для импорта
            var availableTables = new[]
            {
        new { Value = "partners", Text = "Партнеры" },
        new { Value = "products", Text = "Продукция" },
        new { Value = "materials", Text = "Материалы" },
        new { Value = "suppliers", Text = "Поставщики" },
        new { Value = "employees", Text = "Сотрудники" }
    };

            cmbTables.DisplayMember = "Text";
            cmbTables.ValueMember = "Value";
            cmbTables.DataSource = availableTables;
            importForm.Controls.Add(cmbTables);

            // Превью данных
            Label lblPreview = new Label();
            lblPreview.Text = "Предпросмотр данных:";
            lblPreview.Size = new Size(350, 25);
            lblPreview.Location = new Point(20, 100);
            importForm.Controls.Add(lblPreview);

            TextBox txtPreview = new TextBox();
            txtPreview.Multiline = true;
            txtPreview.Size = new Size(350, 80);
            txtPreview.Location = new Point(20, 125);
            txtPreview.ScrollBars = ScrollBars.Vertical;
            txtPreview.ReadOnly = true;
            importForm.Controls.Add(txtPreview);

            // Загружаем превью
            try
            {
                var previewLines = File.ReadLines(filePath).Take(10).ToArray();
                txtPreview.Text = string.Join(Environment.NewLine, previewLines);
            }
            catch (Exception ex)
            {
                txtPreview.Text = $"Ошибка чтения файла: {ex.Message}";
            }

            Button btnImport = new Button();
            btnImport.Text = "Импортировать";
            btnImport.Size = new Size(120, 35);
            btnImport.Location = new Point(120, 220);
            btnImport.BackColor = Color.FromArgb(103, 186, 128);
            btnImport.ForeColor = Color.White;
            btnImport.Click += (s, e) =>
            {
                string tableName = cmbTables.SelectedValue.ToString();
                ImportCSVData(filePath, tableName);
                importForm.Close();
            };
            importForm.Controls.Add(btnImport);

            Button btnCancel = new Button();
            btnCancel.Text = "Отмена";
            btnCancel.Size = new Size(120, 35);
            btnCancel.Location = new Point(250, 220);
            btnCancel.BackColor = Color.LightCoral;
            btnCancel.ForeColor = Color.White;
            btnCancel.Click += (s, e) => importForm.Close();
            importForm.Controls.Add(btnCancel);

            importForm.ShowDialog();
        }

        private void ImportCSVData(string filePath, string tableName)
        {
            try
            {
                var lines = File.ReadAllLines(filePath, System.Text.Encoding.UTF8)
                               .Where(line => !string.IsNullOrWhiteSpace(line) && !line.TrimStart().StartsWith("#"))
                               .ToArray();

                if (lines.Length < 2) // Нужны хотя бы заголовки и одна строка данных
                {
                    MessageBox.Show("В файле недостаточно данных для импорта", "Ошибка",
                                  MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var headers = ParseCSVLine(lines[0]);
                var dataLines = lines.Skip(1).Where(line => !line.TrimStart().StartsWith("#")).ToArray();

                int importedCount = 0;
                int errorCount = 0;

                using (var connection = DatabaseHelper.GetConnection())
                {
                    connection.Open();

                    foreach (var line in dataLines)
                    {
                        try
                        {
                            var values = ParseCSVLine(line);
                            if (values.Length != headers.Length) continue;

                            var columnMappings = GetColumnMappings(tableName, headers);

                            // Строим SQL запрос
                            var columns = string.Join(", ", columnMappings.Select(m => m.DbColumn));
                            var parameters = string.Join(", ", columnMappings.Select(m => $"@{m.DbColumn}"));

                            var query = $"INSERT INTO {tableName} ({columns}) VALUES ({parameters})";

                            using (var command = new SqlCommand(query, connection))
                            {
                                for (int i = 0; i < columnMappings.Length; i++)
                                {
                                    if (i < values.Length)
                                    {
                                        command.Parameters.AddWithValue($"@{columnMappings[i].DbColumn}", values[i]);
                                    }
                                }

                                command.ExecuteNonQuery();
                                importedCount++;
                            }
                        }
                        catch (Exception ex)
                        {
                            errorCount++;
                            System.Diagnostics.Debug.WriteLine($"Ошибка импорта строки: {ex.Message}");
                        }
                    }
                }

                string message = $"Импорт завершен!\nУспешно: {importedCount} записей";
                if (errorCount > 0)
                {
                    message += $"\nС ошибками: {errorCount} записей";
                }

                MessageBox.Show(message, "Результат импорта",
                              MessageBoxButtons.OK, MessageBoxIcon.Information);

                // Обновляем данные в интерфейсе
                RefreshCurrentView();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка импорта данных: {ex.Message}", "Ошибка",
                              MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private string[] ParseCSVLine(string line)
        {
            var result = new List<string>();
            var inQuotes = false;
            var currentField = new StringBuilder();

            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];

                if (c == '"')
                {
                    inQuotes = !inQuotes;
                }
                else if (c == ';' && !inQuotes)
                {
                    result.Add(currentField.ToString());
                    currentField.Clear();
                }
                else
                {
                    currentField.Append(c);
                }
            }

            result.Add(currentField.ToString());
            return result.ToArray();
        }

        private ColumnMapping[] GetColumnMappings(string tableName, string[] csvHeaders)
        {
            // Маппинг русских названий на английские имена колонок
            var reverseTranslations = new Dictionary<string, string>
    {
        {"ID", "partner_id"}, {"Название компании", "company_name"}, {"ИНН", "inn"},
        {"Юридический адрес", "legal_address"}, {"Контакты", "contact_info"},
        {"Директор", "director_name"}, {"Рейтинг", "rating"},
        {"Объем продаж", "total_sales_volume"}, {"Дата создания", "created_at"},
        {"Артикул", "article"}, {"Тип продукции", "product_type"},
        {"Название", "name"}, {"Описание", "description"}, {"Цена", "price"},
        {"Размер упаковки", "package_size"}, {"Вес без упаковки", "weight_without_package"},
        {"Вес с упаковкой", "weight_with_package"}, {"Себестоимость", "cost_price"},
        {"Номер цеха", "workshop_number"}, {"Тип материала", "material_type"},
        {"ID поставщика", "supplier_id"}, {"Количество в упаковке", "package_quantity"},
        {"Единица измерения", "unit"}, {"Количество на складе", "stock_quantity"},
        {"Минимальное количество", "min_quantity"}, {"ФИО", "full_name"},
        {"Дата рождения", "birth_date"}, {"Паспортные данные", "passport_data"},
        {"Банковские реквизиты", "bank_details"}, {"Наличие семьи", "has_family"},
        {"Состояние здоровья", "health_status"}, {"Уровень доступа", "access_level"},
        {"Логин", "login"}
    };

            var mappings = new List<ColumnMapping>();

            foreach (var header in csvHeaders)
            {
                if (reverseTranslations.ContainsKey(header))
                {
                    mappings.Add(new ColumnMapping
                    {
                        CsvHeader = header,
                        DbColumn = reverseTranslations[header]
                    });
                }
            }

            return mappings.ToArray();
        }

        private void RefreshCurrentView()
        {
            // Обновляем текущее отображение данных
            string currentForm = GetCurrentFormType();
            switch (currentForm)
            {
                case "Партнеры": LoadPartnersData(); break;
                case "Продукция": LoadProductsData(); break;
                case "Материалы": LoadMaterials(); break;
                case "Поставщики": LoadSuppliers(); break;
                case "Сотрудники": LoadEmployeesData(); break;
            }
        }

        // Вспомогательный класс для маппинга колонок
        private class ColumnMapping
        {
            public string CsvHeader { get; set; }
            public string DbColumn { get; set; }
        }

        private string GetEnglishColumnName(string russianName)
        {
            var translations = new Dictionary<string, string>
    {
        {"ID", "partner_id"}, {"Название компании", "company_name"}, {"ИНН", "inn"},
        {"Юридический адрес", "legal_address"}, {"Контакты", "contact_info"},
        {"Директор", "director_name"}, {"Рейтинг", "rating"},
        {"Объем продаж", "total_sales_volume"}, {"Дата создания", "created_at"},
        {"Артикул", "article"}, {"Тип продукции", "product_type"},
        {"Название", "name"}, {"Описание", "description"}, {"Цена", "price"},
        {"Размер упаковки", "package_size"}, {"Вес без упаковки", "weight_without_package"},
        {"Вес с упаковкой", "weight_with_package"}, {"Стандартный номер", "standard_number"},
        {"Время производства", "production_time"}, {"Себестоимость", "cost_price"},
        {"Номер цеха", "workshop_number"}, {"Количество рабочих", "workers_count"},
        {"Тип материала", "material_type"}, {"ID поставщика", "supplier_id"},
        {"Количество в упаковке", "package_quantity"}, {"Единица измерения", "unit"},
        {"Количество на складе", "stock_quantity"}, {"Минимальное количество", "min_quantity"},
        {"ФИО", "full_name"}, {"Дата рождения", "birth_date"},
        {"Паспортные данные", "passport_data"}, {"Банковские реквизиты", "bank_details"},
        {"Наличие семьи", "has_family"}, {"Состояние здоровья", "health_status"},
        {"Уровень доступа", "access_level"}, {"Логин", "login"}, {"Хеш пароля", "password_hash"},
        {"ID заявки", "order_id"}, {"Партнер", "partner_id"}, {"Продукция", "product_id"},
        {"Сотрудник", "employee_id"}, {"Дата заявки", "order_date"},
        {"Дата производства", "production_date"}, {"Количество", "quantity"},
        {"Статус", "status"}, {"Приоритет", "priority"},
        {"ID продажи", "sale_id"}, {"Дата продажи", "sale_date"}, {"Сумма", "amount"},
        {"Скидка %", "discount_percent"}, {"Поставщик", "company_name"}
    };

            return translations.ContainsKey(russianName) ? translations[russianName] : russianName;
        }

        // ========== ВСПОМОГАТЕЛЬНЫЕ МЕТОДЫ ==========
        private TextBox CreateLabeledTextBox(Form form, string labelText, int x, int y, string defaultValue)
        {
            Label label = new Label();
            label.Text = labelText;
            label.Size = new Size(200, 20);
            label.Location = new Point(x, y);
            form.Controls.Add(label);

            TextBox textBox = new TextBox();
            textBox.Size = new Size(300, 25);
            textBox.Location = new Point(x, y + 25);
            textBox.Text = defaultValue;
            form.Controls.Add(textBox);

            return textBox;
        }

        private NumericUpDown CreateLabeledNumeric(Form form, string labelText, int x, int y, int defaultValue, int min, int max)
        {
            Label label = new Label();
            label.Text = labelText;
            label.Size = new Size(200, 20);
            label.Location = new Point(x, y);
            form.Controls.Add(label);

            NumericUpDown numeric = new NumericUpDown();
            numeric.Size = new Size(200, 25);
            numeric.Location = new Point(x, y + 25);
            numeric.Value = defaultValue;
            numeric.Minimum = min;
            numeric.Maximum = max;
            numeric.DecimalPlaces = 2;
            form.Controls.Add(numeric);

            return numeric;
        }

        private NumericUpDown CreateLabeledIntegerNumeric(Form form, string labelText, int x, int y, int defaultValue, int min, int max)
        {
            Label label = new Label();
            label.Text = labelText;
            label.Size = new Size(200, 20);
            label.Location = new Point(x, y);
            form.Controls.Add(label);

            NumericUpDown numeric = new NumericUpDown();
            numeric.Size = new Size(200, 25);
            numeric.Location = new Point(x, y + 25);
            numeric.Value = defaultValue;
            numeric.Minimum = min;
            numeric.Maximum = max;
            numeric.DecimalPlaces = 0;
            numeric.Increment = 1;
            form.Controls.Add(numeric);

            return numeric;
        }

        private DateTimePicker CreateLabeledDateTimePicker(Form form, string labelText, int x, int y)
        {
            Label label = new Label();
            label.Text = labelText;
            label.Size = new Size(200, 20);
            label.Location = new Point(x, y);
            form.Controls.Add(label);

            DateTimePicker dateTimePicker = new DateTimePicker();
            dateTimePicker.Size = new Size(200, 25);
            dateTimePicker.Location = new Point(x, y + 25);
            dateTimePicker.Format = DateTimePickerFormat.Short;
            form.Controls.Add(dateTimePicker);

            return dateTimePicker;
        }

        private CheckBox CreateLabeledCheckBox(Form form, string labelText, int x, int y)
        {
            CheckBox checkBox = new CheckBox();
            checkBox.Text = labelText;
            checkBox.Size = new Size(200, 25);
            checkBox.Location = new Point(x, y);
            form.Controls.Add(checkBox);

            return checkBox;
        }

        private ComboBox CreateLabeledComboBox(Form form, string labelText, int x, int y, string[] items)
        {
            Label label = new Label();
            label.Text = labelText;
            label.Size = new Size(200, 20);
            label.Location = new Point(x, y);
            form.Controls.Add(label);

            ComboBox comboBox = new ComboBox();
            comboBox.Size = new Size(200, 25);
            comboBox.Location = new Point(x, y + 25);
            comboBox.DropDownStyle = ComboBoxStyle.DropDownList;
            comboBox.Items.AddRange(items);
            if (items.Length > 0) comboBox.SelectedIndex = 0;
            form.Controls.Add(comboBox);

            return comboBox;
        }

        private void ConfigureDataGridViewWithScroll()
        {
            if (currentDataGridView != null)
            {
                currentDataGridView.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
                currentDataGridView.ReadOnly = true;
                currentDataGridView.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
                currentDataGridView.ScrollBars = ScrollBars.Both;
                currentDataGridView.AllowUserToResizeColumns = true;
                currentDataGridView.AllowUserToResizeRows = true;
                currentDataGridView.DefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 8); // Меньший шрифт
                currentDataGridView.ColumnHeadersDefaultCellStyle.Font = new System.Drawing.Font("Segoe UI", 9, System.Drawing.FontStyle.Bold);

                // Настройка ширины столбцов
                foreach (DataGridViewColumn column in currentDataGridView.Columns)
                {
                    column.MinimumWidth = 60;

                    // Автоматическая настройка ширины по содержанию
                    if (column.Name.Contains("ID") || column.Name.Contains("Qty") || column.Name.Contains("Rating"))
                    {
                        column.Width = 70;
                    }
                    else if (column.Name.Contains("Date") || column.Name.Contains("Amount") || column.Name.Contains("Discount"))
                    {
                        column.Width = 90;
                    }
                    else if (column.Name.Contains("Status") || column.Name.Contains("Priority") || column.Name.Contains("Role"))
                    {
                        column.Width = 100;
                    }
                    else
                    {
                        column.Width = 120;
                    }

                    // Выравнивание
                    if (column.Name.Contains("Qty") || column.Name.Contains("Amount") || column.Name.Contains("Price"))
                    {
                        column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
                    }
                    else
                    {
                        column.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft;
                    }
                }
            }
        }

        private void ShowUpdateFormForSelectedRow()
        {
            if (currentDataGridView == null || currentDataGridView.SelectedRows.Count == 0)
            {
                MessageBox.Show("Выберите строку для редактирования", "Информация",
                               MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            // Проверка прав доступа
            if (!CurrentUser.IsAdmin)
            {
                MessageBox.Show("У вас нет прав для редактирования записей", "Ошибка",
                               MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            var selectedRow = currentDataGridView.SelectedRows[0];
            string currentForm = GetCurrentFormType();

            switch (currentForm)
            {
                case "Партнеры":
                    int partnerId = Convert.ToInt32(selectedRow.Cells["partner_id"].Value);
                    ShowPartnerForm(partnerId);
                    break;
                case "Продукция":
                    int productId = Convert.ToInt32(selectedRow.Cells["product_id"].Value);
                    ShowProductForm(productId);
                    break;
                case "Материалы":
                    int materialId = Convert.ToInt32(selectedRow.Cells["material_id"].Value);
                    ShowMaterialForm(materialId);
                    break;
                case "Поставщики":
                    int supplierId = Convert.ToInt32(selectedRow.Cells["supplier_id"].Value);
                    ShowSupplierForm(supplierId);
                    break;
                case "Сотрудники":
                    int employeeId = Convert.ToInt32(selectedRow.Cells["employee_id"].Value);
                    ShowEmployeeForm(employeeId);
                    break;
                case "Производственные заявки":
                    int orderId = Convert.ToInt32(selectedRow.Cells["order_id"].Value);
                    ShowProductionOrderForm(orderId);
                    break;
                case "История продаж":
                    int saleId = Convert.ToInt32(selectedRow.Cells["sale_id"].Value);
                    ShowSaleForm(saleId);
                    break;
                default:
                    MessageBox.Show("Редактирование для этого типа данных не реализовано",
                                  "Информация", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    break;
            }
        }

        private string GetCurrentFormType()
        {
            // Определяем текущую открытую форму по заголовкам или другим элементам
            foreach (Control control in contentPanel.Controls)
            {
                if (control is Label label && label.Font.Bold)
                {
                    string labelText = label.Text;
                    if (labelText.Contains("Партнеры")) return "Партнеры";
                    if (labelText.Contains("Продукция")) return "Продукция";
                    if (labelText.Contains("Материалы")) return "Материалы";
                    if (labelText.Contains("Поставщики")) return "Поставщики";
                    if (labelText.Contains("Сотрудники")) return "Сотрудники";
                    if (labelText.Contains("Производственные заявки")) return "Производственные заявки";
                    if (labelText.Contains("История продаж")) return "История продаж";
                    if (labelText.Contains("Отчеты")) return "Отчеты";
                    if (labelText.Contains("Расчет скидок")) return "Расчет скидок";
                }
            }
            return "Неизвестно";
        }
    }
}