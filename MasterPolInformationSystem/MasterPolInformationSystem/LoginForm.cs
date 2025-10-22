using System;
using System.Drawing;
using System.Data.SqlClient;
using System.Windows.Forms;
using System.IO;

namespace MasterPolInformationSystem
{
    public partial class LoginForm : Form
    {
        public LoginForm()
        {
            InitializeComponent();
            CreateLoginForm();
        }

        private void CreateLoginForm()
        {
            this.Text = "Авторизация - Мастер Пол";
            this.Size = new Size(360, 340); // Увеличили высоту для кнопки выхода
            this.StartPosition = FormStartPosition.CenterScreen;
            this.BackColor = Color.White;
            this.Font = new System.Drawing.Font("Segoe UI", 10);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;

            // ЛОГОТИП из Resources.resx
            PictureBox logo = new PictureBox();
            logo.Name = "logo";

            try
            {
                // Используем изображение из ресурсов
                if (Properties.Resources.logo != null)
                {
                    logo.Image = Properties.Resources.logo;
                }
                else
                {
                    // Если изображение не найдено в ресурсах, создаем текстовый логотип
                    CreateTextLogo(logo);
                }
            }
            catch (Exception)
            {
                // Если возникла ошибка, создаем текстовый логотип
                CreateTextLogo(logo);
            }

            logo.SizeMode = PictureBoxSizeMode.Zoom;
            logo.Size = new Size(150, 100);
            logo.Location = new Point(125, 20);
            this.Controls.Add(logo);

            // Заголовок
            Label lblTitle = new Label();
            lblTitle.Text = "Вход в систему";
            lblTitle.Font = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
            lblTitle.ForeColor = Color.FromArgb(103, 186, 128);
            lblTitle.Size = new Size(200, 40);
            lblTitle.Location = new Point(100, 130);
            lblTitle.TextAlign = ContentAlignment.MiddleCenter;
            this.Controls.Add(lblTitle);

            // Поле логина
            Label lblLogin = new Label();
            lblLogin.Text = "Логин:";
            lblLogin.Size = new Size(80, 25);
            lblLogin.Location = new Point(50, 190);
            this.Controls.Add(lblLogin);

            PlaceholderTextBox txtLogin = new PlaceholderTextBox();
            txtLogin.Name = "txtLogin";
            txtLogin.Size = new Size(300, 30);
            txtLogin.Location = new Point(50, 215);
            txtLogin.PlaceholderText = "Введите логин";
            txtLogin.PlaceholderColor = Color.Gray;
            txtLogin.ForeColor = Color.Black;
            txtLogin.BackColor = Color.FromArgb(244, 232, 210);
            txtLogin.BorderStyle = BorderStyle.FixedSingle;
            this.Controls.Add(txtLogin);

            // Поле пароля
            Label lblPassword = new Label();
            lblPassword.Text = "Пароль:";
            lblPassword.Size = new Size(80, 25);
            lblPassword.Location = new Point(50, 260);
            this.Controls.Add(lblPassword);

            PlaceholderTextBox txtPassword = new PlaceholderTextBox();
            txtPassword.Name = "txtPassword";
            txtPassword.Size = new Size(300, 30);
            txtPassword.Location = new Point(50, 285);
            txtPassword.PlaceholderText = "Введите пароль";
            txtPassword.PlaceholderColor = Color.Gray;
            txtPassword.ForeColor = Color.Black;
            txtPassword.BackColor = Color.FromArgb(244, 232, 210);
            txtPassword.BorderStyle = BorderStyle.FixedSingle;
            txtPassword.UseSystemPasswordChar = true;
            this.Controls.Add(txtPassword);

            // Кнопка входа
            Button btnLogin = new Button();
            btnLogin.Text = "Войти";
            btnLogin.Size = new Size(120, 35);
            btnLogin.Location = new Point(70, 340);
            btnLogin.BackColor = Color.FromArgb(103, 186, 128);
            btnLogin.ForeColor = Color.White;
            btnLogin.FlatStyle = FlatStyle.Flat;
            btnLogin.Font = new System.Drawing.Font("Segoe UI", 10, System.Drawing.FontStyle.Bold);
            btnLogin.Click += BtnLogin_Click;
            this.Controls.Add(btnLogin);

            // Кнопка выхода из системы
            Button btnExit = new Button();
            btnExit.Text = "Выход";
            btnExit.Size = new Size(120, 35);
            btnExit.Location = new Point(210, 340);
            btnExit.BackColor = Color.FromArgb(220, 53, 69);
            btnExit.ForeColor = Color.White;
            btnExit.FlatStyle = FlatStyle.Flat;
            btnExit.Font = new System.Drawing.Font("Segoe UI", 10, System.Drawing.FontStyle.Bold);
            btnExit.Click += BtnExit_Click;
            this.Controls.Add(btnExit);

            // Обработка нажатия Enter
            txtLogin.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                    txtPassword.Focus();
            };

            txtPassword.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                    BtnLogin_Click(btnLogin, EventArgs.Empty);
            };

            // Обработка нажатия Escape для выхода
            this.KeyPreview = true;
            this.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape)
                    BtnExit_Click(btnExit, EventArgs.Empty);
            };

            this.Load += (s, e) => txtLogin.Focus();
        }

        private void CreateTextLogo(PictureBox logo)
        {
            logo.Size = new Size(150, 100);
            logo.BackColor = Color.FromArgb(103, 186, 128);
            logo.Paint += (s, e) =>
            {
                e.Graphics.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

                e.Graphics.FillRectangle(new SolidBrush(Color.FromArgb(103, 186, 128)),
                                       new Rectangle(0, 0, logo.Width, logo.Height));

                StringFormat format = new StringFormat();
                format.Alignment = StringAlignment.Center;
                format.LineAlignment = StringAlignment.Center;

                Font mainFont = new System.Drawing.Font("Segoe UI", 16, System.Drawing.FontStyle.Bold);
                e.Graphics.DrawString("MASTER", mainFont, Brushes.White,
                                    new RectangleF(0, 20, logo.Width, 30), format);

                Font subFont = new System.Drawing.Font("Segoe UI", 12, System.Drawing.FontStyle.Regular);
                e.Graphics.DrawString("POL", subFont, Brushes.White,
                                    new RectangleF(0, 50, logo.Width, 30), format);
            };
        }

        private void BtnLogin_Click(object sender, EventArgs e)
        {
            string login = "";
            string password = "";

            foreach (Control control in this.Controls)
            {
                if (control is PlaceholderTextBox textBox)
                {
                    if (textBox.Name == "txtLogin")
                        login = textBox.GetRealText().Trim();
                    else if (textBox.Name == "txtPassword")
                        password = textBox.GetRealText();
                }
            }

            if (string.IsNullOrEmpty(login) || string.IsNullOrEmpty(password))
            {
                MessageBox.Show("Введите логин и пароль", "Ошибка",
                              MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            try
            {
                using (var connection = DatabaseHelper.GetConnection())
                {
                    connection.Open();
                    var command = new SqlCommand(
                        "SELECT employee_id, full_name, access_level FROM employees WHERE login = @login AND password_hash = @password",
                        connection);
                    command.Parameters.AddWithValue("@login", login);
                    command.Parameters.AddWithValue("@password", password);

                    using (var reader = command.ExecuteReader())
                    {
                        if (reader.Read())
                        {
                            CurrentUser.EmployeeId = reader.GetInt32(0);
                            CurrentUser.FullName = reader.GetString(1);
                            CurrentUser.AccessLevel = reader.GetString(2);

                            Form1 mainForm = new Form1();
                            mainForm.Show();
                            this.Hide();
                        }
                        else
                        {
                            MessageBox.Show("Неверный логин или пароль", "Ошибка",
                                          MessageBoxButtons.OK, MessageBoxIcon.Error);
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Ошибка подключения: {ex.Message}",
                              "Ошибка", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void BtnExit_Click(object sender, EventArgs e)
        {
            DialogResult result = MessageBox.Show(
                "Вы уверены, что хотите выйти из системы?",
                "Подтверждение выхода",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2);

            if (result == DialogResult.Yes)
            {
                Application.Exit();
            }
        }
    }
}