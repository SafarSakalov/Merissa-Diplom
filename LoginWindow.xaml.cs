using System;
using System.Windows;

namespace Merissa
{
    public partial class LoginWindow : Window
    {
        private class UserInfo
        {
            public string Login { get; set; }
            public string Password { get; set; }
            public string FullName { get; set; }
            public string Role { get; set; }
        }

        private UserInfo[] users = new UserInfo[]
        {
            new UserInfo { Login = "admin", Password = "admin", FullName = "Администратор системы", Role = "Admin" },
            new UserInfo { Login = "engineer", Password = "engineer", FullName = "Хацуков Асланбек Муратович", Role = "Engineer" },
            new UserInfo { Login = "manager", Password = "manager", FullName = "Шогенова Фатима Заурбековна", Role = "Manager" },
            new UserInfo { Login = "viewer", Password = "viewer", FullName = "Петров Петр Петрович", Role = "Viewer" }
        };

        public LoginWindow()
        {
            InitializeComponent();
            txtLogin.Focus();
        }

        private void BtnLogin_Click(object sender, RoutedEventArgs e)
        {
            string login = txtLogin.Text.Trim();
            string password = txtPassword.Password;

            if (string.IsNullOrEmpty(login) || string.IsNullOrEmpty(password))
            {
                MessageBox.Show("Введите логин и пароль!", "Ошибка авторизации",
                                MessageBoxButton.OK, MessageBoxImage.Warning);
                txtLogin.Focus();
                return;
            }

            UserInfo foundUser = null;
            foreach (var user in users)
            {
                if (user.Login == login && user.Password == password)
                {
                    foundUser = user;
                    break;
                }
            }

            if (foundUser != null)
            {
                // Проверка блокировки (если есть такая функциональность)
                // Здесь можно добавить проверку is_active

                var user = new Users
                {
                    user_id = 1,
                    login = foundUser.Login,
                    password_hash = foundUser.Password,
                    full_name = foundUser.FullName,
                    role = foundUser.Role,
                    is_active = true,
                    created_date = DateTime.Now
                };

                MessageBox.Show($"Добро пожаловать, {foundUser.FullName}!\nВаша роль: {foundUser.Role}",
                                "Авторизация успешна", MessageBoxButton.OK, MessageBoxImage.Information);

                var mainWindow = new MainWindow(user);
                mainWindow.Show();
                Close();
            }
            else
            {
                MessageBox.Show("Неверный логин или пароль!\nПопробуйте ещё раз.", "Ошибка авторизации",
                                MessageBoxButton.OK, MessageBoxImage.Error);
                txtPassword.Clear();
                txtPassword.Focus();
            }
        }

        private void ShowError(string message)
        {
            lblError.Text = $"❌ {message}";
            lblError.Visibility = Visibility.Visible;
        }
    }
}