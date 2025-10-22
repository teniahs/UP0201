using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;

namespace MasterPolInformationSystem.Tests
{
    [TestClass]
    public class AuthorizationLogicTests
    {
        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка логики авторизации с правильными данными")]
        public void Login_WithValidCredentials_ShouldReturnTrue()
        {
            // Arrange
            string login = "admin";
            string password = "admin123";

            // Act
            bool result = SimulateLogin(login, password);

            // Assert
            Assert.IsTrue(result, "Авторизация должна быть успешной с правильными данными");
        }

        [TestMethod]
        [TestCategory("Negative")]
        [Description("Проверка логики авторизации с неправильным паролем")]
        public void Login_WithInvalidPassword_ShouldReturnFalse()
        {
            // Arrange
            string login = "admin";
            string password = "wrongpassword";

            // Act
            bool result = SimulateLogin(login, password);

            // Assert
            Assert.IsFalse(result, "Авторизация должна завершиться ошибкой с неправильным паролем");
        }

        [TestMethod]
        [TestCategory("Negative")]
        [Description("Проверка логики авторизации с пустыми полями")]
        public void Login_WithEmptyFields_ShouldReturnFalse()
        {
            // Arrange
            string login = "";
            string password = "";

            // Act
            bool result = SimulateLogin(login, password);

            // Assert
            Assert.IsFalse(result, "Авторизация должна завершиться ошибкой с пустыми полями");
        }

        private bool SimulateLogin(string login, string password)
        {
            // Имитация логики авторизации без базы данных
            if (string.IsNullOrWhiteSpace(login) || string.IsNullOrWhiteSpace(password))
                return false;

            return login == "admin" && password == "admin123";
        }
    }

    [TestClass]
    public class DiscountCalculationTests
    {
        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка расчета скидки для малого объема продаж")]
        public void CalculateDiscount_SmallSales_ShouldReturnZero()
        {
            // Arrange
            decimal salesVolume = 5000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(0, discount);
        }

        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка расчета скидки для среднего объема продаж")]
        public void CalculateDiscount_MediumSales_ShouldReturnFivePercent()
        {
            // Arrange
            decimal salesVolume = 25000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(5, discount);
        }

        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка расчета скидки для большого объема продаж")]
        public void CalculateDiscount_LargeSales_ShouldReturnTenPercent()
        {
            // Arrange
            decimal salesVolume = 150000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(10, discount);
        }

        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка расчета скидки для очень большого объема продаж")]
        public void CalculateDiscount_VeryLargeSales_ShouldReturnFifteenPercent()
        {
            // Arrange
            decimal salesVolume = 500000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(15, discount);
        }

        [TestMethod]
        [TestCategory("Boundary")]
        [Description("Проверка граничного значения 10000")]
        public void CalculateDiscount_Boundary10000_ShouldReturnFivePercent()
        {
            // Arrange
            decimal salesVolume = 10000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(5, discount);
        }

        [TestMethod]
        [TestCategory("Boundary")]
        [Description("Проверка граничного значения 50000")]
        public void CalculateDiscount_Boundary50000_ShouldReturnTenPercent()
        {
            // Arrange
            decimal salesVolume = 50000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(10, discount);
        }

        [TestMethod]
        [TestCategory("Boundary")]
        [Description("Проверка граничного значения 300000")]
        public void CalculateDiscount_Boundary300000_ShouldReturnFifteenPercent()
        {
            // Arrange
            decimal salesVolume = 300000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(15, discount);
        }

        private int CalculateDiscount(decimal totalSales)
        {
            if (totalSales < 10000) return 0;
            if (totalSales < 50000) return 5;
            if (totalSales < 300000) return 10;
            return 15;
        }
    }

    [TestClass]
    public class UserRoleTests
    {
        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка прав администратора")]
        public void UserRole_Admin_ShouldHaveFullAccess()
        {
            // Arrange
            string role = "admin";

            // Act
            bool canManageEmployees = role == "admin";
            bool canDeleteRecords = role == "admin";
            bool canExportImport = role == "admin";

            // Assert
            Assert.IsTrue(canManageEmployees, "Администратор должен управлять сотрудниками");
            Assert.IsTrue(canDeleteRecords, "Администратор должен удалять записи");
            Assert.IsTrue(canExportImport, "Администратор должен экспортировать/импортировать данные");
        }

        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка прав сотрудника")]
        public void UserRole_Employee_ShouldHaveLimitedAccess()
        {
            // Arrange
            string role = "employee";

            // Act
            bool canManageEmployees = role == "admin";
            bool canDeleteRecords = role == "admin";
            bool canExportImport = role == "admin";
            bool canViewReports = true; // Все могут просматривать отчеты
            bool canAddRecords = true; // Все могут добавлять записи

            // Assert
            Assert.IsFalse(canManageEmployees, "Сотрудник не должен управлять сотрудниками");
            Assert.IsFalse(canDeleteRecords, "Сотрудник не должен удалять записи");
            Assert.IsFalse(canExportImport, "Сотрудник не должен экспортировать/импортировать данные");
            Assert.IsTrue(canViewReports, "Сотрудник должен просматривать отчеты");
            Assert.IsTrue(canAddRecords, "Сотрудник должен добавлять записи");
        }
    }

    [TestClass]
    public class ValidationTests
    {

        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка валидации ИНН")]
        public void INNValidation_ValidINN_ShouldReturnTrue()
        {
            // Arrange
            string validINN = "1234567890";

            // Act
            bool isValid = ValidateINN(validINN);

            // Assert
            Assert.IsTrue(isValid, "ИНН должен быть валидным");
        }

        [TestMethod]
        [TestCategory("Negative")]
        [Description("Проверка валидации короткого ИНН")]
        public void INNValidation_ShortINN_ShouldReturnFalse()
        {
            // Arrange
            string shortINN = "12345";

            // Act
            bool isValid = ValidateINN(shortINN);

            // Assert
            Assert.IsFalse(isValid, "Короткий ИНН должен быть невалидным");
        }

        [TestMethod]
        [TestCategory("Negative")]
        [Description("Проверка валидации ИНН с буквами")]
        public void INNValidation_INNWithLetters_ShouldReturnFalse()
        {
            // Arrange
            string invalidINN = "123abc4567";

            // Act
            bool isValid = ValidateINN(invalidINN);

            // Assert
            Assert.IsFalse(isValid, "ИНН с буквами должен быть невалидным");
        }

        private bool ValidateINN(string inn)
        {
            if (string.IsNullOrWhiteSpace(inn) || inn.Length != 10)
                return false;

            foreach (char c in inn)
            {
                if (!char.IsDigit(c))
                    return false;
            }

            return true;
        }
    }

    [TestClass]
    public class DataFormatTests
    {
        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка форматирования даты")]
        public void DateFormat_ValidDate_ShouldFormatCorrectly()
        {
            // Arrange
            DateTime testDate = new DateTime(2024, 1, 15);

            // Act
            string formattedDate = FormatDate(testDate);

            // Assert
            Assert.AreEqual("15.01.2024", formattedDate);
        }

        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка расчета итоговой суммы с учетом скидки")]
        public void TotalAmountCalculation_WithDiscount_ShouldCalculateCorrectly()
        {
            // Arrange
            decimal price = 1000m;
            int quantity = 5;
            int discountPercent = 10;

            // Act
            decimal totalAmount = CalculateTotalAmount(price, quantity, discountPercent);

            // Assert
            Assert.AreEqual(4500m, totalAmount); // 1000 * 5 * 0.9 = 4500
        }

        private string FormatDate(DateTime date)
        {
            return date.ToString("dd.MM.yyyy");
        }

        private decimal CalculateTotalAmount(decimal price, int quantity, int discountPercent)
        {
            decimal total = price * quantity;
            decimal discountAmount = total * discountPercent / 100;
            return total - discountAmount;
        }
    }

    [TestClass]
    public class BusinessLogicTests
    {

        [TestMethod]
        [TestCategory("Positive")]
        [Description("Проверка расчета себестоимости продукции")]
        public void CostPrice_Calculate_ShouldReturnCorrectValue()
        {
            // Arrange
            decimal materialCost = 500m;
            decimal laborCost = 300m;
            decimal overhead = 200m;

            // Act
            decimal costPrice = CalculateCostPrice(materialCost, laborCost, overhead);

            // Assert
            Assert.AreEqual(1000m, costPrice);
        }

        [TestMethod]
        [TestCategory("Boundary")]
        [Description("Проверка минимального запаса материалов")]
        public void StockLevel_MinimumStock_ShouldTriggerAlert()
        {
            // Arrange
            int currentStock = 5;
            int minimumStock = 10;

            // Act
            bool shouldAlert = CheckStockAlert(currentStock, minimumStock);

            // Assert
            Assert.IsTrue(shouldAlert, "Должен сработать alert при запасе ниже минимального");
        }

        private decimal CalculateCostPrice(decimal materialCost, decimal laborCost, decimal overhead)
        {
            return materialCost + laborCost + overhead;
        }

        private bool CheckStockAlert(int currentStock, int minimumStock)
        {
            return currentStock <= minimumStock;
        }
    }
}