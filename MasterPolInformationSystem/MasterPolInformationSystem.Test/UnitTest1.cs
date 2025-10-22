using Microsoft.VisualStudio.TestTools.UnitTesting;
using System;

namespace MasterPolInformationSystem.Tests
{
    [TestClass]
    public class LoginTests
    {
        [TestMethod]
        public void Test_TC_P_001_SuccessfulLogin()
        {
            // Arrange
            string login = "admin";
            string password = "1234";

            // Act
            bool result = Authenticate(login, password);

            // Assert
            Assert.IsTrue(result, "Успешный вход с правильными данными");
        }

        [TestMethod]
        public void Test_TC_P_002_UpdateRecord()
        {
            // Arrange
            int oldValue = 3;
            int newValue = 5;

            // Act
            bool result = UpdateData(oldValue, newValue);

            // Assert
            Assert.IsTrue(result, "Запись должна успешно обновиться");
        }

        [TestMethod]
        public void Test_TC_P_003_CalculateDiscount()
        {
            // Arrange
            decimal salesVolume = 75000m;

            // Act
            int discount = CalculateDiscount(salesVolume);

            // Assert
            Assert.AreEqual(10, discount, "Для объема 75000 должна быть скидка 10%");
        }

        [TestMethod]
        public void Test_TC_N_001_LoginWithoutData()
        {
            // Arrange
            string login = "";
            string password = "";

            // Act
            bool result = Authenticate(login, password);

            // Assert
            Assert.IsFalse(result, "Вход без данных должен быть неуспешным");
        }

        [TestMethod]
        public void Test_TC_N_002_LoginWithWrongData()
        {
            // Arrange
            string login = "admin";
            string password = "wrong";

            // Act
            bool result = Authenticate(login, password);

            // Assert
            Assert.IsFalse(result, "Вход с неверными данными должен быть неуспешным");
        }

        [TestMethod]
        public void Test_TC_N_003_MissingRequiredFields()
        {
            // Arrange
            string fullName = "";
            string passport = "123456";
            string bankDetails = "1234567890";
            string login = "test";
            string password = "test";

            // Act
            bool result = ValidateRequiredFields(fullName, passport, bankDetails, login, password);

            // Assert
            Assert.IsFalse(result, "Валидация должна провалиться при отсутствии обязательных полей");
        }

        // Вспомогательные методы
        private bool Authenticate(string login, string password)
        {
            return !string.IsNullOrEmpty(login) &&
                   !string.IsNullOrEmpty(password) &&
                   login == "admin" &&
                   password == "1234";
        }

        private bool UpdateData(int oldValue, int newValue)
        {
            return newValue != oldValue;
        }

        private int CalculateDiscount(decimal salesVolume)
        {
            if (salesVolume < 10000) return 0;
            if (salesVolume < 50000) return 5;
            if (salesVolume < 300000) return 10;
            return 15;
        }

        private bool ValidateRequiredFields(string fullName, string passport, string bankDetails, string login, string password)
        {
            return !string.IsNullOrWhiteSpace(fullName) &&
                   !string.IsNullOrWhiteSpace(passport) &&
                   !string.IsNullOrWhiteSpace(bankDetails) &&
                   !string.IsNullOrWhiteSpace(login) &&
                   !string.IsNullOrWhiteSpace(password);
        }
    }
}