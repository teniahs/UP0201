namespace MasterPolInformationSystem
{
    public static class CurrentUser
    {
        public static int EmployeeId { get; set; }
        public static string FullName { get; set; }
        public static string AccessLevel { get; set; }

        public static bool IsAdmin => AccessLevel?.ToLower() == "admin";
        public static bool IsEmployee => AccessLevel?.ToLower() == "employee";

        public static bool CanManageEmployees => IsAdmin;
        public static bool CanDeleteRecords => IsAdmin;
        public static bool CanManageAllTables => IsAdmin;
        public static bool CanAddRecords => true;
        public static bool CanViewReports => true;
        public static bool CanExportImport => IsAdmin;
    }
}