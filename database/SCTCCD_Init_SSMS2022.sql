-- ============================================================================
-- SCRIPT KHỞI TẠO CƠ SỞ DỮ LIỆU SQL SERVER (SSMS 2022)
-- Phần mềm: Quản Lý Điểm & Biểu Mẫu Đào Tạo SCTCCD
-- Hướng dẫn sử dụng:
--   1. Mở SQL Server Management Studio (SSMS 2022) và đăng nhập Server.
--   2. Mở file này (File -> Open -> File...) hoặc dán vào cửa sổ New Query.
--   3. Nhấn F5 (Execute). Script an toàn để chạy lại nhiều lần (Idempotent).
-- ============================================================================

SET NOCOUNT ON;
GO

IF DB_ID(N'SCTCCD_DB') IS NULL
BEGIN
    CREATE DATABASE [SCTCCD_DB];
    PRINT N'Đã tạo mới cơ sở dữ liệu [SCTCCD_DB].';
END
ELSE
BEGIN
    PRINT N'Cơ sở dữ liệu [SCTCCD_DB] đã tồn tại. Tiếp tục kiểm tra và cập nhật bảng...';
END
GO

USE [SCTCCD_DB];
GO

-- ============================================================================
-- 1. BẢNG LỚP HỌC / KHÓA ĐÀO TẠO
-- ============================================================================
IF OBJECT_ID(N'dbo.SchoolClasses', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.SchoolClasses
    (
        Id               NVARCHAR(64)   NOT NULL CONSTRAINT PK_SchoolClasses PRIMARY KEY,
        Name             NVARCHAR(250)  NOT NULL,
        ClassCode        NVARCHAR(100)  NOT NULL CONSTRAINT DF_SchoolClasses_ClassCode DEFAULT N'',
        CohortLabel      NVARCHAR(100)  NOT NULL CONSTRAINT DF_SchoolClasses_CohortLabel DEFAULT N'',
        AcademicYears    NVARCHAR(100)  NOT NULL CONSTRAINT DF_SchoolClasses_AcademicYears DEFAULT N'',
        MajorName        NVARCHAR(250)  NOT NULL CONSTRAINT DF_SchoolClasses_MajorName DEFAULT N'',
        EducationLevel   NVARCHAR(100)  NOT NULL CONSTRAINT DF_SchoolClasses_EducationLevel DEFAULT N'',
        DecisionNumber   NVARCHAR(120)  NOT NULL CONSTRAINT DF_SchoolClasses_DecisionNumber DEFAULT N'',
        DecisionDate     NVARCHAR(50)   NOT NULL CONSTRAINT DF_SchoolClasses_DecisionDate DEFAULT N'',
        HomeroomTeacher  NVARCHAR(150)  NOT NULL CONSTRAINT DF_SchoolClasses_HomeroomTeacher DEFAULT N'',
        SortOrder        INT            NOT NULL CONSTRAINT DF_SchoolClasses_SortOrder DEFAULT 0,
        UpdatedAtUtc     DATETIME2      NOT NULL CONSTRAINT DF_SchoolClasses_UpdatedAtUtc DEFAULT SYSUTCDATETIME(),
        RowVersion       ROWVERSION     NOT NULL
    );

    CREATE INDEX IX_SchoolClasses_ClassCode ON dbo.SchoolClasses (ClassCode);
END
ELSE IF COL_LENGTH(N'dbo.SchoolClasses', N'RowVersion') IS NULL
BEGIN
    ALTER TABLE dbo.SchoolClasses ADD RowVersion ROWVERSION NOT NULL;
END
GO

-- ============================================================================
-- 2. BẢNG HỒ SƠ HỌC VIÊN / SINH VIÊN (51 TRƯỜNG MẪU 1 + TRẠNG THÁI BỎ HỌC)
-- ============================================================================
IF OBJECT_ID(N'dbo.Students', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Students
    (
        ClassId               NVARCHAR(64)   NOT NULL,
        StudentCode           NVARCHAR(64)   NOT NULL,
        FirstName             NVARCHAR(120)  NOT NULL CONSTRAINT DF_Students_FirstName DEFAULT N'',
        LastName              NVARCHAR(80)   NOT NULL CONSTRAINT DF_Students_LastName DEFAULT N'',
        Gender                NVARCHAR(20)   NOT NULL CONSTRAINT DF_Students_Gender DEFAULT N'Nam',
        BirthDate             NVARCHAR(30)   NOT NULL CONSTRAINT DF_Students_BirthDate DEFAULT N'',
        ClassGroup            NVARCHAR(50)   NOT NULL CONSTRAINT DF_Students_ClassGroup DEFAULT N'0',
        IdCardNumber          NVARCHAR(50)   NOT NULL CONSTRAINT DF_Students_IdCardNumber DEFAULT N'',
        BirthPlace            NVARCHAR(250)  NOT NULL CONSTRAINT DF_Students_BirthPlace DEFAULT N'',
        Ethnicity             NVARCHAR(80)   NOT NULL CONSTRAINT DF_Students_Ethnicity DEFAULT N'Kinh',
        EthnicityCode         NVARCHAR(30)   NOT NULL CONSTRAINT DF_Students_EthnicityCode DEFAULT N'',
        Religion              NVARCHAR(80)   NOT NULL CONSTRAINT DF_Students_Religion DEFAULT N'',
        ClassName             NVARCHAR(250)  NOT NULL CONSTRAINT DF_Students_ClassName DEFAULT N'',
        EducationLevel        NVARCHAR(100)  NOT NULL CONSTRAINT DF_Students_EducationLevel DEFAULT N'Trung cấp',
        CulturalClass         NVARCHAR(100)  NOT NULL CONSTRAINT DF_Students_CulturalClass DEFAULT N'',
        Phone                 NVARCHAR(50)   NOT NULL CONSTRAINT DF_Students_Phone DEFAULT N'',
        AdmissionScore1       FLOAT          NULL,
        AdmissionScore2       FLOAT          NULL,
        AdmissionScore3       FLOAT          NULL,
        PriorityScore         FLOAT          NULL,
        AdmissionsOfficer     NVARCHAR(150)  NOT NULL CONSTRAINT DF_Students_AdmissionsOfficer DEFAULT N'',
        PermanentAddress      NVARCHAR(350)  NOT NULL CONSTRAINT DF_Students_PermanentAddress DEFAULT N'',
        GraduationSystem      NVARCHAR(80)   NOT NULL CONSTRAINT DF_Students_GraduationSystem DEFAULT N'THCS',
        ContactAddress        NVARCHAR(350)  NOT NULL CONSTRAINT DF_Students_ContactAddress DEFAULT N'',
        HighSchoolName        NVARCHAR(250)  NOT NULL CONSTRAINT DF_Students_HighSchoolName DEFAULT N'',
        GraduationYear        NVARCHAR(20)   NOT NULL CONSTRAINT DF_Students_GraduationYear DEFAULT N'',
        DiplomaSerial         NVARCHAR(100)  NOT NULL CONSTRAINT DF_Students_DiplomaSerial DEFAULT N'',
        MotherName            NVARCHAR(150)  NOT NULL CONSTRAINT DF_Students_MotherName DEFAULT N'',
        MotherPhone           NVARCHAR(50)   NOT NULL CONSTRAINT DF_Students_MotherPhone DEFAULT N'',
        FatherName            NVARCHAR(150)  NOT NULL CONSTRAINT DF_Students_FatherName DEFAULT N'',
        FatherPhone           NVARCHAR(50)   NOT NULL CONSTRAINT DF_Students_FatherPhone DEFAULT N'',
        DocWorkConfirm        BIT            NOT NULL CONSTRAINT DF_Students_DocWorkConfirm DEFAULT 0,
        DocAdmissionNotice    BIT            NOT NULL CONSTRAINT DF_Students_DocAdmissionNotice DEFAULT 0,
        DocBirthCert          BIT            NOT NULL CONSTRAINT DF_Students_DocBirthCert DEFAULT 0,
        DocIdCard             BIT            NOT NULL CONSTRAINT DF_Students_DocIdCard DEFAULT 0,
        DocHousehold          BIT            NOT NULL CONSTRAINT DF_Students_DocHousehold DEFAULT 0,
        DocTempGrad           BIT            NOT NULL CONSTRAINT DF_Students_DocTempGrad DEFAULT 0,
        DocDiploma            BIT            NOT NULL CONSTRAINT DF_Students_DocDiploma DEFAULT 0,
        DocOtherCert          NVARCHAR(250)  NOT NULL CONSTRAINT DF_Students_DocOtherCert DEFAULT N'',
        DocTranscript         BIT            NOT NULL CONSTRAINT DF_Students_DocTranscript DEFAULT 0,
        DocSchoolRecord       BIT            NOT NULL CONSTRAINT DF_Students_DocSchoolRecord DEFAULT 0,
        DocHealthCert         BIT            NOT NULL CONSTRAINT DF_Students_DocHealthCert DEFAULT 0,
        DocPhoto              BIT            NOT NULL CONSTRAINT DF_Students_DocPhoto DEFAULT 0,
        TuitionPhase1         BIT            NOT NULL CONSTRAINT DF_Students_TuitionPhase1 DEFAULT 0,
        TuitionDebt           BIT            NOT NULL CONSTRAINT DF_Students_TuitionDebt DEFAULT 0,
        Decision              NVARCHAR(200)  NOT NULL CONSTRAINT DF_Students_Decision DEFAULT N'',
        Status                NVARCHAR(100)  NOT NULL CONSTRAINT DF_Students_Status DEFAULT N'Đang học',
        Note                  NVARCHAR(500)  NOT NULL CONSTRAINT DF_Students_Note DEFAULT N'',
        OverallClassification NVARCHAR(100)  NOT NULL CONSTRAINT DF_Students_OverallClassification DEFAULT N'',
        OverallGpa            FLOAT          NULL,
        Province              NVARCHAR(120)  NOT NULL CONSTRAINT DF_Students_Province DEFAULT N'Quảng Trị',
        ProvinceCode          NVARCHAR(30)   NOT NULL CONSTRAINT DF_Students_ProvinceCode DEFAULT N'',
        District              NVARCHAR(120)  NOT NULL CONSTRAINT DF_Students_District DEFAULT N'',
        DistrictCode          NVARCHAR(30)   NOT NULL CONSTRAINT DF_Students_DistrictCode DEFAULT N'',
        ExemptionCategory     NVARCHAR(150)  NOT NULL CONSTRAINT DF_Students_ExemptionCategory DEFAULT N'',
        ExemptionPercent      FLOAT          NOT NULL CONSTRAINT DF_Students_ExemptionPercent DEFAULT 0,
        ConductGrade          NVARCHAR(80)   NOT NULL CONSTRAINT DF_Students_ConductGrade DEFAULT N'',
        DropoutFromSemester   NVARCHAR(80)   NOT NULL CONSTRAINT DF_Students_DropoutFromSemester DEFAULT N'',
        ExtraFieldsJson       NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_Students_ExtraFieldsJson DEFAULT N'{}',
        SortOrder             INT            NOT NULL CONSTRAINT DF_Students_SortOrder DEFAULT 0,

        CONSTRAINT PK_Students PRIMARY KEY (ClassId, StudentCode),
        CONSTRAINT FK_Students_SchoolClasses FOREIGN KEY (ClassId)
            REFERENCES dbo.SchoolClasses (Id) ON DELETE CASCADE
    );

    CREATE INDEX IX_Students_StudentCode ON dbo.Students (StudentCode);
    CREATE INDEX IX_Students_Status ON dbo.Students (Status, DropoutFromSemester);
END
GO

-- ============================================================================
-- 3. BẢNG MÔN HỌC / MÔ ĐUN THEO HỌC KỲ
-- ============================================================================
IF OBJECT_ID(N'dbo.Subjects', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Subjects
    (
        Id            NVARCHAR(64)   NOT NULL CONSTRAINT PK_Subjects PRIMARY KEY,
        ClassId       NVARCHAR(64)   NOT NULL,
        Name          NVARCHAR(250)  NOT NULL,
        SubjectCode   NVARCHAR(100)  NOT NULL CONSTRAINT DF_Subjects_SubjectCode DEFAULT N'',
        AcademicYear  NVARCHAR(100)  NOT NULL CONSTRAINT DF_Subjects_AcademicYear DEFAULT N'',
        Semester      NVARCHAR(120)  NOT NULL CONSTRAINT DF_Subjects_Semester DEFAULT N'',
        Credits       FLOAT          NOT NULL CONSTRAINT DF_Subjects_Credits DEFAULT 3,
        TotalHours    INT            NOT NULL CONSTRAINT DF_Subjects_TotalHours DEFAULT 60,
        TheoryHours   INT            NOT NULL CONSTRAINT DF_Subjects_TheoryHours DEFAULT 20,
        PracticeHours INT            NOT NULL CONSTRAINT DF_Subjects_PracticeHours DEFAULT 40,
        TeacherName   NVARCHAR(150)  NOT NULL CONSTRAINT DF_Subjects_TeacherName DEFAULT N'',
        ExamDate      NVARCHAR(50)   NOT NULL CONSTRAINT DF_Subjects_ExamDate DEFAULT N'',
        ExamRoom      NVARCHAR(100)  NOT NULL CONSTRAINT DF_Subjects_ExamRoom DEFAULT N'',
        ExamMode         INT            NOT NULL CONSTRAINT DF_Subjects_ExamMode DEFAULT 0,
        TestWeight       FLOAT          NOT NULL CONSTRAINT DF_Subjects_TestWeight DEFAULT 0.4,
        ExamWeight       FLOAT          NOT NULL CONSTRAINT DF_Subjects_ExamWeight DEFAULT 0.6,
        ExcludeFromSummary BIT          NOT NULL CONSTRAINT DF_Subjects_ExcludeFromSummary DEFAULT 0,
        SortOrder        INT            NOT NULL CONSTRAINT DF_Subjects_SortOrder DEFAULT 0,

        CONSTRAINT FK_Subjects_SchoolClasses FOREIGN KEY (ClassId)
            REFERENCES dbo.SchoolClasses (Id) ON DELETE CASCADE
    );

    CREATE INDEX IX_Subjects_ClassId_Semester ON dbo.Subjects (ClassId, Semester);
END
ELSE IF COL_LENGTH(N'dbo.Subjects', N'ExcludeFromSummary') IS NULL
BEGIN
    ALTER TABLE dbo.Subjects
        ADD ExcludeFromSummary BIT NOT NULL CONSTRAINT DF_Subjects_ExcludeFromSummary DEFAULT 0;
END
GO

-- ============================================================================
-- 4. BẢNG ĐIỂM HỌC VIÊN THEO TỪNG MÔN (30 CỘT MẪU 2 + THI ĐẶC THÙ)
-- ============================================================================
IF OBJECT_ID(N'dbo.StudentGrades', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.StudentGrades
    (
        SubjectId           NVARCHAR(64)   NOT NULL,
        StudentCode         NVARCHAR(64)   NOT NULL,
        Mark11              FLOAT          NULL,
        Mark12              FLOAT          NULL,
        Mark13              FLOAT          NULL,
        Mark14              FLOAT          NULL,
        Mark21              FLOAT          NULL,
        Mark22              FLOAT          NULL,
        Mark23              FLOAT          NULL,
        Mark24              FLOAT          NULL,
        Mark25              FLOAT          NULL,
        Mark26              FLOAT          NULL,
        Mark27              FLOAT          NULL,
        Mark28              FLOAT          NULL,
        Mark29              FLOAT          NULL,
        Mark210             FLOAT          NULL,
        Mark211             FLOAT          NULL,
        TestAverage         FLOAT          NULL,
        AbsencePercent      FLOAT          NOT NULL CONSTRAINT DF_StudentGrades_AbsencePercent DEFAULT 0,
        EligibilityOverride NVARCHAR(80)   NULL,
        ExamNumber          INT            NULL,
        PaperSheets         NVARCHAR(50)   NOT NULL CONSTRAINT DF_StudentGrades_PaperSheets DEFAULT N'',
        SealCode            NVARCHAR(50)   NOT NULL CONSTRAINT DF_StudentGrades_SealCode DEFAULT N'',
        QuestionCode        NVARCHAR(50)   NOT NULL CONSTRAINT DF_StudentGrades_QuestionCode DEFAULT N'',
        WrittenScore        FLOAT          NULL,
        OralScore           FLOAT          NULL,
        SupervisorScore     FLOAT          NULL,
        EnterpriseScore     FLOAT          NULL,
        Exam1               FLOAT          NULL,
        Exam2               FLOAT          NULL,
        Exam3               FLOAT          NULL,
        Summary1            FLOAT          NULL,
        Summary2            FLOAT          NULL,
        Summary3            FLOAT          NULL,
        StudyGroup          NVARCHAR(50)   NOT NULL CONSTRAINT DF_StudentGrades_StudyGroup DEFAULT N'0',
        AttemptCount        INT            NOT NULL CONSTRAINT DF_StudentGrades_AttemptCount DEFAULT 1,
        NotRegistered       BIT            NOT NULL CONSTRAINT DF_StudentGrades_NotRegistered DEFAULT 0,
        TransferredGrade    BIT            NOT NULL CONSTRAINT DF_StudentGrades_TransferredGrade DEFAULT 0,
        Exempted            BIT            NOT NULL CONSTRAINT DF_StudentGrades_Exempted DEFAULT 0,
        CreatedDate         NVARCHAR(50)   NOT NULL CONSTRAINT DF_StudentGrades_CreatedDate DEFAULT N'',
        CreatedBy           NVARCHAR(100)  NOT NULL CONSTRAINT DF_StudentGrades_CreatedBy DEFAULT N'',
        ModifiedDate        NVARCHAR(50)   NOT NULL CONSTRAINT DF_StudentGrades_ModifiedDate DEFAULT N'',
        ModifiedBy          NVARCHAR(100)  NOT NULL CONSTRAINT DF_StudentGrades_ModifiedBy DEFAULT N'',
        Note                NVARCHAR(500)  NOT NULL CONSTRAINT DF_StudentGrades_Note DEFAULT N'',
        IsLocked            BIT            NOT NULL CONSTRAINT DF_StudentGrades_IsLocked DEFAULT 0,

        CONSTRAINT PK_StudentGrades PRIMARY KEY (SubjectId, StudentCode),
        CONSTRAINT FK_StudentGrades_Subjects FOREIGN KEY (SubjectId)
            REFERENCES dbo.Subjects (Id) ON DELETE CASCADE
    );

    CREATE INDEX IX_StudentGrades_StudentCode ON dbo.StudentGrades (StudentCode);
END
ELSE IF COL_LENGTH(N'dbo.StudentGrades', N'IsLocked') IS NULL
BEGIN
    ALTER TABLE dbo.StudentGrades
        ADD IsLocked BIT NOT NULL CONSTRAINT DF_StudentGrades_IsLocked DEFAULT 0;
END
GO

-- ============================================================================
-- 5. BẢNG MẪU EXCEL TÙY BIẾN ĐÃ LƯU TRONG THƯ VIỆN
-- ============================================================================
IF OBJECT_ID(N'dbo.CustomTemplates', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CustomTemplates
    (
        Id                         NVARCHAR(64)   NOT NULL CONSTRAINT PK_CustomTemplates PRIMARY KEY,
        Name                       NVARCHAR(250)  NOT NULL,
        Category                   NVARCHAR(150)  NOT NULL CONSTRAINT DF_CustomTemplates_Category DEFAULT N'Mẫu người dùng',
        Description                NVARCHAR(500)  NOT NULL CONSTRAINT DF_CustomTemplates_Description DEFAULT N'',
        SourceExcelFileName        NVARCHAR(260)  NOT NULL CONSTRAINT DF_CustomTemplates_SourceFile DEFAULT N'',
        TemplateFileBase64         NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_CustomTemplates_Base64 DEFAULT N'',
        TargetSheetName            NVARCHAR(128)  NOT NULL CONSTRAINT DF_CustomTemplates_SheetName DEFAULT N'',
        DataStartRow               INT            NOT NULL CONSTRAINT DF_CustomTemplates_DataStartRow DEFAULT 9,
        InsertRowsPreservingFooter BIT            NOT NULL CONSTRAINT DF_CustomTemplates_InsertRows DEFAULT 1,
        ExistingSampleRowCount     INT            NOT NULL CONSTRAINT DF_CustomTemplates_SampleRows DEFAULT 1,
        StudentFilterMode          NVARCHAR(60)   NOT NULL CONSTRAINT DF_CustomTemplates_FilterMode DEFAULT N'All',
        CellMappingsJson           NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_CustomTemplates_CellMap DEFAULT N'[]',
        ColumnMappingsJson         NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_CustomTemplates_ColMap DEFAULT N'[]',
        CreatedAtUtc               DATETIME2      NOT NULL CONSTRAINT DF_CustomTemplates_CreatedAtUtc DEFAULT SYSUTCDATETIME(),
        UpdatedAtUtc               DATETIME2      NOT NULL CONSTRAINT DF_CustomTemplates_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
END
ELSE IF COL_LENGTH(N'dbo.CustomTemplates', N'UpdatedAtUtc') IS NULL
BEGIN
    ALTER TABLE dbo.CustomTemplates
        ADD UpdatedAtUtc DATETIME2 NOT NULL CONSTRAINT DF_CustomTemplates_UpdatedAtUtc DEFAULT SYSUTCDATETIME();
END
GO

-- ============================================================================
-- 6. NHẬT KÝ ĐỒNG BỘ DỮ LIỆU TỪ PHẦN MỀM
-- ============================================================================
IF OBJECT_ID(N'dbo.AppSyncLogs', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.AppSyncLogs
    (
        Id          BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_AppSyncLogs PRIMARY KEY,
        SyncedAtUtc DATETIME2            NOT NULL CONSTRAINT DF_AppSyncLogs_SyncedAtUtc DEFAULT SYSUTCDATETIME(),
        MachineName NVARCHAR(128)        NOT NULL CONSTRAINT DF_AppSyncLogs_MachineName DEFAULT N'',
        UserName    NVARCHAR(128)        NOT NULL CONSTRAINT DF_AppSyncLogs_UserName DEFAULT N'',
        ActionType  NVARCHAR(64)         NOT NULL CONSTRAINT DF_AppSyncLogs_ActionType DEFAULT N'SYNC',
        Summary     NVARCHAR(500)        NOT NULL CONSTRAINT DF_AppSyncLogs_Summary DEFAULT N''
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_AppSyncLogs_SyncedAtUtc' AND object_id = OBJECT_ID(N'dbo.AppSyncLogs'))
    CREATE INDEX IX_AppSyncLogs_SyncedAtUtc ON dbo.AppSyncLogs (SyncedAtUtc DESC);
GO

IF NOT EXISTS (SELECT 1 FROM sys.indexes WHERE name = N'IX_AppSyncLogs_ActionType' AND object_id = OBJECT_ID(N'dbo.AppSyncLogs'))
    CREATE INDEX IX_AppSyncLogs_ActionType ON dbo.AppSyncLogs (ActionType);
GO

-- ============================================================================
-- 6B. BẢNG DANH MỤC MÔN HỌC CHUẨN (MÃ MÔN, TÊN MÔN, TÍN CHỈ / ĐVHT)
-- ============================================================================
IF OBJECT_ID(N'dbo.SubjectCatalog', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.SubjectCatalog
    (
        Id                 NVARCHAR(64)   NOT NULL CONSTRAINT PK_SubjectCatalog PRIMARY KEY,
        SubjectCode        NVARCHAR(100)  NOT NULL CONSTRAINT DF_SubjectCatalog_SubjectCode DEFAULT N'',
        Name               NVARCHAR(250)  NOT NULL,
        Credits            FLOAT          NOT NULL CONSTRAINT DF_SubjectCatalog_Credits DEFAULT 3,
        ExcludeFromSummary BIT            NOT NULL CONSTRAINT DF_SubjectCatalog_Exclude DEFAULT 0,
        Note               NVARCHAR(300)  NOT NULL CONSTRAINT DF_SubjectCatalog_Note DEFAULT N'',
        SortOrder          INT            NOT NULL CONSTRAINT DF_SubjectCatalog_SortOrder DEFAULT 0,
        UpdatedAtUtc       DATETIME2      NOT NULL CONSTRAINT DF_SubjectCatalog_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );

    CREATE INDEX IX_SubjectCatalog_SubjectCode ON dbo.SubjectCatalog (SubjectCode);
    CREATE INDEX IX_SubjectCatalog_Name ON dbo.SubjectCatalog (Name);
END
GO

-- ============================================================================
-- 6C. BẢNG CẤU HÌNH KHÓA HỌC -> NIÊN KHÓA (DÙNG CHUNG ĐA MÁY)
-- ============================================================================
IF OBJECT_ID(N'dbo.CohortAcademicYears', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.CohortAcademicYears
    (
        CohortLabel   NVARCHAR(100) NOT NULL CONSTRAINT PK_CohortAcademicYears PRIMARY KEY,
        AcademicYears NVARCHAR(100) NOT NULL,
        UpdatedAtUtc  DATETIME2     NOT NULL CONSTRAINT DF_CohortAcademicYears_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
END
GO

-- ============================================================================
-- 6D. TÍN HIỆU ĐỒNG BỘ TỨC THÌ ĐA MÁY (SQL SERVER SERVICE BROKER / SqlDependency)
-- ============================================================================
IF OBJECT_ID(N'dbo.WorkspaceChangeSignal', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.WorkspaceChangeSignal
    (
        Id                 INT            NOT NULL CONSTRAINT PK_WorkspaceChangeSignal PRIMARY KEY,
        ChangeVersion      BIGINT         NOT NULL CONSTRAINT DF_WorkspaceChangeSignal_Version DEFAULT 0,
        LastChangedBy      NVARCHAR(128)  NOT NULL CONSTRAINT DF_WorkspaceChangeSignal_By DEFAULT N'',
        LastChangedMachine NVARCHAR(128)  NOT NULL CONSTRAINT DF_WorkspaceChangeSignal_Machine DEFAULT N'',
        LastChangedSummary NVARCHAR(300)  NOT NULL CONSTRAINT DF_WorkspaceChangeSignal_Summary DEFAULT N'',
        LastChangedUtc     DATETIME2      NOT NULL CONSTRAINT DF_WorkspaceChangeSignal_Utc DEFAULT SYSUTCDATETIME()
    );
END
GO

IF NOT EXISTS (SELECT 1 FROM dbo.WorkspaceChangeSignal WHERE Id = 1)
BEGIN
    INSERT INTO dbo.WorkspaceChangeSignal (Id, ChangeVersion, LastChangedBy, LastChangedMachine, LastChangedSummary, LastChangedUtc)
    VALUES (1, 0, N'', N'', N'Khởi tạo tín hiệu đồng bộ tức thì', SYSUTCDATETIME());
END
GO

IF EXISTS (SELECT 1 FROM sys.databases WHERE name = N'SCTCCD_DB' AND is_broker_enabled = 0)
BEGIN
    ALTER DATABASE [SCTCCD_DB] SET ENABLE_BROKER WITH ROLLBACK IMMEDIATE;
    PRINT N'Đã bật Service Broker cho [SCTCCD_DB] để hỗ trợ đồng bộ đẩy tức thì giữa các máy!';
END
GO

-- ============================================================================
-- 6E. BẢNG DANH MỤC PHÒNG THI / ĐỊA ĐIỂM THI (DÙNG CHUNG ĐA MÁY)
-- ============================================================================
IF OBJECT_ID(N'dbo.ExamRooms', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ExamRooms
    (
        RoomName     NVARCHAR(150) NOT NULL CONSTRAINT PK_ExamRooms PRIMARY KEY,
        SortOrder    INT           NOT NULL CONSTRAINT DF_ExamRooms_SortOrder DEFAULT 0,
        UpdatedAtUtc DATETIME2     NOT NULL CONSTRAINT DF_ExamRooms_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
END
GO

-- ============================================================================
-- 6F. BẢNG LƯU LỊCH IN BIÊN BẢN THI THEO LỚP & HỌC KỲ (DÙNG CHUNG ĐA MÁY)
-- ============================================================================
IF OBJECT_ID(N'dbo.ExamPaperSchedules', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ExamPaperSchedules
    (
        Id           NVARCHAR(64)   NOT NULL CONSTRAINT PK_ExamPaperSchedules PRIMARY KEY,
        ClassId      NVARCHAR(64)   NOT NULL,
        Semester     NVARCHAR(100)  NOT NULL CONSTRAINT DF_ExamPaperSchedules_Semester DEFAULT N'',
        SubjectCode  NVARCHAR(100)  NOT NULL CONSTRAINT DF_ExamPaperSchedules_SubjectCode DEFAULT N'',
        SubjectName  NVARCHAR(250)  NOT NULL,
        Credits      FLOAT          NOT NULL CONSTRAINT DF_ExamPaperSchedules_Credits DEFAULT 3,
        SourceLabel  NVARCHAR(32)   NOT NULL CONSTRAINT DF_ExamPaperSchedules_SourceLabel DEFAULT N'DB',
        ExamType     INT            NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamType DEFAULT 0,
        ExamSession  NVARCHAR(32)   NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamSession DEFAULT N'Sáng',
        ExamDateIso  NVARCHAR(32)   NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamDateIso DEFAULT N'',
        ExamRoom     NVARCHAR(150)  NOT NULL CONSTRAINT DF_ExamPaperSchedules_ExamRoom DEFAULT N'',
        IsSelected   BIT            NOT NULL CONSTRAINT DF_ExamPaperSchedules_IsSelected DEFAULT 1,
        AddedOrder   BIGINT         NOT NULL CONSTRAINT DF_ExamPaperSchedules_AddedOrder DEFAULT 0,
        UpdatedAtUtc DATETIME2      NOT NULL CONSTRAINT DF_ExamPaperSchedules_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
    CREATE INDEX IX_ExamPaperSchedules_ClassSem ON dbo.ExamPaperSchedules (ClassId, Semester, AddedOrder DESC);
END
GO

-- ============================================================================
-- 6G. BẢNG KẾT QUẢ RÈN LUYỆN THEO NĂM HỌC (DÙNG CHUNG ĐA MÁY)
-- ============================================================================
IF OBJECT_ID(N'dbo.ConductRecords', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ConductRecords
    (
        Id                    NVARCHAR(64)   NOT NULL CONSTRAINT PK_ConductRecords PRIMARY KEY,
        StudentCode           NVARCHAR(64)   NOT NULL,
        ClassId               NVARCHAR(64)   NOT NULL CONSTRAINT DF_ConductRecords_ClassId DEFAULT N'',
        ClassName             NVARCHAR(250)  NOT NULL CONSTRAINT DF_ConductRecords_ClassName DEFAULT N'',
        FirstName             NVARCHAR(120)  NOT NULL CONSTRAINT DF_ConductRecords_FirstName DEFAULT N'',
        LastName              NVARCHAR(80)   NOT NULL CONSTRAINT DF_ConductRecords_LastName DEFAULT N'',
        BirthDate             NVARCHAR(40)   NOT NULL CONSTRAINT DF_ConductRecords_BirthDate DEFAULT N'',
        Gender                NVARCHAR(20)   NOT NULL CONSTRAINT DF_ConductRecords_Gender DEFAULT N'',
        AcademicYear          NVARCHAR(40)   NOT NULL CONSTRAINT DF_ConductRecords_AcademicYear DEFAULT N'',
        Score                 FLOAT          NULL,
        Classification        NVARCHAR(60)   NOT NULL CONSTRAINT DF_ConductRecords_Classification DEFAULT N'',
        OverallScore          FLOAT          NULL,
        OverallClassification NVARCHAR(60)   NOT NULL CONSTRAINT DF_ConductRecords_OverallClass DEFAULT N'',
        UpdatedAtUtc          DATETIME2      NOT NULL CONSTRAINT DF_ConductRecords_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
    CREATE INDEX IX_ConductRecords_StudentYear ON dbo.ConductRecords (StudentCode, AcademicYear);
END
GO

-- ============================================================================
-- 6H. BẢNG DANH SÁCH NGÀNH / KHOA (PHÂN CHIA LỚP HỌC)
-- ============================================================================
IF OBJECT_ID(N'dbo.DepartmentGroups', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.DepartmentGroups
    (
        Id           NVARCHAR(64)   NOT NULL CONSTRAINT PK_DepartmentGroups PRIMARY KEY,
        Name         NVARCHAR(200)  NOT NULL,
        ShortName    NVARCHAR(80)   NOT NULL CONSTRAINT DF_DepartmentGroups_ShortName DEFAULT N'',
        SortOrder    INT            NOT NULL CONSTRAINT DF_DepartmentGroups_SortOrder DEFAULT 0,
        ClassIdsJson NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_DepartmentGroups_ClassIdsJson DEFAULT N'[]',
        UpdatedAtUtc DATETIME2      NOT NULL CONSTRAINT DF_DepartmentGroups_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
END
GO

-- ============================================================================
-- 6I. BẢNG DANH SÁCH GIÁO VIÊN & PHÂN CÔNG CHỦ NHIỆM (DÙNG CHUNG ĐA MÁY)
-- ============================================================================
IF OBJECT_ID(N'dbo.Teachers', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.Teachers
    (
        Id                   NVARCHAR(64)   NOT NULL CONSTRAINT PK_Teachers PRIMARY KEY,
        FullName             NVARCHAR(150)  NOT NULL,
        Phone                NVARCHAR(50)   NOT NULL CONSTRAINT DF_Teachers_Phone DEFAULT N'',
        Department           NVARCHAR(150)  NOT NULL CONSTRAINT DF_Teachers_Department DEFAULT N'',
        Note                 NVARCHAR(300)  NOT NULL CONSTRAINT DF_Teachers_Note DEFAULT N'',
        HomeroomClassIdsJson NVARCHAR(MAX)  NOT NULL CONSTRAINT DF_Teachers_HomeroomIds DEFAULT N'[]',
        SortOrder            INT            NOT NULL CONSTRAINT DF_Teachers_SortOrder DEFAULT 0,
        UpdatedAtUtc         DATETIME2      NOT NULL CONSTRAINT DF_Teachers_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
END
GO

-- ============================================================================
-- 6J. BẢNG NĂM HỌC RÈN LUYỆN (CHO PHÉP TẠO THỦ CÔNG VD: 2026-2027)
-- ============================================================================
IF OBJECT_ID(N'dbo.ConductAcademicYears', N'U') IS NULL
BEGIN
    CREATE TABLE dbo.ConductAcademicYears
    (
        AcademicYear NVARCHAR(40) NOT NULL CONSTRAINT PK_ConductAcademicYears PRIMARY KEY,
        UpdatedAtUtc DATETIME2    NOT NULL CONSTRAINT DF_ConductAcademicYears_UpdatedAtUtc DEFAULT SYSUTCDATETIME()
    );
END
GO

-- ============================================================================
-- 7. CÁC VIEW TRA CỨU NHANH TRONG SSMS 2022
-- ============================================================================
CREATE OR ALTER VIEW dbo.vw_ClassOverview
AS
SELECT
    c.Id,
    c.ClassCode AS [Mã Lớp],
    c.Name AS [Tên Lớp],
    c.CohortLabel AS [Khóa],
    c.AcademicYears AS [Niên Khóa],
    c.MajorName AS [Ngành Nghề],
    c.EducationLevel AS [Trình Độ],
    COUNT(DISTINCT st.StudentCode) AS [Tổng Số HV],
    SUM(CASE WHEN ISNULL(st.DropoutFromSemester, N'') = N'' THEN 1 ELSE 0 END) AS [Đang Theo Học],
    COUNT(DISTINCT sb.Id) AS [Số Môn Học],
    c.UpdatedAtUtc AS [Cập Nhật Cuối UTC]
FROM dbo.SchoolClasses c
LEFT JOIN dbo.Students st ON st.ClassId = c.Id
LEFT JOIN dbo.Subjects sb ON sb.ClassId = c.Id
GROUP BY
    c.Id, c.ClassCode, c.Name, c.CohortLabel, c.AcademicYears,
    c.MajorName, c.EducationLevel, c.UpdatedAtUtc;
GO

CREATE OR ALTER VIEW dbo.vw_StudentGradesDetail
AS
SELECT
    c.ClassCode AS [Mã Lớp],
    c.Name AS [Tên Lớp],
    sb.Semester AS [Học Kỳ],
    sb.SubjectCode AS [Mã Môn],
    sb.Name AS [Tên Môn],
    sb.Credits AS [Tín Chỉ],
    COALESCE(st.StudentCode, g.StudentCode) AS [Mã SV],
    LTRIM(RTRIM(ISNULL(st.FirstName, N'') + N' ' + ISNULL(st.LastName, N''))) AS [Họ Và Tên],
    st.Gender AS [Giới Tính],
    st.BirthDate AS [Ngày Sinh],
    st.DropoutFromSemester AS [Flag Nghỉ Từ Kỳ],
    g.TestAverage AS [TBKT],
    g.Exam1 AS [Thi L1],
    g.Exam2 AS [Thi L2],
    g.Summary1 AS [TKM L1],
    g.Summary2 AS [TKM L2],
    COALESCE(g.Summary3, g.Summary2, g.Summary1) AS [Điểm Cuối],
    g.Note AS [Ghi Chú]
FROM dbo.StudentGrades g
INNER JOIN dbo.Subjects sb ON sb.Id = g.SubjectId
INNER JOIN dbo.SchoolClasses c ON c.Id = sb.ClassId
LEFT JOIN dbo.Students st ON st.ClassId = c.Id AND st.StudentCode = g.StudentCode;
GO

PRINT N'Hoàn tất khởi tạo cấu trúc CSDL [SCTCCD_DB] cho SSMS 2022!';
GO
