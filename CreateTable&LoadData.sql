
---------- Create Database
CREATE DATABASE SLSS_Inventory;
GO
USE SLSS_Inventory;
GO

--------Create Table

DROP TABLE IF EXISTS dbo.Opening_Stock;
GO

CREATE TABLE dbo.Opening_Stock
(
    [ID] BIGINT IDENTITY(1,1) NOT NULL,

    [Store]              VARCHAR(10)  NOT NULL,
    [Region]             VARCHAR(10)  NOT NULL,
    [Brand Code]         VARCHAR(10)  NOT NULL,
    [Gender]             VARCHAR(10)  NOT NULL,
    [Category]           VARCHAR(50)  NOT NULL,
    [Broad Category]     VARCHAR(50)  NOT NULL,
    [Reference Code]     VARCHAR(50)  NOT NULL,
    [Product Code]       VARCHAR(100) NOT NULL,
    [Unit MRP]           DECIMAL(18,2) NULL,
    [Total Stock On Hand] INT          NULL,
    [Total MRP Value]    DECIMAL(18,2) NULL,
    [Load Date]          DATETIME NOT NULL DEFAULT GETDATE(),

    CONSTRAINT [PK_Opening_Stock]
        PRIMARY KEY CLUSTERED ([ID] ASC)
        WITH (
            PAD_INDEX = OFF,
            STATISTICS_NORECOMPUTE = OFF,
            IGNORE_DUP_KEY = OFF,
            ALLOW_ROW_LOCKS = ON,
            ALLOW_PAGE_LOCKS = ON,
            OPTIMIZE_FOR_SEQUENTIAL_KEY = OFF
        ) ON [PRIMARY]
) ON [PRIMARY];
GO

------------------
DROP TABLE IF EXISTS dbo.Stock_Transfer;
GO

CREATE TABLE dbo.Stock_Transfer
(
    [ID] BIGINT IDENTITY(1,1) NOT NULL,

    [Store]               VARCHAR(10)  NOT NULL,
    [Region]              VARCHAR(10)  NOT NULL,
    [From Associate Code] VARCHAR(50)  NOT NULL,
    [Transaction Date]    DATE         NOT NULL,
    [Product Code]        VARCHAR(100) NOT NULL,
    [Category]            VARCHAR(50)  NOT NULL,
    [Broad Category]      VARCHAR(50)  NOT NULL,
    [Reference Code]      VARCHAR(50)  NOT NULL,
    [Variant 3 Value]     VARCHAR(100) NULL,
    [Attribute 2 value]   VARCHAR(100) NULL,
    [Attribute 4 value]   VARCHAR(100) NULL,
    [Attribute 5 value]   VARCHAR(100) NULL,
    [Gender]              VARCHAR(10)  NULL,
    [Transaction Qty]     INT          NULL,

    [Load Date] DATETIME NOT NULL DEFAULT GETDATE(),

    CONSTRAINT [PK_Stock_Transfer]
        PRIMARY KEY CLUSTERED ([ID] ASC)
) ON [PRIMARY];
GO
-----------------------------------
DROP TABLE IF EXISTS dbo.Closing_Stock;
GO

CREATE TABLE dbo.Closing_Stock
(
    [ID] BIGINT IDENTITY(1,1) NOT NULL,

    [Store]               VARCHAR(10)  NOT NULL,
    [Region]              VARCHAR(10)  NOT NULL,
    [Brand Code]          VARCHAR(10)  NOT NULL,
    [Gender]              VARCHAR(10)  NOT NULL,
    [Category]            VARCHAR(50)  NOT NULL,
    [Broad CAT]           VARCHAR(50)  NOT NULL,
    [Reference Code]      VARCHAR(50)  NOT NULL,
    [Product Code]        VARCHAR(100) NOT NULL,
    [Unit MRP]            DECIMAL(18,2) NULL,
    [Total Stock On Hand] INT          NULL,
    [Total MRP Value]     DECIMAL(18,2) NULL,

    [Load Date] DATETIME NOT NULL DEFAULT GETDATE(),

    CONSTRAINT [PK_Closing_Stock]
        PRIMARY KEY CLUSTERED ([ID] ASC)
) ON [PRIMARY];
GO

-----------------------------

DROP TABLE IF EXISTS dbo.Sales;
GO

CREATE TABLE dbo.Sales
(
    [ID] BIGINT IDENTITY(1,1) NOT NULL,

    [Store]         VARCHAR(10)  NOT NULL,
    [Region]        VARCHAR(10)  NOT NULL,
    [Invoice Date]  DATE         NOT NULL,
    [Brand Code]    VARCHAR(10)  NOT NULL,
    [Gender]        VARCHAR(10)  NOT NULL,
    [Category]      VARCHAR(50)  NOT NULL,
    [Broad Category] VARCHAR(50) NOT NULL,    
	[Reference Code] VARCHAR(50) NOT NULL,
    [Product Code]  VARCHAR(100) NOT NULL,
	[Qty]           INT          NULL,
    [Invoice Value] DECIMAL(18,2) NULL,

    [Load Date] DATETIME NOT NULL DEFAULT GETDATE(),

    CONSTRAINT [PK_Sales]
        PRIMARY KEY CLUSTERED ([ID] ASC)
) ON [PRIMARY];
GO
------ Stored Procedures – Excel Load-------------------
USE [SLSS_Inventory]
GO
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER PROCEDURE dbo.SP_Load_Opening_Stock
(
    @Transaction_Status   INT = -1 OUTPUT,
    @Transaction_Message  VARCHAR(500) = '' OUTPUT
)
AS
BEGIN
    SET NOCOUNT ON;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.Opening_Stock
        (
            [Store],
            [Region],
            [Brand Code],
            [Gender],
            [Category],
            [Broad Category],
            [Reference Code],
            [Product Code],
            [Unit MRP],
            [Total Stock On Hand],
            [Total MRP Value]
        )
        SELECT
            [Store],
            [Region],
            [Brand Code],
            [Gender],
            [Category],
            [Broad Category],
            [Reference Code],
            [Product Code],
            [Unit MRP],
            [Total Stock On Hand],
            [Total MRP Value]
        FROM OPENROWSET
        (
            'Microsoft.ACE.OLEDB.12.0',
            'Excel 12.0;HDR=YES;IMEX=1;Database=E:\New folder (2)\Opening Stock.xlsx',
            'SELECT * FROM [Opening Stock$]'
        );

        SET @Transaction_Status = 1;
        SET @Transaction_Message = 'Opening Stock loaded successfully';

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;

        SET @Transaction_Status = -1;
        SET @Transaction_Message =
            'Error No: ' + CAST(ERROR_NUMBER() AS VARCHAR(10)) + CHAR(10) +
            'Message: ' + ERROR_MESSAGE() + CHAR(10) +
            'Procedure: ' + ISNULL(ERROR_PROCEDURE(), '') + CHAR(10) +
            'Line: ' + CAST(ERROR_LINE() AS VARCHAR(10));
    END CATCH
END;
GO
--exec SP_Load_Opening_Stock;

--SELECT * FROM Opening_Stock;

---------Sales------------
USE [SLSS_Inventory]
GO
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO
CREATE OR ALTER PROCEDURE dbo.SP_Load_Sales
(
    @Transaction_Status   INT = -1 OUTPUT,
    @Transaction_Message  VARCHAR(500) = '' OUTPUT
)
AS
BEGIN
    SET NOCOUNT ON;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.Sales
        (
            [Store],
            [Region],
            [Invoice Date],
            [Brand Code],
            [Gender],
            [Category],
            [Broad Category],
            [Reference Code],
			[Product Code],
            [Qty],
            [Invoice Value]
        )
        SELECT
            [Store],
            [Region],
            [Invoice Date],
            [Brand Code],
            [Gender],
            [Category],
            [Broad Category],
            [Reference Code],
			[Product Code],
            [Qty],
            [Invoice Value]
        FROM OPENROWSET
        (
            'Microsoft.ACE.OLEDB.12.0',
            'Excel 12.0;HDR=YES;IMEX=1;Database=E:\New folder (2)\Sales.xlsx',
            'SELECT * FROM [Sales$]'
        );

        SET @Transaction_Status = 1;
        SET @Transaction_Message = 'Sales data loaded successfully';

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;

        SET @Transaction_Status = -1;
        SET @Transaction_Message =
            'Error No: ' + CAST(ERROR_NUMBER() AS VARCHAR(10)) + CHAR(10) +
            'Message: ' + ERROR_MESSAGE() + CHAR(10) +
            'Procedure: ' + ISNULL(ERROR_PROCEDURE(), '') + CHAR(10) +
            'Line: ' + CAST(ERROR_LINE() AS VARCHAR(10));
    END CATCH
END;
GO
--EXEC SP_Load_Sales;

--SELECT * FROM Sales;

--------------Stock Transfer
USE [SLSS_Inventory]
GO
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER PROCEDURE dbo.SP_Load_Stock_Transfer
(
    @Transaction_Status   INT = -1 OUTPUT,
    @Transaction_Message  VARCHAR(500) = '' OUTPUT
)
AS
BEGIN
    SET NOCOUNT ON;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.Stock_Transfer
        (
            [Store],
            [Region],
            [From Associate Code],
            [Transaction Date],
            [Product Code],
            [Category],
            [Broad Category],
            [Reference Code],
            [Variant 3 Value],
            [Attribute 2 value],
            [Attribute 4 value],
            [Attribute 5 value],
            [Gender],
            [Transaction Qty]
        )
        SELECT
            [Store],
            [Region],
            [From Associate Code],
            [Transaction Date],
            [Product Code],
            [Category],
            [Broad Category],
            [Reference Code],
            [Variant 3 Value],
            [Attribute 2 value],
            [Attribute 4 value],
            [Attribute 5 value],
            [Gender],
            [Transaction Qty]
        FROM OPENROWSET
        (
            'Microsoft.ACE.OLEDB.12.0',
            'Excel 12.0;HDR=YES;IMEX=1;Database=E:\New folder (2)\Stock Transfer Data.xlsx',
            'SELECT * FROM [Sheet1$]'
        );

        SET @Transaction_Status = 1;
        SET @Transaction_Message = 'Stock Transfer data loaded successfully';

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;

        SET @Transaction_Status = -1;
        SET @Transaction_Message =
            'Error No: ' + CAST(ERROR_NUMBER() AS VARCHAR(10)) + CHAR(10) +
            'Message: ' + ERROR_MESSAGE() + CHAR(10) +
            'Procedure: ' + ISNULL(ERROR_PROCEDURE(), '') + CHAR(10) +
            'Line: ' + CAST(ERROR_LINE() AS VARCHAR(10));
    END CATCH
END;
GO

--EXEC SP_Load_Stock_Transfer;

--SELECT * FROM Stock_Transfer;

--Closing_Stock Store Procedure

USE [SLSS_Inventory]
GO
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER PROCEDURE dbo.SP_Load_Closing_Stock
(
    @Transaction_Status   INT = -1 OUTPUT,
    @Transaction_Message  VARCHAR(500) = '' OUTPUT
)
AS
BEGIN
    SET NOCOUNT ON;

    BEGIN TRY
        BEGIN TRANSACTION;

        INSERT INTO dbo.Closing_Stock
        (
            [Store],
            [Region],
            [Brand Code],
            [Gender],
            [Category],
            [Broad CAT],
            [Reference Code],
            [Product Code],
            [Unit MRP],
            [Total Stock On Hand],
            [Total MRP Value]
        )
        SELECT
            [Store],
            [Region],
            [Brand Code],
            [Gender],
            [Category],
            [Broad CAT],
            [Reference Code],
            [Product Code],
            [Unit MRP],
            [Total Stock On Hand],
            [Total MRP Value]
        FROM OPENROWSET
        (
            'Microsoft.ACE.OLEDB.12.0',
            'Excel 12.0;HDR=YES;IMEX=1;Database=E:\New folder (2)\Closing Stock.xlsx',
            'SELECT * FROM [Closing Stock$]'
        );

        SET @Transaction_Status = 1;
        SET @Transaction_Message = 'Closing Stock loaded successfully';

        COMMIT TRANSACTION;
    END TRY
    BEGIN CATCH
        ROLLBACK TRANSACTION;

        SET @Transaction_Status = -1;
        SET @Transaction_Message =
            'Error No: ' + CAST(ERROR_NUMBER() AS VARCHAR(10)) + CHAR(10) +
            'Message: ' + ERROR_MESSAGE() + CHAR(10) +
            'Procedure: ' + ISNULL(ERROR_PROCEDURE(), '') + CHAR(10) +
            'Line: ' + CAST(ERROR_LINE() AS VARCHAR(10));
    END CATCH
END;
GO


--EXEC SP_Load_Closing_Stock

--SELECT * FROM Closing_Stock

