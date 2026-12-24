IF OBJECT_ID(N'dbo.ReadAudit', N'U') IS NULL
BEGIN
  CREATE TABLE dbo.ReadAudit
  (
    ReadAt datetime2 NOT NULL CONSTRAINT DF_ReadAudit_ReadAt DEFAULT (SYSUTCDATETIME()),
    Actor sysname NOT NULL,
    RecordType varchar(20) NOT NULL,
    RecordId varchar(20) NOT NULL
  );
END
GO

IF OBJECT_ID(N'dbo.GetMemberClaims', N'P') IS NOT NULL
  DROP PROCEDURE dbo.GetMemberClaims;
GO

CREATE PROCEDURE dbo.GetMemberClaims
  @MemberId varchar(20),
  @Note varchar(200)
AS
BEGIN
  DECLARE @sql nvarchar(max);
  DECLARE @pattern nvarchar(220);

  SET @pattern = CONCAT(N'%', @Note, N'%');
  SET @sql = N'SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note FROM dbo.Claims WHERE MemberId = @MemberId AND Note LIKE @pattern';

  INSERT INTO dbo.ReadAudit (Actor, RecordType, RecordId)
  VALUES (SUSER_SNAME(), N'claim', @MemberId);

  EXEC sp_executesql
    @sql,
    N'@MemberId varchar(20), @pattern nvarchar(220)',
    @MemberId = @MemberId,
    @pattern = @pattern;
END
GO

IF OBJECT_ID(N'dbo.GetAccount', N'P') IS NOT NULL
  DROP PROCEDURE dbo.GetAccount;
GO

CREATE PROCEDURE dbo.GetAccount
  @AccountId varchar(20),
  @MemberId varchar(20)
AS
BEGIN
  DECLARE @sql nvarchar(400);

  SET @sql = N'SELECT AccountId, MemberId, SSN, Balance FROM dbo.Accounts WHERE AccountId = @AccountId AND MemberId = @MemberId';

  INSERT INTO dbo.ReadAudit (Actor, RecordType, RecordId)
  VALUES (SUSER_SNAME(), N'account', @AccountId);

  EXEC sp_executesql
    @sql,
    N'@AccountId varchar(20), @MemberId varchar(20)',
    @AccountId = @AccountId,
    @MemberId = @MemberId;
END
GO
