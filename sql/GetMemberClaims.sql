CREATE PROCEDURE dbo.GetMemberClaims
  @MemberId varchar(20),
  @Note varchar(200)
AS
BEGIN
  DECLARE @sql nvarchar(max);

  SET @sql = N'SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note ' +
             N'FROM dbo.Claims WHERE MemberId = ''' + @MemberId +
             N''' AND Note LIKE ''%' + @Note + N'%''';

  EXEC(@sql);
END
GO

CREATE PROCEDURE dbo.GetAccount
  @AccountId varchar(20)
AS
BEGIN
  DECLARE @sql nvarchar(400);
  SET @sql = N'SELECT AccountId, MemberId, SSN, Balance FROM dbo.Accounts WHERE AccountId = ''' + @AccountId + N'''';
  EXEC(@sql);
END
GO
