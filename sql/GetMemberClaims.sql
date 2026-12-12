CREATE PROCEDURE dbo.GetMemberClaims
  @MemberId varchar(20),
  @Note varchar(200)
AS
BEGIN
  DECLARE @sql nvarchar(max);
  DECLARE @pattern nvarchar(220);

  SET @pattern = CONCAT(N'%', @Note, N'%');
  SET @sql = N'SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note FROM dbo.Claims WHERE MemberId = @MemberId AND Note LIKE @pattern';

  EXEC sp_executesql
    @sql,
    N'@MemberId varchar(20), @pattern nvarchar(220)',
    @MemberId = @MemberId,
    @pattern = @pattern;
END
GO

CREATE PROCEDURE dbo.GetAccount
  @AccountId varchar(20)
AS
BEGIN
  DECLARE @sql nvarchar(400);

  SET @sql = N'SELECT AccountId, MemberId, SSN, Balance FROM dbo.Accounts WHERE AccountId = @AccountId';

  EXEC sp_executesql
    @sql,
    N'@AccountId varchar(20)',
    @AccountId = @AccountId;
END
GO
