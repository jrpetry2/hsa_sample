CREATE PROCEDURE dbo.GetMemberClaims
  @MemberId varchar(20),
  @Note varchar(200)
AS
BEGIN
  DECLARE @Pattern varchar(400);
  SET @Pattern = '%' + COALESCE(@Note, '') + '%';
  EXEC sp_executesql
    N'SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note FROM dbo.Claims WHERE MemberId = @MemberId AND Note LIKE @Pattern',
    N'@MemberId varchar(20), @Pattern varchar(400)',
    @MemberId = @MemberId,
    @Pattern = @Pattern;
END
GO

CREATE PROCEDURE dbo.GetAccount
  @AccountId varchar(20)
AS
BEGIN
  SELECT AccountId, MemberId, SSN, Balance
  FROM dbo.Accounts
  WHERE AccountId = @AccountId;
END
GO
