CREATE PROCEDURE dbo.GetMemberClaims
  @MemberId varchar(20),
  @Note varchar(200)
AS
BEGIN
  SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note
  FROM dbo.Claims
  WHERE MemberId = @MemberId
    AND Note LIKE '%' + COALESCE(@Note, '') + '%';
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
