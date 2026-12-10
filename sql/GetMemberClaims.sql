CREATE PROCEDURE dbo.GetMemberClaims
  @MemberId varchar(20),
  @Note varchar(200)
AS
BEGIN
  SET NOCOUNT ON;

  DECLARE @NotePattern varchar(402);

  -- Caller must pass the authenticated member id. This procedure does not open a session.
  SET @NotePattern =
    '%' +
    REPLACE(REPLACE(REPLACE(REPLACE(COALESCE(@Note, ''), '\', '\\'), '%', '\%'), '_', '\_'), '[', '\[') +
    '%';

  SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note
  FROM dbo.Claims
  WHERE MemberId = @MemberId
    AND Note LIKE @NotePattern ESCAPE '\';
END
GO

CREATE PROCEDURE dbo.GetAccount
  @AccountId varchar(20)
AS
BEGIN
  SET NOCOUNT ON;

  -- Caller must pass an account id already checked against the authenticated member.
  SELECT AccountId, MemberId, SSN, Balance
  FROM dbo.Accounts
  WHERE AccountId = @AccountId;
END
GO
