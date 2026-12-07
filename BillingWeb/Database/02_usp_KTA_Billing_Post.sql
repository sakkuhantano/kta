USE [KTA]
GO
SET ANSI_NULLS ON
GO
SET QUOTED_IDENTIFIER ON
GO

IF OBJECT_ID('dbo.usp_KTA_Billing_Post','P') IS NOT NULL DROP PROCEDURE dbo.usp_KTA_Billing_Post
GO
CREATE PROCEDURE dbo.usp_KTA_Billing_Post
 @CompanyID varchar(10),
 @LocationID varchar(3),
 @UpdateUser varchar(10),
 @Dummy bit = 0,
 @BillingMember dbo.Type_Tbl_C4 READONLY,
 @BillingCard dbo.Type_Tbl_C7 READONLY,
 @BillingMonthly dbo.Type_Tbl_C7 READONLY,
 @CardUnavailableConfirmed bit=0,
 @MonthlyUnavailableConfirmed bit=0
AS
BEGIN
 SET NOCOUNT ON;
 SET XACT_ABORT ON;

 DECLARE @Period smalldatetime,@PeriodKAR smalldatetime,@PeriodCAR smalldatetime,@PrevPeriod smalldatetime,
         @BillDate smalldatetime,@DueDate smalldatetime,@TermDue int,
         @Penalty money,@MinPEC money,@HardCopyCharges money,@PPN money,
         @AcctRate money,@Err varchar(4000);

 SELECT @Period=ActivePeriod FROM dbo.M_Active_Period WHERE AutoNum='KAR'+@CompanyID+@LocationID;
 IF @Period IS NULL
 BEGIN
  RAISERROR('Active KAR billing period was not found.',16,1);
  RETURN;
 END

 SELECT @PeriodKAR=ActivePeriod FROM dbo.M_Active_Period
 WHERE AutoNum='KAR'+@CompanyID+@LocationID;
 IF @PeriodKAR IS NULL OR CONVERT(varchar(6),@PeriodKAR,112)<>CONVERT(varchar(6),@Period,112)
 BEGIN
  RAISERROR('Active KAR billing period changed; reload and validate source files.',16,1);
  RETURN;
 END

 SELECT @PeriodCAR=ActivePeriod FROM dbo.M_Active_Period
 WHERE AutoNum='KCAR'+@CompanyID+@LocationID;
 IF @PeriodCAR IS NULL
 BEGIN
  RAISERROR('Active CAR period was not found.',16,1);
  RETURN;
 END

 SELECT @TermDue=CAST(Term AS int),@Penalty=Penalty,@MinPEC=ISNULL(MinPEC,0),
        @HardCopyCharges=ISNULL(HardCopyCharges,0)
 FROM dbo.KTA_M_Penalty WHERE CompanyID=@CompanyID AND LocationID=@LocationID;
 IF @TermDue IS NULL
 BEGIN
  RAISERROR('KTA_M_Penalty not found.',16,1);
  RETURN;
 END

 SELECT TOP 1 @AcctRate=AcctRate FROM dbo.M_Rate
 WHERE CONVERT(varchar(6),[Date],112)=CONVERT(varchar(6),@PeriodCAR,112)
 ORDER BY [Date];
 IF @AcctRate IS NULL
 BEGIN
  RAISERROR('M_Rate for active CAR period was not found.',16,1);
  RETURN;
 END

 -- VB6 requires telephone billing rows for the last day of the month before KAR-1.
 IF NOT EXISTS(SELECT 1 FROM dbo.KTA_T_BillingPhone
               WHERE CONVERT(varchar(8),BillDate,112)=
                     CONVERT(varchar(8),DATEADD(day,-1,DATEADD(month,-1,DATEADD(day,1,@Period))),112))
 BEGIN
  RAISERROR('Telephone billing source is missing for the required prior period.',16,1);
  RETURN;
 END


 DECLARE @Validation TABLE(ValidationStatus int,ValidationMessage varchar(2000),ActivePeriod smalldatetime);
 INSERT @Validation EXEC dbo.usp_KTA_Billing_Validate @CompanyID,@LocationID,@BillingMember,@BillingCard,@BillingMonthly,@CardUnavailableConfirmed,@MonthlyUnavailableConfirmed;
 IF NOT EXISTS(SELECT 1 FROM @Validation WHERE ValidationStatus=1)
 BEGIN
  DECLARE @ValidationError varchar(2000);
  SELECT @ValidationError=ISNULL(ValidationMessage,'Billing source validation failed.') FROM @Validation;
  RAISERROR('%s',16,1,@ValidationError);
  RETURN;
 END

 IF CONVERT(varchar(6),@Period,112)<>CONVERT(varchar(6),@PeriodCAR,112)
 BEGIN
  RAISERROR('Process can be done after EOM: active KAR and KCAR periods are not the same.',16,1);
  RETURN;
 END

 DECLARE @BillDateDay tinyint;
 SELECT @BillDateDay=BillDate FROM dbo.KTA_M_Penalty
 WHERE CompanyID=@CompanyID AND LocationID=@LocationID;
 IF @BillDateDay IS NULL OR @BillDateDay=0
 BEGIN
  RAISERROR('KTA_M_Penalty.BillDate is not configured.',16,1);
  RETURN;
 END
 SET @BillDate=DATEADD(day,@BillDateDay-1,DATEADD(month,DATEDIFF(month,0,@Period),0));
 SET @DueDate=DATEADD(day,@TermDue-1,@BillDate);
 SET @PrevPeriod=DATEADD(day,-1,DATEADD(month,DATEDIFF(month,0,@Period),0));

 BEGIN TRANSACTION;
 BEGIN TRY

   IF EXISTS(SELECT 1 FROM dbo.KTA_T_ProcessBilling WHERE CompanyID=@CompanyID
             AND LocationID=@LocationID AND Period=CONVERT(varchar(6),@PeriodCAR,112))
      RAISERROR('Billing period has already been processed.',16,1);

   -- PPN follows the legacy VB6 constant: Private Const PPN As Double = (11 / 100).
   -- Keep this hardcoded for now; move to configuration only when the legacy source is intentionally changed.
   SET @PPN = 0.11;

   -- The number is generated only during posting, inside this transaction.
   -- Required convention: dbo.sp_GetGenerateAutoNumID 'arkta', KBI+Company+Location.
   -- This block is intentionally isolated so preview never consumes a number.
   CREATE TABLE #Units(
      RowID int NOT NULL PRIMARY KEY,
      UnitNo varchar(5) NOT NULL,OwnerID varchar(10) NOT NULL,CurrencyID varchar(3) NOT NULL,
      Area money NOT NULL,MaintenanceFee money NOT NULL,SinkingFund money NOT NULL,
      SendHardCopy varchar(1) NULL,HandOverDate smalldatetime NULL,
      Previous money NOT NULL,Payment money NOT NULL
   );
   CREATE UNIQUE NONCLUSTERED INDEX IX_Units_UnitNo ON #Units(UnitNo);

   /*
     Aggregate payments separately. Payment stays zero for units with no rows,
     avoiding an outer join against the multi-million-row outstanding detail.
   */
   CREATE TABLE #UnitPayment
   (
      CompanyID varchar(10) NOT NULL,
      LocationID varchar(3) NOT NULL,
      UnitNo varchar(5) NOT NULL,
      Payment money NOT NULL,
      PRIMARY KEY CLUSTERED(CompanyID,LocationID,UnitNo)
   );

   INSERT #UnitPayment(CompanyID,LocationID,UnitNo,Payment)
   SELECT h.CompanyID,h.LocationID,h.UnitNo,
          SUM(CASE WHEN d.RefNo='-' THEN 0 ELSE d.Amount END) Payment
   FROM dbo.KTA_T_D_Outstanding d
   INNER JOIN dbo.vw_KTA_T_H_Outstanding h ON h.KeyHD=d.KeyHD
   WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
     AND h.TxType IN ('W','B') AND h.LocationNo=''
     AND d.RecordType IN ('3','4','5') AND d.RefNo<>'' AND d.RefDate<=h.EndDate
     AND ((h.TxType='W' AND CONVERT(varchar(6),h.DocumentDate,112)=CONVERT(varchar(6),h.PrevPeriod,112)
           AND CONVERT(varchar(6),d.RefDate,112)>=CONVERT(varchar(6),h.PrevPeriod,112))
       OR (h.TxType='W' AND CONVERT(varchar(6),h.DocumentDate,112)<CONVERT(varchar(6),h.PrevPeriod,112)
           AND d.RefDate>=h.StartDate)
       OR (h.TxType='B' AND d.RefDate>=h.StartDate))
   GROUP BY h.CompanyID,h.LocationID,h.UnitNo;

   INSERT #Units(RowID,UnitNo,OwnerID,CurrencyID,Area,MaintenanceFee,SinkingFund,SendHardCopy,
                 HandOverDate,Previous,Payment)
   SELECT ROW_NUMBER() OVER(ORDER BY u.UnitNo),u.UnitNo,u.OwnerID,r.CurrencyID,r.Area,r.MaintenanceFee,r.SinkingFund,
          u.SendHardCopy,u.HandOverDate,pb.NewBalance,0
   FROM dbo.KTA_M_Unit u
   INNER JOIN dbo.KTA_M_RoomType r ON r.CompanyID=u.CompanyID AND r.LocationID=u.LocationID
                                  AND r.RoomType=u.RoomType
   INNER JOIN dbo.KTA_T_H_Billing pb ON pb.CompanyID=u.CompanyID AND pb.LocationID=u.LocationID
                                    AND pb.UnitNo=u.UnitNo
                                    AND CONVERT(varchar(6),pb.BillDate,112)=CONVERT(varchar(6),@PrevPeriod,112)
   WHERE u.CompanyID=@CompanyID AND u.LocationID=@LocationID
     AND u.Tower<>'' AND u.OwnerID<>'';

   /* Only matching units are updated; unmatched rows retain Payment=0. */
   UPDATE u
      SET Payment=p.Payment
   FROM #Units u
   INNER JOIN #UnitPayment p ON p.CompanyID=@CompanyID
                            AND p.LocationID=@LocationID
                            AND p.UnitNo=u.UnitNo;

   /*
     Load LPC source rows once for all eligible units.
     This is the set-based equivalent of sp_KTA_selectLPC, avoiding 2,700
     separate stored-procedure executions while retaining its filters/order.
   */
   CREATE TABLE #BillingMember(RowNo int IDENTITY(1,1),UnitNo varchar(5),DateTrans smalldatetime,[Description] varchar(100),Amount money);
   INSERT #BillingMember(UnitNo,DateTrans,[Description],Amount) SELECT LTRIM(RTRIM(C1)),CONVERT(smalldatetime,C2,120),C3,CONVERT(money,C4) FROM @BillingMember;
   CREATE TABLE #BillingCard(RowNo int IDENTITY(1,1),ChargingCardName varchar(100),ChargingCardNo varchar(100),Currency varchar(3),TotalPowerCost money,TotalPowerConsumption decimal(18,4),PeriodFrom smalldatetime,PeriodThru smalldatetime);
   INSERT #BillingCard(ChargingCardName,ChargingCardNo,Currency,TotalPowerCost,TotalPowerConsumption,PeriodFrom,PeriodThru) SELECT LTRIM(RTRIM(C1)),C2,C3,CONVERT(money,C4),CASE WHEN ISNULL(C5,'')='' THEN NULL ELSE CONVERT(decimal(18,4),C5) END,CONVERT(smalldatetime,C6,120),CONVERT(smalldatetime,C7,120) FROM @BillingCard;
   CREATE TABLE #BillingMonthly(RowNo int IDENTITY(1,1),DriverAccount varchar(100),SubtotalAmount money,SubtotalPowerUsage decimal(18,4),PeriodFrom smalldatetime,PeriodThru smalldatetime);
   INSERT #BillingMonthly(DriverAccount,SubtotalAmount,SubtotalPowerUsage,PeriodFrom,PeriodThru) SELECT LTRIM(RTRIM(C1)),CONVERT(money,C2),CASE WHEN ISNULL(C3,'')='' THEN NULL ELSE CONVERT(decimal(18,4),C3) END,CONVERT(smalldatetime,C4,120),CONVERT(smalldatetime,C5,120) FROM @BillingMonthly;

   DECLARE @LPCPeriodText varchar(6),@LPCDueCutoff smalldatetime;
   SET @LPCPeriodText=CONVERT(varchar(6),@Period,112);
   SET @LPCDueCutoff=DATEADD(day,-1,CAST(@LPCPeriodText+
       RIGHT('00'+CAST(@BillDateDay AS varchar(2)),2) AS smalldatetime));

   /*
     Pre-aggregate qualifying outstanding documents once.
     OwnerID is part of the key to preserve the correlated EXISTS semantics
     when a document number/TxType is associated with different owners.
   */
   CREATE TABLE #LPCEligibleDocument
   (
      CompanyID varchar(10) NOT NULL,
      LocationID varchar(3) NOT NULL,
      DocumentNo varchar(10) NOT NULL,
      TxType varchar(1) NOT NULL,
      OwnerID varchar(10) NOT NULL,
      PRIMARY KEY CLUSTERED(CompanyID,LocationID,DocumentNo,TxType,OwnerID)
   );

   INSERT #LPCEligibleDocument(CompanyID,LocationID,DocumentNo,TxType,OwnerID)
   SELECT a.CompanyID,a.LocationID,a.DocumentNo,a.TxType,a.OwnerID
   FROM dbo.KTA_T_H_Outstanding a
   INNER JOIN dbo.KTA_T_D_Outstanding b ON b.KeyHD=a.KeyHD
   WHERE a.CompanyID=@CompanyID AND a.LocationID=@LocationID
     AND b.RefNo<>''
     AND a.DueDate<=@LPCDueCutoff
     AND CASE WHEN b.RecordType='1' THEN b.RefDate ELSE b.RKDate END<=a.DueDate
     AND CASE WHEN b.RecordType='1' THEN b.RefDate ELSE b.RKDate END<=@LPCDueCutoff
   GROUP BY a.CompanyID,a.LocationID,a.DocumentNo,a.TxType,a.OwnerID
   HAVING SUM(CASE WHEN b.RecordType='1' THEN b.Amount ELSE -b.Amount END)>0;

   CREATE TABLE #LPC(
      KeyHD int,DocumentNo varchar(10),DocumentDate smalldatetime,DueDate smalldatetime,
      IncomeCode varchar(3),CurrencyID varchar(3),UnitNo varchar(10),OwnerID varchar(10),
      RecordType varchar(2),RefNo varchar(10),RKDate smalldatetime,
      Amount money,StartDate smalldatetime,EndDate smalldatetime
   );

   INSERT #LPC
   SELECT h.KeyHD,h.DocumentNo,h.DocumentDate,h.DueDate,h.IncomeCode,h.CurrencyID,h.UnitNo,h.OwnerID,
          d.RecordType,d.RefNo,d.RKDate,d.Amount,
          CAST(CONVERT(varchar(6),@PrevPeriod,112)+RIGHT('00'+CAST(
             CASE WHEN @LPCPeriodText<=CONVERT(varchar(6),z1.StartingNewBilling,112)
                  THEN z1.PreviousBillDate ELSE z1.BillDate END AS varchar(2)),2) AS smalldatetime),
          DATEADD(day,-1,CAST(@LPCPeriodText+RIGHT('00'+CAST(z1.BillDate AS varchar(2)),2) AS smalldatetime))
   FROM dbo.KTA_T_H_Outstanding h
   INNER JOIN dbo.KTA_T_D_Outstanding d ON d.KeyHD=h.KeyHD
   INNER JOIN (
       dbo.KTA_M_Owner x
       INNER JOIN dbo.KTA_M_Unit y
         ON x.CompanyID=y.CompanyID AND x.LocationID=y.LocationID AND x.OwnerID=y.OwnerID
   ) ON y.CompanyID=h.CompanyID AND y.LocationID=h.LocationID AND y.UnitNo=h.UnitNo
   INNER JOIN dbo.KTA_M_Penalty z1 ON z1.CompanyID=h.CompanyID AND z1.LocationID=h.LocationID
   INNER JOIN #Units eligible ON eligible.UnitNo=h.UnitNo
   INNER JOIN #LPCEligibleDocument eligibleDoc
     ON eligibleDoc.CompanyID=h.CompanyID
    AND eligibleDoc.LocationID=h.LocationID
    AND eligibleDoc.DocumentNo=h.DocumentNo
    AND eligibleDoc.TxType=h.TxType
    AND eligibleDoc.OwnerID=h.OwnerID
   WHERE x.Penalty='y'
     AND h.CompanyID=@CompanyID AND h.LocationID=@LocationID
     AND (h.PaidDate='' OR CONVERT(varchar(6),h.PaidDate,112)=CONVERT(varchar(6),@PrevPeriod,112))
     AND d.RefNo<>''
;

   CREATE CLUSTERED INDEX IX_LPC_Unit_KeyHD ON #LPC(UnitNo,KeyHD,RecordType,RKDate);

   /*
     Set-based LPC calculation.
     - Build the legacy C_Break groups by UnitNo + KeyHD.
     - Calculate each RecordType=4 balance from the ordered rows preceding it.
     - Calculate the group-end penalty and the legacy AIR exception.
     - Emit one PEC per unit, matching the VB6 end-of-unit boundary.
     SQL Server 2008 compatible: no ordered SUM() OVER() is used.
   */
   DECLARE @LPCMonth int,@LPCPeriod1 smalldatetime;
   SET @LPCMonth=DAY(@PrevPeriod);
   SET @LPCPeriod1=CASE WHEN MONTH(@Period)=3
                        THEN DATEADD(day,1,DATEADD(month,DATEDIFF(month,0,@Period),0))
                        ELSE @PrevPeriod END;

   SELECT
      DENSE_RANK() OVER(PARTITION BY l.UnitNo ORDER BY l.KeyHD) AS GroupNo,
      ROW_NUMBER() OVER
      (
        PARTITION BY l.UnitNo,l.KeyHD
        ORDER BY CASE WHEN l.RecordType='1' THEN 1
                      WHEN l.RecordType='3' THEN 2 ELSE 3 END,
                 l.RKDate,l.RefNo,l.RecordType
      ) AS GroupRowNo,
      l.*
   INTO #LPCOrdered
   FROM #LPC l;

   CREATE UNIQUE CLUSTERED INDEX IX_LPCOrdered_Group
     ON #LPCOrdered(UnitNo,KeyHD,GroupRowNo);

   SELECT o.UnitNo,o.KeyHD,MAX(o.GroupNo) GroupNo,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.Amount END) InitialAmount,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.DocumentNo END) DocumentNo,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.DocumentDate END) DocumentDate,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.DueDate END) DueDate,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.IncomeCode END) IncomeCode,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.CurrencyID END) CurrencyID,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.OwnerID END) OwnerID,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.StartDate END) StartDate,
          MAX(CASE WHEN o.GroupRowNo=1 THEN o.EndDate END) EndDate
   INTO #LPCGroup
   FROM #LPCOrdered o
   GROUP BY o.UnitNo,o.KeyHD;

   ALTER TABLE #LPCGroup ADD EndBalance money NULL;

   UPDATE g
      SET EndBalance=g.InitialAmount-ISNULL(x.DeductionAmount,0)
   FROM #LPCGroup g
   OUTER APPLY
   (
      SELECT SUM(o.Amount) DeductionAmount
      FROM #LPCOrdered o
      WHERE o.UnitNo=g.UnitNo AND o.KeyHD=g.KeyHD
        AND o.RecordType<>'1' AND o.RKDate<=o.EndDate
   ) x;

   CREATE UNIQUE CLUSTERED INDEX IX_LPCGroup_Unit_Group
     ON #LPCGroup(UnitNo,GroupNo);

   CREATE TABLE #LPCCalc
   (
      UnitNo varchar(10) NOT NULL,
      GroupNo int NOT NULL,
      KeyHD int NOT NULL,
      BillingNo varchar(10) NOT NULL,
      IncomeCode varchar(3) NOT NULL,
      SeqNo int NOT NULL,
      BillDate smalldatetime NOT NULL,
      DueDate smalldatetime NOT NULL,
      OwnerID varchar(10) NOT NULL,
      CurrencyID varchar(3) NOT NULL,
      BillAmount money NOT NULL,
      CalDay int NOT NULL,
      CalMonth int NOT NULL,
      CalAmount money NOT NULL,
      CalPersen money NOT NULL,
      Charges money NOT NULL,
      RKDate smalldatetime NULL
   );

   ;WITH QualifiedRows AS
   (
      SELECT r.UnitNo,r.GroupNo,r.KeyHD,g.DocumentNo,g.IncomeCode,
             g.DocumentDate,g.DueDate,g.OwnerID,g.CurrencyID,g.StartDate,g.EndDate,
             r.GroupRowNo,r.Amount,r.RKDate,
             ROW_NUMBER() OVER
             (
               PARTITION BY r.UnitNo,r.KeyHD
               ORDER BY r.GroupRowNo
             ) SeqNo,
             b.BalanceBefore
      FROM #LPCOrdered r
      INNER JOIN #LPCGroup g
        ON g.UnitNo=r.UnitNo AND g.KeyHD=r.KeyHD
      CROSS APPLY
      (
         SELECT g.InitialAmount-ISNULL(SUM(p.Amount),0) BalanceBefore
         FROM #LPCOrdered p
         WHERE p.UnitNo=r.UnitNo AND p.KeyHD=r.KeyHD
           AND p.GroupRowNo<r.GroupRowNo
           AND p.RecordType<>'1' AND p.RKDate<=p.EndDate
      ) b
      WHERE r.RecordType='4'
        AND r.RKDate>=g.StartDate AND r.RKDate<=g.EndDate
        AND r.RKDate>g.DueDate
   )
   INSERT #LPCCalc
   (UnitNo,GroupNo,KeyHD,BillingNo,IncomeCode,SeqNo,BillDate,DueDate,OwnerID,CurrencyID,
    BillAmount,CalDay,CalMonth,CalAmount,CalPersen,Charges,RKDate)
   SELECT UnitNo,GroupNo,KeyHD,DocumentNo,IncomeCode,SeqNo,DocumentDate,DueDate,OwnerID,CurrencyID,
          CASE WHEN BalanceBefore>Amount THEN Amount ELSE BalanceBefore END,
          DATEDIFF(day,StartDate,RKDate)+1,@LPCMonth,
          CASE WHEN BalanceBefore>Amount THEN Amount ELSE BalanceBefore END,
          @Penalty,
          ROUND((DATEDIFF(day,StartDate,RKDate)+1.0)/NULLIF(@LPCMonth,0)*
                (CASE WHEN BalanceBefore>Amount THEN Amount ELSE BalanceBefore END)*(@Penalty/100.0),0),
          RKDate
   FROM QualifiedRows;

   /* Group-end penalty: one last calculation row when the remaining balance is chargeable. */
   INSERT #LPCCalc
   (UnitNo,GroupNo,KeyHD,BillingNo,IncomeCode,SeqNo,BillDate,DueDate,OwnerID,CurrencyID,
    BillAmount,CalDay,CalMonth,CalAmount,CalPersen,Charges,RKDate)
   SELECT g.UnitNo,g.GroupNo,g.KeyHD,g.DocumentNo,g.IncomeCode,ISNULL(q.QualifiedCount,0)+1,
          g.DocumentDate,g.DueDate,g.OwnerID,g.CurrencyID,
          g.EndBalance,DATEDIFF(day,g.StartDate,g.EndDate)+1,@LPCMonth,
          g.EndBalance,@Penalty,
          ROUND(g.EndBalance*(DATEDIFF(day,g.StartDate,g.EndDate)+1.0)/
                NULLIF(@LPCMonth,0)*(@Penalty/100.0),0),
          NULL
   FROM #LPCGroup g
   OUTER APPLY
   (
      SELECT COUNT(*) QualifiedCount
      FROM #LPCCalc c
      WHERE c.UnitNo=g.UnitNo AND c.GroupNo=g.GroupNo
   ) q
   WHERE g.EndBalance>0
     AND CONVERT(varchar(6),g.DueDate,112)<=CONVERT(varchar(6),@LPCPeriod1,112);

   /*
     VB6 saves the first negative AIR group (202511) at a KeyHD boundary,
     then evaluates its special charge at the final KeyHD boundary.
   */
   ;WITH AirCandidates AS
   (
      SELECT g.UnitNo,g.EndBalance SavedAmount,g.IncomeCode SavedIncomeCode,
             ROW_NUMBER() OVER(PARTITION BY g.UnitNo ORDER BY g.GroupNo) rn
      FROM #LPCGroup g
      WHERE g.EndBalance<0 AND g.IncomeCode='AIR'
        AND CONVERT(varchar(6),g.DocumentDate,112)='202511'
        AND g.GroupNo<
            (SELECT MAX(g2.GroupNo) FROM #LPCGroup g2 WHERE g2.UnitNo=g.UnitNo)
   )
   SELECT UnitNo,SavedAmount,SavedIncomeCode
   INTO #LPCSavedAir
   FROM AirCandidates
   WHERE rn=1;

   ;WITH LastCharge AS
   (
      SELECT c.UnitNo,c.Charges,
             ROW_NUMBER() OVER
             (PARTITION BY c.UnitNo ORDER BY c.GroupNo DESC,c.SeqNo DESC) rn
      FROM #LPCCalc c
   )
   SELECT UnitNo,Charges
   INTO #LPCLastCharge
   FROM LastCharge
   WHERE rn=1;

   ;WITH LastRK AS
   (
      SELECT c.UnitNo,c.RKDate,
             ROW_NUMBER() OVER
             (PARTITION BY c.UnitNo ORDER BY c.GroupNo DESC,c.SeqNo DESC) rn
      FROM #LPCCalc c
      WHERE c.RKDate IS NOT NULL
   )
   SELECT UnitNo,RKDate
   INTO #LPCLastRK
   FROM LastRK
   WHERE rn=1;

   SELECT UnitNo,MAX(GroupNo) GroupNo
   INTO #LPCLastGroup
   FROM #LPCGroup
   GROUP BY UnitNo;

   /* Special AIR row is appended after all normal calculations for the final KeyHD. */
   INSERT #LPCCalc
   (UnitNo,GroupNo,KeyHD,BillingNo,IncomeCode,SeqNo,BillDate,DueDate,OwnerID,CurrencyID,
    BillAmount,CalDay,CalMonth,CalAmount,CalPersen,Charges,RKDate)
   SELECT g.UnitNo,g.GroupNo,g.KeyHD,g.DocumentNo,a.SavedIncomeCode,
          ISNULL(s.LastSeqNo,0)+1,g.DocumentDate,g.DueDate,g.OwnerID,g.CurrencyID,
          a.SavedAmount,DATEDIFF(day,g.StartDate,r.RKDate)+1,@LPCMonth,
          a.SavedAmount,@Penalty,
          ROUND(a.SavedAmount*(DATEDIFF(day,g.StartDate,r.RKDate)+1.0)/
                NULLIF(@LPCMonth,0)*(@Penalty/100.0),0),
          r.RKDate
   FROM #LPCLastGroup lg
   INNER JOIN #LPCGroup g ON g.UnitNo=lg.UnitNo AND g.GroupNo=lg.GroupNo
   INNER JOIN #LPCSavedAir a ON a.UnitNo=g.UnitNo
   INNER JOIN #LPCLastCharge c ON c.UnitNo=g.UnitNo AND c.Charges<>0
   INNER JOIN #LPCLastRK r ON r.UnitNo=g.UnitNo
   OUTER APPLY
   (
      SELECT MAX(x.SeqNo) LastSeqNo
      FROM #LPCCalc x
      WHERE x.UnitNo=g.UnitNo AND x.GroupNo=g.GroupNo
   ) s
   WHERE a.SavedAmount<0;

   /* Persist LPC calculation detail set-wise for the complete billing batch. */
   INSERT dbo.KTA_T_ProcessBilling_Calculation
   (CompanyID,LocationID,Period,UnitNo,BillingNo,IncomeCode,SeqNo,BillDate,DueDate,OwnerID,CurrencyID,
    BillAmount,CalDay,CalMonth,CalAmount,CalPersen,Charges,UpdateUser,UpdateDate)
   SELECT @CompanyID,@LocationID,CONVERT(varchar(6),@PeriodCAR,112),UnitNo,BillingNo,IncomeCode,SeqNo,
          BillDate,DueDate,OwnerID,CurrencyID,BillAmount,CalDay,CalMonth,CalAmount,CalPersen,Charges,
          @UpdateUser,GETDATE()
   FROM #LPCCalc;

   /* VB6 emits one PEC after the complete unit's LPC groups have been processed. */
   SELECT g.UnitNo,SUM(ISNULL(c.Charges,0)) TotalPenalty
   INTO #LPC_PEC
   FROM #LPCGroup g
   LEFT JOIN #LPCCalc c ON c.UnitNo=g.UnitNo AND c.GroupNo=g.GroupNo
   GROUP BY g.UnitNo
   HAVING SUM(ISNULL(c.Charges,0))>@MinPEC;

   CREATE UNIQUE CLUSTERED INDEX IX_LPC_PEC_Unit ON #LPC_PEC(UnitNo);

   DECLARE @RowID int,@MaxRowID int;
   SELECT @RowID=1,@MaxRowID=COUNT(*) FROM #Units;

   WHILE @RowID<=@MaxRowID
   BEGIN
      DECLARE @UnitNo varchar(5),@OwnerID varchar(10),@CurrencyID varchar(3),
              @Area money,@MFee money,@SFund money,@SendHardCopy varchar(1),
              @HandOverDate smalldatetime,@Previous money,@Payment money,
              @KeyHD int,@BillingNo varchar(10),@Seq int,@Total money;

      SELECT @UnitNo=UnitNo,@OwnerID=OwnerID,@CurrencyID=CurrencyID,@Area=Area,
             @MFee=MaintenanceFee,@SFund=SinkingFund,@SendHardCopy=SendHardCopy,
             @HandOverDate=HandOverDate,@Previous=Previous,@Payment=Payment
      FROM #Units WHERE RowID=@RowID;

      IF @Dummy=1
      BEGIN
        -- Dummy IDs are deterministic within the rolled-back preview transaction.
        -- Never call the production autonumber generator for a dummy statement.
        SET @BillingNo='D'+RIGHT('000000000'+CONVERT(varchar(9),@RowID),9);
      END
      ELSE
      BEGIN
        DECLARE @AutoNumResult TABLE(ID varchar(10),SeqNo int);
        DECLARE @AutoNum varchar(20);
        SET @AutoNum='KBI'+@CompanyID+@LocationID;
        INSERT INTO @AutoNumResult
        EXECUTE dbo.sp_GetGenerateAutoNumID 'arkta',@AutoNum,1;
        SELECT @BillingNo=ID FROM @AutoNumResult;
        IF ISNULL(@BillingNo,'')='' RAISERROR('Failed to generate BillingNo.',16,1);
      END

      INSERT dbo.KTA_T_H_Billing(CompanyID,LocationID,BillingNo,UnitNo,BillDate,DueDate,
        CurrencyID,Previous,Payment,NewBilling,NewBalance,PrintCode,RePrint,UpdateUser,UpdateDate)
      VALUES(@CompanyID,@LocationID,@BillingNo,@UnitNo,@BillDate,@DueDate,@CurrencyID,
        @Previous,@Payment,0,0,0,0,@UpdateUser,GETDATE());
      SET @KeyHD=SCOPE_IDENTITY();
      SET @Seq=0; SET @Total=0;

      SET @Seq=@Seq+1;
      INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
      VALUES(@KeyHD,@Seq,'MFE',@Area*(@MFee+@SFund),'','19000101','',NULL);
      SET @Total=@Total+@Area*(@MFee+@SFund);

      IF @SendHardCopy='Y'
      BEGIN
        SET @Seq=@Seq+1;
        INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
        VALUES(@KeyHD,@Seq,'PHC',@HardCopyCharges,'','19000101','',NULL);
        SET @Total=@Total+@HardCopyCharges;
      END

      INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
      SELECT @KeyHD,@Seq+ROW_NUMBER() OVER(ORDER BY d.RefDate,d.RefNo),
             h.IncomeCode,d.Amount,d.RefNo,d.RefDate,'',NULL
      FROM dbo.KTA_T_H_Outstanding h
      INNER JOIN dbo.KTA_T_D_Outstanding d ON d.KeyHD=h.KeyHD
      WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID AND h.UnitNo=@UnitNo
        AND h.TxType='W' AND h.LocationNo=''
        AND d.RecordType='1'
        AND CONVERT(varchar(6),h.DocumentDate,112)=CONVERT(varchar(6),@PrevPeriod,112);
      SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
      FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;

      INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
      SELECT @KeyHD,@Seq+ROW_NUMBER() OVER(ORDER BY Period,Description),
             IncomeCode,Amount+VAT,'','19000101','',Description
      FROM dbo.KTA_T_CollectCall
      WHERE CompanyID=@CompanyID AND LocationID=@LocationID AND UnitNo=@UnitNo
        AND CONVERT(varchar(6),Period,112)=CONVERT(varchar(6),@PrevPeriod,112);
      SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
      FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;

      INSERT dbo.KTA_T_D_Billing_Phone(KeyHD,PhoneNo,Fee,Local,SLJJ,International,Airtime,JaPaTi,SubTotal,
        Pulsa_Local,Pulsa_SLJJ,BeaAdmin,PPN,Other,Total)
      SELECT @KeyHD,p.PhoneNo,p.Fee,p.Local,p.SLJJ,p.International,p.Airtime,p.JaPaTi,
        p.Fee+p.Local+p.SLJJ+p.International+p.Airtime+p.JaPaTi,
        p.Pulsa_Local,p.Pulsa_SLJJ,
        ROUND((p.Fee+p.Local+p.SLJJ+p.International+p.Airtime+p.JaPaTi)/9,0),
        ROUND(((p.Fee+p.Local+p.SLJJ+p.International+p.Airtime+p.JaPaTi)+
              ROUND((p.Fee+p.Local+p.SLJJ+p.International+p.Airtime+p.JaPaTi)/9,0))*0,0),
        0,0
      FROM dbo.KTA_T_BillingPhone p
      WHERE p.UnitNo=@UnitNo
        AND CONVERT(varchar(8),p.BillDate,112)=CONVERT(varchar(8),
             DATEADD(day,-1,DATEADD(month,-1,DATEADD(day,1,@Period))),112);

      UPDATE bp SET PPN=ROUND((bp.SubTotal+bp.BeaAdmin)*ISNULL(@PPN,0),0),
                    Total=bp.SubTotal+bp.BeaAdmin+ROUND((bp.SubTotal+bp.BeaAdmin)*ISNULL(@PPN,0),0)+bp.Other
      FROM dbo.KTA_T_D_Billing_Phone bp WHERE bp.KeyHD=@KeyHD;
      INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
      SELECT @KeyHD,@Seq+ROW_NUMBER() OVER(ORDER BY PhoneNo),'TEC',Total,'','19000101',PhoneNo,''
      FROM dbo.KTA_T_D_Billing_Phone WHERE KeyHD=@KeyHD;
      SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
      FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;

      INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
      SELECT @KeyHD,@Seq+ROW_NUMBER() OVER(ORDER BY DateTrans,[Description],RowNo),'PCR',Amount,'','19000101','',LEFT([Description],100)
      FROM  #BillingMember WHERE UnitNo=@UnitNo
        AND DateTrans>=DATEADD(month,DATEDIFF(month,0,@Period),0)
        AND DateTrans<DATEADD(month,DATEDIFF(month,0,@Period)+1,0);
      SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
      FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;

      IF EXISTS(SELECT 1 FROM #BillingCard)
      BEGIN
        INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
        SELECT @KeyHD,@Seq+ROW_NUMBER() OVER(ORDER BY RowNo),'ELV',ROUND(TotalPowerCost,0),'','19000101','',
               'Electricity Reimbursement for EV Charging EV-2, Usage Period '+
               DATENAME(month,PeriodFrom)+', '+CAST(YEAR(PeriodFrom) AS varchar)
        FROM #BillingCard WHERE ChargingCardName=@UnitNo;
        SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
        FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;
      END

      IF EXISTS(SELECT 1 FROM #BillingMonthly)
      BEGIN
        INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
        SELECT @KeyHD,@Seq+ROW_NUMBER() OVER(ORDER BY RowNo),'ELV',ROUND(SubtotalAmount,0),'','19000101','',
               'Electricity Reimbursement for EV Charging EV-1, Usage Period '+
               DATENAME(month,PeriodFrom)+', '+CAST(YEAR(PeriodFrom) AS varchar)
        FROM #BillingMonthly WHERE DriverAccount=@UnitNo;
        SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
        FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;
      END

      IF @HandOverDate<>'19000101' AND CONVERT(varchar(6),@HandOverDate,112)<CONVERT(varchar(6),@PeriodCAR,112)
      BEGIN
        INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
        SELECT @KeyHD,@Seq+ROW_NUMBER() OVER(ORDER BY d.KeyHD),'ELC',d.Amount,'','19000101','',
               'Electricity Reimbursement, usage period '+DATENAME(month,h.BillDate)+', '+CAST(YEAR(h.BillDate) AS varchar)
        FROM dbo.AR_T_H_Billing h INNER JOIN dbo.AR_T_D_Billing d ON d.KeyHD=h.KeyHD
        WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
          AND CONVERT(varchar(6),h.BillDate,112)=CONVERT(varchar(6),@PrevPeriod,112)
          AND h.TenantID=@UnitNo AND d.IncomeCode='elc'
          AND h.Cancel='n' AND h.Flag='' AND h.SendNo<>'';
        SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
        FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;

        INSERT dbo.KTA_T_D_Billing(KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
        SELECT @KeyHD,@Seq+ROW_NUMBER() OVER (ORDER BY d.KeyHD),'AIR',d.Amount,'','19000101','',
               'Water Reimbursement, usage period '+DATENAME(month,h.BillDate)+', '+CAST(YEAR(h.BillDate) AS varchar)
        FROM dbo.AR_T_H_Billing h INNER JOIN dbo.AR_T_D_Billing d ON d.KeyHD=h.KeyHD
        WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
          AND CONVERT(varchar(6),h.BillDate,112)=CONVERT(varchar(6),@PrevPeriod,112)
          AND h.TenantID=@UnitNo AND d.IncomeCode='air'
          AND h.Cancel='n' AND h.Flag='' AND h.SendNo<>'';
        SELECT @Seq=ISNULL(MAX(SeqNo),@Seq),@Total=@Total+ISNULL(SUM(Amount),0)
        FROM dbo.KTA_T_D_Billing WHERE KeyHD=@KeyHD;
      END

      /* LPC detail calculations were prepared once for all units above. */
      INSERT dbo.KTA_T_D_Billing
      (KeyHD,SeqNo,IncomeCode,Amount,InvoiceNo,InvoiceDate,PhoneNo,Description)
      SELECT @KeyHD,@Seq+1,'PEC',TotalPenalty,'','19000101','',''
      FROM #LPC_PEC
      WHERE UnitNo=@UnitNo;

      SELECT @Seq=@Seq+COUNT(*),
             @Total=@Total+ISNULL(SUM(TotalPenalty),0)
      FROM #LPC_PEC
      WHERE UnitNo=@UnitNo;

      UPDATE dbo.KTA_T_H_Billing
      SET NewBilling=@Total,NewBalance=Previous+@Total-Payment
      WHERE KeyHD=@KeyHD;

      SET @RowID=@RowID+1;
   END

   DROP TABLE #LPC_PEC;
   DROP TABLE #UnitPayment;
   DROP TABLE #LPCEligibleDocument;
   DROP TABLE #LPCLastGroup;
   DROP TABLE #LPCLastRK;
   DROP TABLE #LPCLastCharge;
   DROP TABLE #LPCSavedAir;
   DROP TABLE #LPCCalc;
   DROP TABLE #LPCGroup;
   DROP TABLE #LPCOrdered;
   DROP TABLE #LPC;
   DROP TABLE #Units;
   DROP TABLE #BillingMember;
   DROP TABLE #BillingCard;
   DROP TABLE #BillingMonthly;

   /* Outstanding + Sales Journal are posted from grouped batch sets. */
   ;WITH BI AS
   (
    SELECT h.BillingNo,h.CompanyID,h.LocationID,h.UnitNo,h.OwnerID,h.BillDate,h.DueDate,h.CurrencyID,
           d.IncomeCode,SUM(d.Amount) Amount
    FROM dbo.KTA_T_H_Billing h
    JOIN dbo.KTA_T_D_Billing d ON d.KeyHD=h.KeyHD
    WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
      AND CONVERT(varchar(6),h.BillDate,112)=CONVERT(varchar(6),@PeriodCAR,112)
      AND h.PrintCode=0 AND d.InvoiceNo='' AND d.Amount<>0
    GROUP BY h.BillingNo,h.CompanyID,h.LocationID,h.UnitNo,h.OwnerID,h.BillDate,h.DueDate,h.CurrencyID,d.IncomeCode
   )
   INSERT dbo.KTA_T_H_Outstanding
   (CompanyID,LocationID,TxType,DocumentNo,IncomeCode,DocumentDate,DueDate,OwnerID,UnitNo,LocationNo,
    CurrencyID,PaidDate,CancelDate,Status,UpdateUser,UpdateDate)
   SELECT CompanyID,LocationID,'B',BillingNo,IncomeCode,BillDate,DueDate,OwnerID,UnitNo,'',
          CurrencyID,'19000101','19000101',0,@UpdateUser,GETDATE() FROM BI;

   ;WITH BI AS
   (
    SELECT h.BillingNo,h.BillDate,h.DueDate,h.UnitNo,h.OwnerID,h.CurrencyID,d.IncomeCode,SUM(d.Amount) Amount
    FROM dbo.KTA_T_H_Billing h JOIN dbo.KTA_T_D_Billing d ON d.KeyHD=h.KeyHD
    WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
      AND CONVERT(varchar(6),h.BillDate,112)=CONVERT(varchar(6),@PeriodCAR,112)
      AND h.PrintCode=0 AND d.InvoiceNo='' AND d.Amount<>0
    GROUP BY h.BillingNo,h.BillDate,h.DueDate,h.UnitNo,h.OwnerID,h.CurrencyID,d.IncomeCode
   )
   INSERT dbo.KTA_T_D_Outstanding
   (KeyHD,RecordType,RefNo,RefDate,RKDate,Amount,PaymentNo,CN,UpdateUser,UpdateDate)
   SELECT oh.KeyHD,'1',BI.BillingNo,BI.BillDate,BI.DueDate,BI.Amount,'',NULL,@UpdateUser,GETDATE()
   FROM BI JOIN dbo.KTA_T_H_Outstanding oh
     ON oh.CompanyID=@CompanyID AND oh.LocationID=@LocationID AND oh.TxType='B'
    AND oh.DocumentNo=BI.BillingNo AND oh.IncomeCode=BI.IncomeCode;

   ;WITH SJ AS
   (
    SELECT h.BillingNo,h.BillDate,h.DueDate,h.UnitNo,h.CurrencyID,SUM(d.Amount) TotalAmount
    FROM dbo.KTA_T_H_Billing h JOIN dbo.KTA_T_D_Billing d ON d.KeyHD=h.KeyHD
    WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
      AND CONVERT(varchar(6),h.BillDate,112)=CONVERT(varchar(6),@PeriodCAR,112)
      AND h.PrintCode=0 AND d.InvoiceNo=''
    GROUP BY h.BillingNo,h.BillDate,h.DueDate,h.UnitNo,h.CurrencyID
   )
   INSERT dbo.AR_T_H_SalesJournal
   (CompanyID,LocationID,DocumentNo,RecordType,PaymentFirst,RefNo,[Date],DueDate,CurrencyID,OriginalAmount,
    TenantID,SuiteNo,PrintCode,Status,UpdateUser,UpdateDate,Posted_to_GL,Category,ARType,VAT,PPH23)
   SELECT @CompanyID,@LocationID,BillingNo,'1',0,'',BillDate,DueDate,CurrencyID,TotalAmount,
          UnitNo,'',1,0,@UpdateUser,GETDATE(),0,'','B',0,0 FROM SJ;

   /*
     Sales Journal detail is already grouped by BillingNo + IncomeCode.
     Expand MFE into MFE and SKF rows, then number all detail lines per BillingNo.
   */
   ;WITH SourceRows AS
   (
      SELECT h.BillingNo,h.CompanyID,h.LocationID,d.IncomeCode,
             SUM(d.Amount) Amount,MAX(d.PhoneNo) PhoneNo,
             MAX(i.CrAccount) CrAccount,MAX(i.DeptID) DeptID,
             MAX(i.Description) IncomeDescription,h.CurrencyID,h.UnitNo,
             MAX(r.Area) Area,MAX(r.MaintenanceFee) MaintenanceFee,
             MAX(r.SinkingFund) SinkingFund
      FROM dbo.KTA_T_H_Billing h
      INNER JOIN dbo.KTA_T_D_Billing d ON d.KeyHD=h.KeyHD
      INNER JOIN dbo.KTA_M_Income i
        ON i.CompanyID=h.CompanyID AND i.LocationID=h.LocationID AND i.IncomeCode=d.IncomeCode
      INNER JOIN dbo.KTA_M_Unit u
        ON u.CompanyID=h.CompanyID AND u.LocationID=h.LocationID AND u.UnitNo=h.UnitNo
      INNER JOIN dbo.KTA_M_RoomType r
        ON r.CompanyID=u.CompanyID AND r.LocationID=u.LocationID AND r.RoomType=u.RoomType
      WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
        AND CONVERT(varchar(6),h.BillDate,112)=CONVERT(varchar(6),@PeriodCAR,112)
        AND h.PrintCode=0 AND d.InvoiceNo=''
      GROUP BY h.BillingNo,h.CompanyID,h.LocationID,d.IncomeCode,h.CurrencyID,h.UnitNo
   ),
   JournalLines AS
   (
      /* All ordinary income codes, including TEC's phone number description. */
      SELECT s.BillingNo,s.IncomeCode SortIncome,0 LineOrder,s.IncomeCode LineIncome,
             s.CrAccount,s.DeptID,s.IncomeDescription Description1,
             CASE WHEN s.IncomeCode='TEC' THEN 'Phone No. '+ISNULL(s.PhoneNo,'') ELSE '' END Description2,
             s.CurrencyID,s.Amount OriginalAmount
      FROM SourceRows s
      WHERE s.IncomeCode<>'MFE'

      UNION ALL

      /* MFE component. */
      SELECT s.BillingNo,'MFE',0,'MFE',
             s.CrAccount,s.DeptID,s.IncomeDescription,'',
             s.CurrencyID,s.Area*s.MaintenanceFee
      FROM SourceRows s
      WHERE s.IncomeCode='MFE'

      UNION ALL

      /* SKF component emitted immediately after MFE, using SKF account mapping. */
      SELECT s.BillingNo,'MFE',1,'SKF',
             skf.CrAccount,skf.DeptID,CAST(skf.Description AS varchar(50)),'',
             s.CurrencyID,s.Area*s.SinkingFund
      FROM SourceRows s
      LEFT JOIN dbo.KTA_M_Income skf
        ON skf.CompanyID=s.CompanyID AND skf.LocationID=s.LocationID AND skf.IncomeCode='SKF'
      WHERE s.IncomeCode='MFE'
   ),
   NumberedLines AS
   (
      SELECT h.KeyHD,
             ROW_NUMBER() OVER
             (
               PARTITION BY l.BillingNo
               ORDER BY l.SortIncome,l.LineOrder,l.LineIncome
             ) SeqNo,
             l.LineIncome,l.CrAccount,l.DeptID,l.Description1,l.Description2,
             l.CurrencyID,l.OriginalAmount
      FROM JournalLines l
      INNER JOIN dbo.AR_T_H_SalesJournal h
        ON h.CompanyID=@CompanyID AND h.LocationID=@LocationID
       AND h.DocumentNo=l.BillingNo
   )
   INSERT dbo.AR_T_D_SalesJournal
   (KeyHD,SeqNo,SuiteNo,IncomeID,AccountCr,ProfitCenterNo,Description1,Description2,Description3,
    CurrencyID,OriginalAmount,RpAmount,USAmount,VAT,TaxCode)
   SELECT KeyHD,SeqNo,'',LineIncome,CrAccount,DeptID,Description1,Description2,'',
          CurrencyID,OriginalAmount,
          CASE WHEN CurrencyID='IDR' THEN OriginalAmount ELSE OriginalAmount*@AcctRate END,
          CASE WHEN CurrencyID='IDR' THEN OriginalAmount/NULLIF(@AcctRate,0) ELSE OriginalAmount END,
          0,NULL
   FROM NumberedLines;


   UPDATE sj SET OriginalAmount=x.TotalAmount
   FROM dbo.AR_T_H_SalesJournal sj
   JOIN (
    SELECT h.BillingNo,SUM(d.Amount) TotalAmount
    FROM dbo.KTA_T_H_Billing h JOIN dbo.KTA_T_D_Billing d ON d.KeyHD=h.KeyHD
    WHERE h.CompanyID=@CompanyID AND h.LocationID=@LocationID
      AND CONVERT(varchar(6),h.BillDate,112)=CONVERT(varchar(6),@PeriodCAR,112)
      AND h.PrintCode=0 AND d.InvoiceNo=''
    GROUP BY h.BillingNo
   ) x ON x.BillingNo=sj.DocumentNo
   WHERE sj.CompanyID=@CompanyID AND sj.LocationID=@LocationID;

   INSERT dbo.KTA_T_ProcessBilling
   (CompanyID,LocationID,Period,Status,UpdateUser,UpdateDate)
   VALUES(@CompanyID,@LocationID,CONVERT(varchar(6),@PeriodCAR,112),1,@UpdateUser,GETDATE());

   DELETE dbo.KTA_T_BillingPhone
   WHERE CONVERT(varchar(8),BillDate,112)=
     CONVERT(varchar(8),DATEADD(day,-1,DATEADD(month,-1,DATEADD(day,1,@Period))),112);

   COMMIT TRANSACTION;
 END TRY
 BEGIN CATCH
   IF @@TRANCOUNT>0 ROLLBACK TRANSACTION;
   SET @Err=LEFT(ERROR_MESSAGE(),2000);
   RAISERROR('%s',16,1,@Err);
 END CATCH
END
GO
