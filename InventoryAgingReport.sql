
--************************** InventoryAgingReport **************************
CREATE OR ALTER PROCEDURE [dbo].[InventoryAgingReport]
			@UserId int,
			@TenantIds varchar(200) = null,
			@WarehouseIds nvarchar(max) = null,
			@ProductIds nvarchar(max) = null,
			@BrandIds nvarchar(max) = null,
			@VendorIds nvarchar(max) = null,
			@ProductCategoryIds nvarchar(max) = null,
			@Condition as nvarchar(max) = null,
			@EndUserFee Decimal(18,2) = null,
			@BatchNo as nvarchar(25) = null,
			@MfgDate Date = null,
			@ExpDate Date = null,
			@FromDate Date = null,
			@ToDate Date = null,
			@Fetch int = 20,
			@Skip int = 0,
			@Order varchar(60) = null,
			@Lang char(2) = 'FA',
			@WithPaging bit = null,
			@Search nvarchar(100) = null,
			@CarryForwardActualAge int = 100
As
SET NOCOUNT ON

IF @CarryForwardActualAge NOT IN (100, 200)
    THROW 50001, 'Invalid CarryForwardActualAge value. Allowed values are 100 and 200.', 1;
Declare 
		@SQLStr nvarchar(max),
		@HistoricalSQLStr nvarchar(max),
		@HistoricalKeysSQLStr nvarchar(max),
		@ltr nvarchar(2) = nchar(13)+nchar(10),
		@FieldLangName Nvarchar(100) = (select dbo.ReturnFieldName (@Lang));

Set @SQLStr = @ltr + '

	WITH CTE_InInventoryTransactions AS (

   		SELECT 
			IOH.OpeningDate AS DocumentDate,

			MAX
			(
				CASE
					WHEN TT.Code = 1220
						THEN RH.DocumentDate

					WHEN TT.Code IN (1260, 1261)
						THEN IAH.DocumentDate

					WHEN TT.Code = 1680
						THEN SRH.DocumentDate

					WHEN TT.Code IN (1200, 1205)
						THEN SourceIOH.OpeningDate

					ELSE IOH.OpeningDate
				END
			) AS SourceDate,

			IOH.WarehouseId,
			IOD.ProductId,

			SUM(IOD.TotalAmount) AS OpeningTotalAmount,

			0 AS TransfredReceiptTotalAmount,
			0 AS ReceiptTotalAmount,
			0 AS SaleReturnReceiptTotalAmount,
			0 AS SaleReturnTotalAmount,
			0 AS SaleTotalAmount,
			0 AS PurchaseReturnTotalAmount,
			0 AS NegativeAdjustmentTotalAmount,
			0 AS PositiveAdjustmentTotalAmount,
			0 AS TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,

			CASE 
				WHEN IOD.BatchNo = N'''' THEN NULL 
				ELSE IOD.BatchNo 
			END AS BatchNo,

			IOD.EndUserFee,
			IOD.ExpDate,
			IOD.MfgDate

		FROM Inventory.InventoryOpeningHeaders AS IOH WITH(NOLOCK)

		INNER JOIN Inventory.InventoryOpeningDetails AS IOD WITH(NOLOCK)
			ON IOH.Id = IOD.HeaderId

		INNER JOIN Systm.TransactionTypes AS TT WITH(NOLOCK)
			ON TT.Id = IOD.ReferenceTypeId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
			ON P.Id = IOD.ProductId

		LEFT JOIN Inventory.ReceiptDetails AS RD WITH(NOLOCK)
			ON TT.Code = 1220
			AND RD.Id = IOD.ReferenceId

		LEFT JOIN Inventory.ReceiptHeaders AS RH WITH(NOLOCK)
			ON RH.Id = RD.HeaderId

		LEFT JOIN Inventory.InventoryAdjustmentDetails AS IAD WITH(NOLOCK)
			ON TT.Code IN (1260, 1261)
			AND IAD.Id = IOD.ReferenceId

		LEFT JOIN Inventory.InventoryAdjustmentHeaders AS IAH WITH(NOLOCK)
			ON IAH.Id = IAD.HeaderId

		LEFT JOIN Sales.SaleReturnDetails AS SRD WITH(NOLOCK)
			ON TT.Code = 1680
			AND SRD.Id = IOD.ReferenceId

		LEFT JOIN Sales.SaleReturnHeaders AS SRH WITH(NOLOCK)
			ON SRH.Id = SRD.HeaderId

		LEFT JOIN Inventory.InventoryOpeningDetails AS SourceIOD WITH(NOLOCK)
			ON TT.Code IN (1200, 1205)
			AND SourceIOD.Id = IOD.ReferenceId

		LEFT JOIN Inventory.InventoryOpeningHeaders AS SourceIOH WITH(NOLOCK)
			ON SourceIOH.Id = SourceIOD.HeaderId	

   		WHERE IOH.IsVerified = 1 ' +  @ltr;

	If (@FromDate IS NOT NULL AND @FromDate <> '')
		Set @SQLStr += ' AND IOH.OpeningDate >= '''+CAST(@FromDate AS VARCHAR(MAX))+''''

	If (@ToDate IS NOT NULL AND @ToDate <> '')
		Set @SQLStr += ' AND IOH.OpeningDate <= '''+CAST(@ToDate AS VARCHAR(MAX))+''''

	If (@WarehouseIds is not null and @WarehouseIds <> '')
		Set @SQLStr += ' AND IOH.WarehouseId in ('+@WarehouseIds+')' + @Ltr;

	If (@ProductIds is not null and @ProductIds <> '')
		Set @SQLStr += ' AND IOD.ProductId in ('+@ProductIds+')' + @Ltr;

	If (@BrandIds is not null and @BrandIds <> '')
		Set @SQLStr += ' AND P.BrandId in ('+@BrandIds+')' + @Ltr;
	
	If (@VendorIds is not null and @VendorIds <> '')
		Set @SQLStr += ' AND P.MainVendorId in ('+@VendorIds+')' + @Ltr;

	If (@ProductCategoryIds is not null and @ProductCategoryIds <> '')
		Set @SQLStr += ' AND PC.Id in ('+@ProductCategoryIds+')'

	If (@MfgDate is not null and @MfgDate <> '')
		Set @SQLStr += ' AND IOD.MfgDate = '''+CAST(@MfgDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@ExpDate is not null and @ExpDate <> '')
		Set @SQLStr += ' AND IOD.ExpDate ='''+CAST(@ExpDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@EndUserFee > 0 and @EndUserFee is not null)
		Set @SQLStr += ' AND IOD.EndUserFee = '+CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;
	
	If (@BatchNo is not null and @BatchNo <> '')
		Set @SQLStr += ' AND IOD.BatchNo = '''+CAST(@BatchNo AS VARCHAR(MAX))+'''' + @Ltr;

	Set @SQLStr += ' GROUP BY IOH.OpeningDate,IOH.WarehouseId,IOD.ProductId,IOD.BatchNo,IOD.EndUserFee,IOD.ExpDate,IOD.MfgDate ' + @Ltr;

	Set @SQLStr += '    

		 UNION ALL

		 SELECT 
       		RH.DocumentDate,
			RH.DocumentDate AS SourceDate,
       		RH.ReceiverWarehouseId AS WarehouseId,
       		RD.ProductId,
			0 AS OpeningTotalAmount,
       		SUM(RD.TotalAmount) AS TransfredReceiptTotalAmount,
			0 AS ReceiptTotalAmount,
			0 AS SaleReturnReceiptTotalAmount,
			0 AS SaleReturnTotalAmount,
			0 AS SaleTotalAmount,
			0 As PurchaseReturnTotalAmount,
			0 as NegativeAdjustmentTotalAmount,
			0 as PositiveAdjustmentTotalAmount,
			0 As TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN RD.BatchNo = N'''' THEN NULL 
           		ELSE RD.BatchNo 
       		END AS BatchNo,
       		RD.EndUserFee,
       		RD.ExpDate,
       		RD.MfgDate

		FROM Inventory.ReceiptHeaders AS RH WITH(NOLOCK)

   		INNER JOIN Inventory.ReceiptDetails AS RD WITH(NOLOCK)
       		ON RH.Id = RD.HeaderId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = RD.ProductId

		INNER JOIN Common.ProductCategories PC  WITH(NOLOCK)
			ON PC.Id = P.CategoryId

   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = RH.DocumentStatusId

		WHERE DS.Code <> 900 AND IsInInventoryTransfer = 1 ' +  @ltr; /* AND MainReceiptDetailId Is NULL */
	
	If (@FromDate IS NOT NULL AND @FromDate <> '')
		Set @SQLStr += ' AND RH.DocumentDate >= '''+CAST(@FromDate AS VARCHAR(MAX))+''''

	If (@ToDate IS NOT NULL AND @ToDate <> '')
		Set @SQLStr += ' AND RH.DocumentDate <= '''+CAST(@ToDate AS VARCHAR(MAX))+''''

	If (@WarehouseIds is not null and @WarehouseIds <> '')
		Set @SQLStr += ' AND RH.ReceiverWarehouseId in ('+@WarehouseIds+')' + @Ltr;

	If (@ProductIds is not null and @ProductIds <> '')
		Set @SQLStr += ' AND RD.ProductId in ('+@ProductIds+')' + @Ltr;

	If (@BrandIds is not null and @BrandIds <> '')
		Set @SQLStr += ' AND P.BrandId in ('+@BrandIds+')' + @Ltr;
	
	If (@VendorIds is not null and @VendorIds <> '')
		Set @SQLStr += ' AND P.MainVendorId in ('+@VendorIds+')' + @Ltr;

	If (@ProductCategoryIds is not null and @ProductCategoryIds <> '')
		Set @SQLStr += ' AND PC.Id in ('+@ProductCategoryIds+')'

	If (@MfgDate is not null and @MfgDate <> '')
		Set @SQLStr += ' AND RD.MfgDate = '''+CAST(@MfgDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@ExpDate is not null and @ExpDate <> '')
		Set @SQLStr += ' AND RD.ExpDate ='''+CAST(@ExpDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@EndUserFee > 0 and @EndUserFee is not null)
		Set @SQLStr += ' AND RD.EndUserFee = '+CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;
	
	If (@BatchNo is not null and @BatchNo <> '')
		Set @SQLStr += ' AND RD.BatchNo = '''+CAST(@BatchNo AS VARCHAR(MAX))+'''' + @Ltr;

	Set @SQLStr += ' GROUP BY DocumentDate,ReceiverWarehouseId,ProductId,BatchNo,EndUserFee,ExpDate,MfgDate ' + @Ltr;

	Set @SQLStr += ' 

		UNION ALL

   		SELECT 
       		RH.DocumentDate,
			RH.DocumentDate AS SourceDate,
       		RH.ReceiverWarehouseId AS WarehouseId,
       		RD.ProductId,
			0 AS OpeningTotalAmount,
			0 AS TransfredReceiptTotalAmount,
			Sum(RD.TotalAmount) AS ReceiptTotalAmount,
			0 AS SaleReturnReceiptTotalAmount,
			0 AS SaleReturnTotalAmount,
			0 AS SaleTotalAmount,
			0 As PurchaseReturnTotalAmount,
			0 as NegativeAdjustmentTotalAmount,
			0 as PositiveAdjustmentTotalAmount,
			0 As TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN RD.BatchNo = N'''' THEN NULL 
           		ELSE RD.BatchNo 
       		END AS BatchNo,
       		RD.EndUserFee,
       		RD.ExpDate,
       		RD.MfgDate

   		FROM Inventory.ReceiptHeaders AS RH WITH(NOLOCK)

   		INNER JOIN Inventory.ReceiptDetails AS RD WITH(NOLOCK)
       		ON RH.Id = RD.HeaderId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = RD.ProductId

		INNER JOIN Common.ProductCategories PC  WITH(NOLOCK)
			ON PC.Id = P.CategoryId

   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = RH.DocumentStatusId

		WHERE DS.Code <> 900 AND IsInInventoryTransfer = 0 AND PurchaseInvoiceDetailId IS NOT NULL ' +  @ltr;

	If (@FromDate IS NOT NULL AND @FromDate <> '')
		Set @SQLStr += ' AND RH.DocumentDate >= '''+CAST(@FromDate AS VARCHAR(MAX))+''''

	If (@ToDate IS NOT NULL AND @ToDate <> '')
		Set @SQLStr += ' AND RH.DocumentDate <= '''+CAST(@ToDate AS VARCHAR(MAX))+''''

	If (@WarehouseIds is not null and @WarehouseIds <> '')
		Set @SQLStr += ' AND RH.ReceiverWarehouseId in ('+@WarehouseIds+')' + @Ltr;

	If (@ProductIds is not null and @ProductIds <> '')
		Set @SQLStr += ' AND RD.ProductId in ('+@ProductIds+')' + @Ltr;

	If (@BrandIds is not null and @BrandIds <> '')
		Set @SQLStr += ' AND P.BrandId in ('+@BrandIds+')' + @Ltr;
	
	If (@VendorIds is not null and @VendorIds <> '')
		Set @SQLStr += ' AND P.MainVendorId in ('+@VendorIds+')' + @Ltr;

	If (@ProductCategoryIds is not null and @ProductCategoryIds <> '')
		Set @SQLStr += ' AND PC.Id in ('+@ProductCategoryIds+')'

	If (@MfgDate is not null and @MfgDate <> '')
		Set @SQLStr += ' AND RD.MfgDate = '''+CAST(@MfgDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@ExpDate is not null and @ExpDate <> '')
		Set @SQLStr += ' AND RD.ExpDate ='''+CAST(@ExpDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@EndUserFee > 0 and @EndUserFee is not null)
		Set @SQLStr += ' AND RD.EndUserFee = '+CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;
	
	If (@BatchNo is not null and @BatchNo <> '')
		Set @SQLStr += ' AND RD.BatchNo = '''+CAST(@BatchNo AS VARCHAR(MAX))+'''' + @Ltr;

	Set @SQLStr += ' GROUP BY DocumentDate,ReceiverWarehouseId,ProductId,BatchNo,EndUserFee,ExpDate,MfgDate ' +  @ltr;

	Set @SQLStr += ' 

		UNION ALL

   		SELECT 
       		RH.DocumentDate,
			RH.DocumentDate AS SourceDate,
       		RH.ReceiverWarehouseId AS WarehouseId,
       		RD.ProductId,
			0 AS OpeningTotalAmount,
       		0 AS TransfredReceiptTotalAmount,
			0 AS ReceiptTotalAmount,
       		SUM(RD.TotalAmount) AS SaleReturnReceiptTotalAmount,
			0 AS SaleReturnTotalAmount,
			0 AS SaleTotalAmount,
			0 As PurchaseReturnTotalAmount,
			0 as NegativeAdjustmentTotalAmount,
			0 as PositiveAdjustmentTotalAmount,
			0 As TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN RD.BatchNo = N'''' THEN NULL 
           		ELSE RD.BatchNo 
       		END AS BatchNo,
       		RD.EndUserFee,
       		RD.ExpDate,
       		RD.MfgDate

   		FROM Inventory.ReceiptHeaders AS RH WITH(NOLOCK)

   		INNER JOIN Inventory.ReceiptDetails AS RD WITH(NOLOCK)
       		ON RH.Id = RD.HeaderId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = RD.ProductId

		INNER JOIN Common.ProductCategories PC  WITH(NOLOCK)
			ON PC.Id = P.CategoryId

   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = RH.DocumentStatusId

   		WHERE DS.Code <> 900 AND IsInInventoryTransfer = 0 AND SaleReturnDetailId IS NOT NULL ' +  @ltr;

	If (@FromDate IS NOT NULL AND @FromDate <> '')
		Set @SQLStr += ' AND RH.DocumentDate >= '''+CAST(@FromDate AS VARCHAR(MAX))+''''

	If (@ToDate IS NOT NULL AND @ToDate <> '')
		Set @SQLStr += ' AND RH.DocumentDate <= '''+CAST(@ToDate AS VARCHAR(MAX))+''''

	If (@WarehouseIds is not null and @WarehouseIds <> '')
		Set @SQLStr += ' AND RH.ReceiverWarehouseId in ('+@WarehouseIds+')' + @Ltr;

	If (@ProductIds is not null and @ProductIds <> '')
		Set @SQLStr += ' AND RD.ProductId in ('+@ProductIds+')' + @Ltr;

	If (@BrandIds is not null and @BrandIds <> '')
		Set @SQLStr += ' AND P.BrandId in ('+@BrandIds+')' + @Ltr;
	
	If (@VendorIds is not null and @VendorIds <> '')
		Set @SQLStr += ' AND P.MainVendorId in ('+@VendorIds+')' + @Ltr;

	If (@ProductCategoryIds is not null and @ProductCategoryIds <> '')
		Set @SQLStr += ' AND PC.Id in ('+@ProductCategoryIds+')'

	If (@MfgDate is not null and @MfgDate <> '')
		Set @SQLStr += ' AND RD.MfgDate = '''+CAST(@MfgDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@ExpDate is not null and @ExpDate <> '')
		Set @SQLStr += ' AND RD.ExpDate ='''+CAST(@ExpDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@EndUserFee > 0 and @EndUserFee is not null)
		Set @SQLStr += ' AND RD.EndUserFee = '+CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;
	
	If (@BatchNo is not null and @BatchNo <> '')
		Set @SQLStr += ' AND RD.BatchNo = '''+CAST(@BatchNo AS VARCHAR(MAX))+'''' + @Ltr;

	Set @SQLStr += ' GROUP BY DocumentDate,ReceiverWarehouseId,ProductId,BatchNo,EndUserFee,ExpDate,MfgDate ' +  @ltr;

	Set @SQLStr += ' 

   		UNION ALL

   		SELECT 
       		SRH.DocumentDate,
			SRH.DocumentDate AS SourceDate,
       		SRH.WarehouseId AS WarehouseId,
       		SRD.ProductId,
			0 AS OpeningTotalAmount,
       		0 AS TransfredReceiptTotalAmount,
			0 AS ReceiptTotalAmount,
       		0 AS SaleReturnReceiptTotalAmount,
       		SUM(SRD.DeliveryManTotalAmount) AS SaleReturnTotalAmount,
			0 AS SaleTotalAmount,
			0 As PurchaseReturnTotalAmount,
			0 as NegativeAdjustmentTotalAmount,
			0 as PositiveAdjustmentTotalAmount,
			0 As TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN SRD.BatchNo = N'''' THEN NULL 
           		ELSE SRD.BatchNo 
       		END AS BatchNo,
       		SRD.EndUserFee,
       		SRD.ExpDate,
       		SRD.MfgDate

		FROM Sales.SaleReturnHeaders AS SRH WITH(NOLOCK)

   		INNER JOIN Sales.SaleReturnDetails AS SRD WITH(NOLOCK)
       		ON SRH.Id = SRD.HeaderId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = SRD.ProductId

		INNER JOIN Common.ProductCategories PC  WITH(NOLOCK)
			ON PC.Id = P.CategoryId

   		INNER JOIN  Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = SRH.DocumentStatusId

   		INNER JOIN Systm.TransactionTypes AS TT WITH(NOLOCK)
       		ON SRH.TransactionTypeId = TT.Id

   		WHERE DS.Code <> 900 AND SRH.IsVerified = 1 AND TT.Code IN (1685, 1686, 1687) ' +  @ltr;

	If (@FromDate IS NOT NULL AND @FromDate <> '')
		Set @SQLStr += ' AND SRH.DocumentDate >= '''+CAST(@FromDate AS VARCHAR(MAX))+''''

	If (@ToDate IS NOT NULL AND @ToDate <> '')
		Set @SQLStr += ' AND SRH.DocumentDate <= '''+CAST(@ToDate AS VARCHAR(MAX))+''''

	If (@WarehouseIds is not null and @WarehouseIds <> '')
		Set @SQLStr += ' AND SRH.WarehouseId in ('+@WarehouseIds+')' + @Ltr;

	If (@ProductIds is not null and @ProductIds <> '')
		Set @SQLStr += ' AND SRD.ProductId in ('+@ProductIds+')' + @Ltr;

	If (@BrandIds is not null and @BrandIds <> '')
		Set @SQLStr += ' AND P.BrandId in ('+@BrandIds+')' + @Ltr;

	If (@ProductCategoryIds is not null and @ProductCategoryIds <> '')
		Set @SQLStr += ' AND PC.Id in ('+@ProductCategoryIds+')'
	
	If (@VendorIds is not null and @VendorIds <> '')
		Set @SQLStr += ' AND P.MainVendorId in ('+@VendorIds+')' + @Ltr;

	If (@MfgDate is not null and @MfgDate <> '')
		Set @SQLStr += ' AND SRD.MfgDate = '''+CAST(@MfgDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@ExpDate is not null and @ExpDate <> '')
		Set @SQLStr += ' AND SRD.ExpDate ='''+CAST(@ExpDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@EndUserFee > 0 and @EndUserFee is not null)
		Set @SQLStr += ' AND SRD.EndUserFee = '+CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;
	
	If (@BatchNo is not null and @BatchNo <> '')
		Set @SQLStr += ' AND SRD.BatchNo = '''+CAST(@BatchNo AS VARCHAR(MAX))+'''' + @Ltr;

	Set @SQLStr += ' GROUP BY DocumentDate,WarehouseId,ProductId,BatchNo,EndUserFee,ExpDate,MfgDate ' +  @ltr;

	Set @SQLStr += ' 

 	  UNION ALL

 	  SELECT 
       		PRH.DocumentDate,
			PRH.DocumentDate AS SourceDate,
       		PRH.WarehouseId AS WarehouseId,
       		PRD.ProductId,
       		0 AS OpeningTotalAmount,
       		0 AS TransfredReceiptTotalAmount,
       		0 AS ReceiptTotalAmount,
       		0 AS SaleReturnReceiptTotalAmount,
       		0 AS SaleReturnTotalAmount,
       		0 AS SaleTotalAmount,
       		SUM(PRD.TotalAmount) AS PurchaseReturnTotalAmount,
       		0 AS NegativeAdjustmentTotalAmount,
			0 as PositiveAdjustmentTotalAmount,
       		0 AS TransfredTransferenceTotalAmount,
       		0 AS WasteDisposalTotalAmount,
			CASE 
           		WHEN RD.BatchNo = N'''' THEN NULL 
           		ELSE RD.BatchNo 
       		END AS BatchNo,
       		RD.EndUserFee as EndUserFee,
       		RD.ExpDate as ExpDate,
       		Rd.MfgDate as MfgDate

   		FROM SupplyChain.PurchaseReturnHeaders AS PRH WITH(NOLOCK)
   		INNER JOIN SupplyChain.PurchaseReturnDetails AS PRD WITH(NOLOCK)
       		ON PRH.Id = PRD.HeaderId
		INNER join Inventory.ReceiptDetails RD 
			ON Rd.Id = PRD.ReceiptDetailId
   		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = PRD.ProductId
   		INNER JOIN Common.Brands B WITH(NOLOCK)
       		ON B.Id = P.BrandId
   		INNER JOIN Common.ProductCategories PC WITH(NOLOCK)
       		ON PC.Id = P.CategoryId
   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = PRH.DocumentStatusId
   		INNER JOIN Systm.TransactionTypes AS TT WITH(NOLOCK)
       		ON PRH.TransactionTypeId = TT.Id
   		WHERE DS.Code <> 900 
     	  AND PRH.IsVerified = 1 ' + @ltr;

	IF (@FromDate IS NOT NULL AND @FromDate <> '')
   		SET @SQLStr += ' AND PRH.DocumentDate >= ''' + CAST(@FromDate AS VARCHAR(MAX)) + ''''

	IF (@ToDate IS NOT NULL AND @ToDate <> '')
   		SET @SQLStr += ' AND PRH.DocumentDate <= ''' + CAST(@ToDate AS VARCHAR(MAX)) + ''''

	IF (@WarehouseIds IS NOT NULL AND @WarehouseIds <> '')
   		SET @SQLStr += ' AND PRH.WarehouseId IN (' + @WarehouseIds + ')' + @Ltr;

	IF (@ProductIds IS NOT NULL AND @ProductIds <> '')
   		SET @SQLStr += ' AND PRD.ProductId IN (' + @ProductIds + ')' + @Ltr;

	IF (@BrandIds IS NOT NULL AND @BrandIds <> '')
   		SET @SQLStr += ' AND B.Id IN (' + @BrandIds + ')' + @Ltr;

	IF (@ProductCategoryIds IS NOT NULL AND @ProductCategoryIds <> '')
   		SET @SQLStr += ' AND PC.Id IN (' + @ProductCategoryIds + ')'

	IF (@VendorIds IS NOT NULL AND @VendorIds <> '')
   		SET @SQLStr += ' AND P.MainVendorId IN (' + @VendorIds + ')' + @Ltr;

	IF (@MfgDate IS NOT NULL AND @MfgDate <> '')
   	   SET @SQLStr += ' AND RD.MfgDate = ''' + CAST(@MfgDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@ExpDate IS NOT NULL AND @ExpDate <> '')
   		SET @SQLStr += ' AND RD.ExpDate = ''' + CAST(@ExpDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@EndUserFee > 0 AND @EndUserFee IS NOT NULL)
   		SET @SQLStr += ' AND RD.EndUserFee = ' + CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;

	IF (@BatchNo IS NOT NULL AND @BatchNo <> '')
   		SET @SQLStr += ' AND RD.BatchNo = ''' + CAST(@BatchNo AS VARCHAR(MAX)) + '''' + @Ltr;

	SET @SQLStr += ' GROUP BY DocumentDate, WarehouseId, PRD.ProductId, BatchNo, EndUserFee, ExpDate, MfgDate ' + @Ltr;

	Set @SQLStr += ' 

   		UNION ALL

	SELECT 
       		TH.DocumentDate,
			TH.DocumentDate AS SourceDate,
       		TH.GiverWarehouseId AS WarehouseId,
       		TD.ProductId,
			0 AS OpeningTotalAmount,
       		0 AS TransfredReceiptTotalAmount,
			0 AS ReceiptTotalAmount,
			0 AS SaleReturnReceiptTotalAmount,
			0 AS SaleReturnTotalAmount,
			0 AS SaleTotalAmount,
			0 As PurchaseReturnTotalAmount,
			0 as NegativeAdjustmentTotalAmount,
			0 as PositiveAdjustmentTotalAmount,
			SUM(TD.TotalAmount) As TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN TD.BatchNo = N'''' THEN NULL 
           		ELSE TD.BatchNo 
       		END AS BatchNo,
       		TD.EndUserFee,
       		TD.ExpDate,
			TD.MfgDate

		FROM Inventory.TransferenceHeaders AS TH WITH(NOLOCK)

   		INNER JOIN Inventory.TransferenceDetails AS TD WITH(NOLOCK)
       		ON TH.Id = TD.HeaderId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = Td.ProductId

		INNER JOIN Common.ProductCategories PC  WITH(NOLOCK)
			ON PC.Id = P.CategoryId

   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = TH.DocumentStatusId

     	 WHERE DS.Code <> 900 AND th.IsFromInventoryTransfer = 1  ' + @ltr;

	IF (@FromDate IS NOT NULL AND @FromDate <> '')
   		SET @SQLStr += ' AND TH.DocumentDate >= ''' + CAST(@FromDate AS VARCHAR(MAX)) + ''''

	IF (@ToDate IS NOT NULL AND @ToDate <> '')
   		SET @SQLStr += ' AND TH.DocumentDate <= ''' + CAST(@ToDate AS VARCHAR(MAX)) + ''''

	IF (@WarehouseIds IS NOT NULL AND @WarehouseIds <> '')
   		SET @SQLStr += ' AND TH.GiverWarehouseId IN (' + @WarehouseIds + ')' + @Ltr;

	IF (@ProductIds IS NOT NULL AND @ProductIds <> '')
   		SET @SQLStr += ' AND TD.ProductId IN (' + @ProductIds + ')' + @Ltr;

	IF (@BrandIds IS NOT NULL AND @BrandIds <> '')
   		SET @SQLStr += ' AND P.BrandId IN (' + @BrandIds + ')' + @Ltr;

	IF (@ProductCategoryIds IS NOT NULL AND @ProductCategoryIds <> '')
   		SET @SQLStr += ' AND PC.Id IN (' + @ProductCategoryIds + ')'

	IF (@VendorIds IS NOT NULL AND @VendorIds <> '')
   		SET @SQLStr += ' AND P.MainVendorId IN (' + @VendorIds + ')' + @Ltr;

	IF (@MfgDate IS NOT NULL AND @MfgDate <> '')
	   SET @SQLStr += ' AND TD.MfgDate = ''' + CAST(@MfgDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@ExpDate IS NOT NULL AND @ExpDate <> '')
   		SET @SQLStr += ' AND TD.ExpDate = ''' + CAST(@ExpDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@EndUserFee > 0 AND @EndUserFee IS NOT NULL)
   		SET @SQLStr += ' AND TD.EndUserFee = ' + CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;

	IF (@BatchNo IS NOT NULL AND @BatchNo <> '')
   		SET @SQLStr += ' AND TD.BatchNo = ''' + CAST(@BatchNo AS VARCHAR(MAX)) + '''' + @Ltr;

	SET @SQLStr += ' GROUP BY DocumentDate, GiverWarehouseId, ProductId, BatchNo, EndUserFee, ExpDate,MfgDate ' + @Ltr;

	Set @SQLStr += ' 

   		UNION ALL

   		SELECT 
       		WDH.DocumentDate,
			WDH.DocumentDate AS SourceDate,
       		WDH.WarehouseId AS WarehouseId,
       		WDD.ProductId,
       		0 AS OpeningTotalAmount,
       		0 AS TransfredReceiptTotalAmount,
       		0 AS ReceiptTotalAmount,
       		0 AS SaleReturnReceiptTotalAmount,
       		0 AS SaleReturnTotalAmount,
       		0 AS SaleTotalAmount,
       		0 AS PurchaseReturnTotalAmount,
       		0 AS NegativeAdjustmentTotalAmount,
			0 AS PositiveAdjustmentTotalAmount,
       		0 AS TransfredTransferenceTotalAmount,
       		SUM(WDD.TotalAmount) AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN WDD.BatchNo = N'''' THEN NULL 
           		ELSE WDD.BatchNo 
       		END AS BatchNo,
       		WDD.EndUserFee,
       		WDD.ExpDate,
       		WDD.MfgDate

   		FROM Inventory.WasteDisposalHeaders AS WDH WITH(NOLOCK)
   		INNER JOIN Inventory.WasteDisposalDetails AS WDD WITH(NOLOCK)
       		ON WDH.Id = WDD.HeaderId
   		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = WDD.ProductId
   		INNER JOIN Common.ProductCategories PC WITH(NOLOCK)
       		ON PC.Id = P.CategoryId
   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = WDH.DocumentStatusId
   		INNER JOIN Systm.TransactionTypes AS TT WITH(NOLOCK)
       		ON WDH.TransactionTypeId = TT.Id
   		WHERE DS.Code <> 900 
     	  AND WDH.IsVerified = 1 
 	 ' + @ltr;

	IF (@FromDate IS NOT NULL AND @FromDate <> '')
   		SET @SQLStr += ' AND WDH.DocumentDate >= ''' + CAST(@FromDate AS VARCHAR(MAX)) + '''';

	IF (@ToDate IS NOT NULL AND @ToDate <> '')
   		SET @SQLStr += ' AND WDH.DocumentDate <= ''' + CAST(@ToDate AS VARCHAR(MAX)) + '''';

	IF (@WarehouseIds IS NOT NULL AND @WarehouseIds <> '')
   		SET @SQLStr += ' AND WDH.WarehouseId IN (' + @WarehouseIds + ')' + @Ltr;

	IF (@ProductIds IS NOT NULL AND @ProductIds <> '')
   		SET @SQLStr += ' AND WDD.ProductId IN (' + @ProductIds + ')' + @Ltr;

	IF (@BrandIds IS NOT NULL AND @BrandIds <> '')
   		SET @SQLStr += ' AND P.BrandId IN (' + @BrandIds + ')' + @Ltr;

	IF (@ProductCategoryIds IS NOT NULL AND @ProductCategoryIds <> '')
   		SET @SQLStr += ' AND PC.Id IN (' + @ProductCategoryIds + ')';

	IF (@VendorIds IS NOT NULL AND @VendorIds <> '')
   		SET @SQLStr += ' AND P.MainVendorId IN (' + @VendorIds + ')' + @Ltr;

	IF (@MfgDate IS NOT NULL AND @MfgDate <> '')
   		SET @SQLStr += ' AND WDD.MfgDate = ''' + CAST(@MfgDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@ExpDate IS NOT NULL AND @ExpDate <> '')
   		SET @SQLStr += ' AND WDD.ExpDate = ''' + CAST(@ExpDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@EndUserFee > 0 AND @EndUserFee IS NOT NULL)
   		SET @SQLStr += ' AND WDD.EndUserFee = ' + CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;

	IF (@BatchNo IS NOT NULL AND @BatchNo <> '')
   		SET @SQLStr += ' AND WDD.BatchNo = ''' + CAST(@BatchNo AS VARCHAR(MAX)) + '''' + @Ltr;

	SET @SQLStr += ' GROUP BY DocumentDate, WarehouseId, ProductId, BatchNo, EndUserFee, ExpDate, MfgDate ' + @Ltr;

	Set @SQLStr += ' 

		UNION ALL

   		SELECT 
       		IAH.DocumentDate,
			IAH.DocumentDate AS SourceDate,
       		IAH.WarehouseId AS WarehouseId,
       		IAD.ProductId,
			0 AS OpeningTotalAmount,
			0 AS TransfredReceiptTotalAmount,
			0 AS ReceiptTotalAmount,
			0 AS SaleReturnReceiptTotalAmount,
			0 AS SaleReturnTotalAmount,
			0 AS SaleTotalAmount,
			0 As PurchaseReturnTotalAmount,
			Sum(IAD.TotalAmount) as NegativeAdjustmentTotalAmount,
			0 AS PositiveAdjustmentTotalAmount,
			0 As TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN IAD.BatchNo = N'''' THEN NULL 
           		ELSE IAD.BatchNo 
       		END AS BatchNo,
       		IAD.EndUserFee,
       		IAD.ExpDate,
       		IAD.MfgDate

   		FROM Inventory.InventoryAdjustmentHeaders AS IAH WITH(NOLOCK)

   		INNER JOIN Inventory.InventoryAdjustmentDetails AS IAD WITH(NOLOCK)
       		ON IAH.Id = IAD.HeaderId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = IAD.ProductId

		INNER JOIN Common.ProductCategories PC  WITH(NOLOCK)
			ON PC.Id = P.CategoryId

   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = IAH.DocumentStatusId

		INNER JOIN Systm.InventoryAdjustmentTypes IAT WITH(NOLOCK)
       		ON IAT.Id = IAH.InventoryAdjustmentTypeId

   		WHERE DS.Code <> 900 AND IAT.Code = 2 ' +  @ltr;

	If (@FromDate IS NOT NULL AND @FromDate <> '')
		Set @SQLStr += ' AND IAH.DocumentDate >= '''+CAST(@FromDate AS VARCHAR(MAX))+''''

	If (@ToDate IS NOT NULL AND @ToDate <> '')
		Set @SQLStr += ' AND IAH.DocumentDate <= '''+CAST(@ToDate AS VARCHAR(MAX))+''''

	If (@WarehouseIds is not null and @WarehouseIds <> '')
		Set @SQLStr += ' AND IAH.WarehouseId in ('+@WarehouseIds+')' + @Ltr;

	If (@ProductIds is not null and @ProductIds <> '')
		Set @SQLStr += ' AND IAD.ProductId in ('+@ProductIds+')' + @Ltr;

	If (@BrandIds is not null and @BrandIds <> '')
		Set @SQLStr += ' AND P.BrandId in ('+@BrandIds+')' + @Ltr;
	
	If (@VendorIds is not null and @VendorIds <> '')
		Set @SQLStr += ' AND P.MainVendorId in ('+@VendorIds+')' + @Ltr;

	If (@ProductCategoryIds is not null and @ProductCategoryIds <> '')
		Set @SQLStr += ' AND PC.Id in ('+@ProductCategoryIds+')'

	If (@MfgDate is not null and @MfgDate <> '')
		Set @SQLStr += ' AND IAD.MfgDate = '''+CAST(@MfgDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@ExpDate is not null and @ExpDate <> '')
		Set @SQLStr += ' AND IAD.ExpDate ='''+CAST(@ExpDate AS VARCHAR(MAX))+'''' + @Ltr;

	If (@EndUserFee > 0 and @EndUserFee is not null)
		Set @SQLStr += ' AND IAD.EndUserFee = '+CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;
	
	If (@BatchNo is not null and @BatchNo <> '')
		Set @SQLStr += ' AND IAD.BatchNo = '''+CAST(@BatchNo AS VARCHAR(MAX))+'''' + @Ltr;

	Set @SQLStr += ' GROUP BY DocumentDate,WarehouseId,ProductId,BatchNo,EndUserFee,ExpDate,MfgDate ' +  @ltr;

	Set @SQLStr += ' 

   	   UNION ALL

   	   SELECT 
       		TH.DocumentDate,
			TH.DocumentDate AS SourceDate,
       		TH.GiverWarehouseId AS WarehouseId,
       		TD.ProductId,
			0 AS OpeningTotalAmount,
       		0 AS TransfredReceiptTotalAmount,
			0 AS ReceiptTotalAmount,
			0 AS SaleReturnReceiptTotalAmount,
			0 AS SaleReturnTotalAmount,
			SUM(TD.TotalAmount) AS SaleTotalAmount,
			0 As PurchaseReturnTotalAmount,
			0 AS NegativeAdjustmentTotalAmount,
			0 AS PositiveAdjustmentTotalAmount,
			0 As TransfredTransferenceTotalAmount,
			0 AS WasteDisposalTotalAmount,
       		CASE 
           		WHEN TD.BatchNo = N'''' THEN NULL 
           		ELSE TD.BatchNo 
       		END AS BatchNo,
       		TD.EndUserFee,
       		TD.ExpDate,
			TD.MfgDate

		FROM Inventory.TransferenceHeaders AS TH WITH(NOLOCK)

   		INNER JOIN Inventory.TransferenceDetails AS TD WITH(NOLOCK)
       		ON TH.Id = TD.HeaderId

		INNER JOIN Common.Products AS P WITH(NOLOCK)
       		ON P.Id = Td.ProductId

		INNER JOIN Common.ProductCategories PC  WITH(NOLOCK)
			ON PC.Id = P.CategoryId

   		INNER JOIN Systm.DocumentStatuses DS WITH(NOLOCK)
       		ON DS.Id = TH.DocumentStatusId

     	 WHERE DS.Code <> 900 AND th.IsFromInventoryTransfer = 0 ' + @ltr;

	IF (@FromDate IS NOT NULL AND @FromDate <> '')
   		SET @SQLStr += ' AND TH.DocumentDate >= ''' + CAST(@FromDate AS VARCHAR(MAX)) + ''''

	IF (@ToDate IS NOT NULL AND @ToDate <> '')
   		SET @SQLStr += ' AND TH.DocumentDate <= ''' + CAST(@ToDate AS VARCHAR(MAX)) + ''''

	IF (@WarehouseIds IS NOT NULL AND @WarehouseIds <> '')
   		SET @SQLStr += ' AND TH.GiverWarehouseId IN (' + @WarehouseIds + ')' + @Ltr;

	IF (@ProductIds IS NOT NULL AND @ProductIds <> '')
   		SET @SQLStr += ' AND TD.ProductId IN (' + @ProductIds + ')' + @Ltr;

	IF (@BrandIds IS NOT NULL AND @BrandIds <> '')
   		SET @SQLStr += ' AND P.BrandId IN (' + @BrandIds + ')' + @Ltr;

	IF (@ProductCategoryIds IS NOT NULL AND @ProductCategoryIds <> '')
   		SET @SQLStr += ' AND PC.Id IN (' + @ProductCategoryIds + ')'

	IF (@VendorIds IS NOT NULL AND @VendorIds <> '')
   		SET @SQLStr += ' AND P.MainVendorId IN (' + @VendorIds + ')' + @Ltr;

	IF (@MfgDate IS NOT NULL AND @MfgDate <> '')
	   SET @SQLStr += ' AND TD.MfgDate = ''' + CAST(@MfgDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@ExpDate IS NOT NULL AND @ExpDate <> '')
   		SET @SQLStr += ' AND TD.ExpDate = ''' + CAST(@ExpDate AS VARCHAR(MAX)) + '''' + @Ltr;

	IF (@EndUserFee > 0 AND @EndUserFee IS NOT NULL)
   		SET @SQLStr += ' AND TD.EndUserFee = ' + CAST(@EndUserFee AS VARCHAR(MAX)) + @Ltr;

	IF (@BatchNo IS NOT NULL AND @BatchNo <> '')
   		SET @SQLStr += ' AND TD.BatchNo = ''' + CAST(@BatchNo AS VARCHAR(MAX)) + '''' + @Ltr;

	SET @SQLStr += ' GROUP BY DocumentDate, GiverWarehouseId, ProductId, BatchNo, EndUserFee, ExpDate,MfgDate ' + @Ltr;
 
Set @SQLStr += ' )'

-- Prepare both temporary sources in the same dynamic batch as the report.
-- Local temp tables created by a nested dynamic batch would go out of scope;
-- therefore these statements are prepended to the final report batch.
SET @HistoricalKeysSQLStr = @SQLStr + '
SELECT DISTINCT
    WarehouseId, ProductId, BatchNo, EndUserFee, ExpDate, MfgDate
INTO #InventoryAgingReportKeys
FROM CTE_InInventoryTransactions;';

-- Reuse the source query and filters, removing only the lower date boundary.
-- The upper date boundary and all non-date filters are preserved.
SET @HistoricalSQLStr = REPLACE
(
    @SQLStr,
    'CTE_InInventoryTransactions',
    'CTE_HistoricalRaw'
);

IF @FromDate IS NOT NULL
BEGIN
    DECLARE @FromDateLiteral varchar(max) = CAST(@FromDate AS varchar(max));

    SET @HistoricalSQLStr = REPLACE(@HistoricalSQLStr, ' AND IOH.OpeningDate >= ''' + @FromDateLiteral + '''', '');
    SET @HistoricalSQLStr = REPLACE(@HistoricalSQLStr, ' AND RH.DocumentDate >= ''' + @FromDateLiteral + '''', '');
    SET @HistoricalSQLStr = REPLACE(@HistoricalSQLStr, ' AND SRH.DocumentDate >= ''' + @FromDateLiteral + '''', '');
    SET @HistoricalSQLStr = REPLACE(@HistoricalSQLStr, ' AND PRH.DocumentDate >= ''' + @FromDateLiteral + '''', '');
    SET @HistoricalSQLStr = REPLACE(@HistoricalSQLStr, ' AND TH.DocumentDate >= ''' + @FromDateLiteral + '''', '');
    SET @HistoricalSQLStr = REPLACE(@HistoricalSQLStr, ' AND WDH.DocumentDate >= ''' + @FromDateLiteral + '''', '');
    SET @HistoricalSQLStr = REPLACE(@HistoricalSQLStr, ' AND IAH.DocumentDate >= ''' + @FromDateLiteral + '''', '');
END;

SET @HistoricalSQLStr += '
SELECT H.*
INTO #HistoricalInventoryTransactions
FROM CTE_HistoricalRaw H
INNER JOIN #InventoryAgingReportKeys K
    ON K.WarehouseId = H.WarehouseId
    AND K.ProductId = H.ProductId
    AND ISNULL(K.BatchNo, '''') = ISNULL(H.BatchNo, '''')
    AND (K.EndUserFee = H.EndUserFee OR (K.EndUserFee IS NULL AND H.EndUserFee IS NULL))
    AND (K.ExpDate = H.ExpDate OR (K.ExpDate IS NULL AND H.ExpDate IS NULL))
    AND (K.MfgDate = H.MfgDate OR (K.MfgDate IS NULL AND H.MfgDate IS NULL));';

SET @SQLStr =
    'IF OBJECT_ID(''tempdb..#InventoryAgingReportKeys'') IS NOT NULL DROP TABLE #InventoryAgingReportKeys;
     IF OBJECT_ID(''tempdb..#HistoricalInventoryTransactions'') IS NOT NULL DROP TABLE #HistoricalInventoryTransactions;
     ' + @HistoricalKeysSQLStr + @HistoricalSQLStr + @SQLStr;

Set @SQLStr += '

, CTE_InventoryLedger AS
(
    SELECT
        DocumentDate,
		SourceDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

		OpeningTotalAmount,
        TransfredReceiptTotalAmount,
        ReceiptTotalAmount,
        SaleReturnReceiptTotalAmount,
        SaleReturnTotalAmount,
        PositiveAdjustmentTotalAmount,
        SaleTotalAmount,
        PurchaseReturnTotalAmount,
        NegativeAdjustmentTotalAmount,
        TransfredTransferenceTotalAmount,
        WasteDisposalTotalAmount,

        ISNULL(OpeningTotalAmount, 0)
        + ISNULL(TransfredReceiptTotalAmount, 0)
        + ISNULL(ReceiptTotalAmount, 0)
        + ISNULL(SaleReturnReceiptTotalAmount, 0)
        + ISNULL(SaleReturnTotalAmount, 0)
        + ISNULL(PositiveAdjustmentTotalAmount, 0)
            AS ReceiptQty,

        ISNULL(SaleTotalAmount, 0)
        + ISNULL(PurchaseReturnTotalAmount, 0)
        + ISNULL(NegativeAdjustmentTotalAmount, 0)
        + ISNULL(TransfredTransferenceTotalAmount, 0)
        + ISNULL(WasteDisposalTotalAmount, 0)
            AS IssueQty

    FROM CTE_InInventoryTransactions ' + @Ltr;


Set @SQLStr += ' )

, CTE_HistoricalInventoryLedger AS
(
    SELECT
        DocumentDate,
        SourceDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,
        OpeningTotalAmount,
        TransfredReceiptTotalAmount,
        ReceiptTotalAmount,
        SaleReturnReceiptTotalAmount,
        SaleReturnTotalAmount,
        PositiveAdjustmentTotalAmount,
        SaleTotalAmount,
        PurchaseReturnTotalAmount,
        NegativeAdjustmentTotalAmount,
        TransfredTransferenceTotalAmount,
        WasteDisposalTotalAmount,
        ISNULL(OpeningTotalAmount, 0)
            + ISNULL(TransfredReceiptTotalAmount, 0)
            + ISNULL(ReceiptTotalAmount, 0)
            + ISNULL(SaleReturnReceiptTotalAmount, 0)
            + ISNULL(SaleReturnTotalAmount, 0)
            + ISNULL(PositiveAdjustmentTotalAmount, 0) AS ReceiptQty,
        ISNULL(SaleTotalAmount, 0)
            + ISNULL(PurchaseReturnTotalAmount, 0)
            + ISNULL(NegativeAdjustmentTotalAmount, 0)
            + ISNULL(TransfredTransferenceTotalAmount, 0)
            + ISNULL(WasteDisposalTotalAmount, 0) AS IssueQty
    FROM #HistoricalInventoryTransactions
)
, CTE_OpeningInventoryBalance AS
(
    SELECT
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,
        SUM(ReceiptQty - IssueQty) AS OpeningInventory
    FROM CTE_HistoricalInventoryLedger
    WHERE @FromDate IS NOT NULL
      AND DocumentDate < @FromDate
    GROUP BY
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate
)

, CTE_DailyMovementBase AS
(
    SELECT
        DocumentDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

		SUM(OpeningTotalAmount) AS SumOpeningTotalAmount,
        SUM(TransfredReceiptTotalAmount) AS SumTransfredReceiptTotalAmount,
        SUM(ReceiptTotalAmount) AS SumReceiptTotalAmount,
        SUM(SaleReturnReceiptTotalAmount) AS SumSaleReturnReceiptTotalAmount,
        SUM(SaleReturnTotalAmount) AS SumSaleReturnTotalAmount,
        SUM(PositiveAdjustmentTotalAmount) AS SumPositiveAdjustmentTotalAmount,

        SUM(SaleTotalAmount) AS SumSaleTotalAmount,
        SUM(PurchaseReturnTotalAmount) AS SumPurchaseReturnTotalAmount,
        SUM(NegativeAdjustmentTotalAmount) AS SumNegativeAdjustmentTotalAmount,
        SUM(TransfredTransferenceTotalAmount) AS SumTransfredTransferenceTotalAmount,
        SUM(WasteDisposalTotalAmount) AS SumWasteDisposalTotalAmount,

        SUM(ReceiptQty) AS ReceiptQty,
        SUM(IssueQty) AS IssueQty
    FROM CTE_InventoryLedger
    GROUP BY
        DocumentDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate ' + @Ltr;

Set @SQLStr += '  ) 

, CTE_DailyMovement AS
(
    SELECT
        D.DocumentDate,
        D.WarehouseId,
        D.ProductId,
        D.BatchNo,
        D.EndUserFee,
        D.ExpDate,
        D.MfgDate,
        D.SumOpeningTotalAmount,
        D.SumTransfredReceiptTotalAmount,
        D.SumReceiptTotalAmount,
        D.SumSaleReturnReceiptTotalAmount,
        D.SumSaleReturnTotalAmount,
        D.SumPositiveAdjustmentTotalAmount,
        D.SumSaleTotalAmount,
        D.SumPurchaseReturnTotalAmount,
        D.SumNegativeAdjustmentTotalAmount,
        D.SumTransfredTransferenceTotalAmount,
        D.SumWasteDisposalTotalAmount,
        D.ReceiptQty,
        D.IssueQty,
        ISNULL(O.OpeningInventory, 0)
        +
        ISNULL
        (
            SUM(D.ReceiptQty - D.IssueQty)
            OVER
            (
                PARTITION BY
                    D.WarehouseId,
                    D.ProductId,
                    D.BatchNo,
                    D.EndUserFee,
                    D.ExpDate,
                    D.MfgDate
                ORDER BY D.DocumentDate
                ROWS BETWEEN UNBOUNDED PRECEDING AND 1 PRECEDING
            ),
            0
        ) AS PreviousInventory,
        LAG(D.DocumentDate) OVER
        (
            PARTITION BY
                D.WarehouseId,
                D.ProductId,
                D.BatchNo,
                D.EndUserFee,
                D.ExpDate,
                D.MfgDate
            ORDER BY D.DocumentDate
        ) AS PreviousDocumentDate
    FROM CTE_DailyMovementBase D
    LEFT JOIN CTE_OpeningInventoryBalance O
        ON O.WarehouseId = D.WarehouseId
        AND O.ProductId = D.ProductId
        AND ISNULL(O.BatchNo, '''') = ISNULL(D.BatchNo, '''')
        AND (O.EndUserFee = D.EndUserFee OR (O.EndUserFee IS NULL AND D.EndUserFee IS NULL))
        AND (O.ExpDate = D.ExpDate OR (O.ExpDate IS NULL AND D.ExpDate IS NULL))
        AND (O.MfgDate = D.MfgDate OR (O.MfgDate IS NULL AND D.MfgDate IS NULL))
)

, CTE_ReceiptLayers AS
(
    SELECT
        ROW_NUMBER() OVER
        (
            PARTITION BY
                WarehouseId,
                ProductId,
                BatchNo,
                EndUserFee,
                ExpDate,
                MfgDate
            ORDER BY
                DocumentDate
        ) AS ReceiptLayerId,

		CASE
            WHEN @CarryForwardActualAge = 20000
                 AND @FromDate IS NOT NULL
                 AND DocumentDate < @FromDate
                THEN @FromDate
            ELSE SourceDate
        END AS ReceiptDate,
        DocumentDate AS ReceiptDocumentDate,

        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

        ReceiptQty,

        SUM(ReceiptQty) OVER
        (
            PARTITION BY
                WarehouseId,
                ProductId,
                BatchNo,
                EndUserFee,
                ExpDate,
                MfgDate
            ORDER BY
                DocumentDate
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) AS ReceiptRunningQty

    FROM CTE_HistoricalInventoryLedger
    WHERE ReceiptQty > 0 
	
	' + @Ltr;

Set @SQLStr += ' )


, CTE_IssueLayers AS
(
    SELECT
        ROW_NUMBER() OVER
        (
            PARTITION BY
                WarehouseId,
                ProductId,
                BatchNo,
                EndUserFee,
                ExpDate,
                MfgDate
            ORDER BY
                DocumentDate

        ) AS IssueLayerId,

        DocumentDate AS IssueDate,

        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

        IssueQty,

        SUM(IssueQty) OVER
        (
            PARTITION BY
                WarehouseId,
                ProductId,
                BatchNo,
                EndUserFee,
                ExpDate,
                MfgDate
            ORDER BY
                DocumentDate
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) AS IssueRunningQty

    FROM CTE_HistoricalInventoryLedger
    WHERE IssueQty > 0  
	
	' + @Ltr;
	
Set @SQLStr += ' )


, CTE_ReceiptRanges AS
(
    SELECT
        R.*,

        SUM(R.ReceiptQty) OVER
        (
            PARTITION BY
                R.WarehouseId,
                R.ProductId,
                ISNULL(R.BatchNo, ''''),
                R.EndUserFee,
                R.ExpDate,
                R.MfgDate
            ORDER BY
                R.ReceiptDocumentDate,
                R.ReceiptLayerId
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) - R.ReceiptQty + 1 AS ReceiptRangeStart,

        SUM(R.ReceiptQty) OVER
        (
            PARTITION BY
                R.WarehouseId,
                R.ProductId,
                ISNULL(R.BatchNo, ''''),
                R.EndUserFee,
                R.ExpDate,
                R.MfgDate
            ORDER BY
                R.ReceiptDocumentDate,
                R.ReceiptLayerId
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) AS ReceiptRangeEnd

    FROM CTE_ReceiptLayers R
	
	' + @Ltr;

Set @SQLStr += ' )

, CTE_IssueRanges AS
(
    SELECT
        I.*,

        SUM(I.IssueQty) OVER
        (
            PARTITION BY
                I.WarehouseId,
                I.ProductId,
                ISNULL(I.BatchNo, ''''),
                I.EndUserFee,
                I.ExpDate,
                I.MfgDate
            ORDER BY
                I.IssueDate,
                I.IssueLayerId
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) - I.IssueQty + 1 AS IssueRangeStart,

        SUM(I.IssueQty) OVER
        (
            PARTITION BY
                I.WarehouseId,
                I.ProductId,
                ISNULL(I.BatchNo, ''''),
                I.EndUserFee,
                I.ExpDate,
                I.MfgDate
            ORDER BY
                I.IssueDate,
                I.IssueLayerId
            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
        ) AS IssueRangeEnd

    FROM CTE_IssueLayers I
	
	' + @Ltr;	

Set @SQLStr += ' )

, CTE_FIFOAllocation AS
(
    SELECT
        I.IssueLayerId,
        I.IssueDate AS IssueDate,
        R.ReceiptLayerId,
        R.ReceiptDate AS ReceiptDate,

        I.WarehouseId,
        I.ProductId,
        I.BatchNo,
        I.EndUserFee,
        I.ExpDate,
        I.MfgDate,

        I.IssueQty,
        R.ReceiptQty,

        CASE
            WHEN R.ReceiptRangeEnd < I.IssueRangeEnd
                THEN R.ReceiptRangeEnd
            ELSE I.IssueRangeEnd
        END
        -
        CASE
            WHEN R.ReceiptRangeStart > I.IssueRangeStart
                THEN R.ReceiptRangeStart
            ELSE I.IssueRangeStart
        END
        + 1 AS AllocatedQty

    FROM CTE_IssueRanges I
    INNER JOIN CTE_ReceiptRanges R
        ON R.WarehouseId = I.WarehouseId
        AND R.ProductId = I.ProductId
        AND ISNULL(R.BatchNo, '''') = ISNULL(I.BatchNo, '''')
        AND R.EndUserFee = I.EndUserFee
        AND R.ExpDate = I.ExpDate
        AND R.MfgDate = I.MfgDate
        AND R.ReceiptRangeStart <= I.IssueRangeEnd
        AND R.ReceiptRangeEnd >= I.IssueRangeStart
        AND R.ReceiptDocumentDate <= I.IssueDate
		
		' + @Ltr;

Set @SQLStr +=	' )

, CTE_DailyIssuedAging AS
(
    SELECT
        IssueDate AS DocumentDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

        SUM(AllocatedQty) AS IssuedQty,

        SUM
        (
            CAST(AllocatedQty AS DECIMAL(28, 6))
            * CAST(DATEDIFF(DAY, ReceiptDate, IssueDate) AS DECIMAL(18, 6))
        ) AS IssuedWeightedAge,

        CAST
        (
            SUM
            (
                CAST(AllocatedQty AS DECIMAL(28, 6))
                * CAST(DATEDIFF(DAY, ReceiptDate, IssueDate) AS DECIMAL(18, 6))
            )
            /
            NULLIF
            (
                SUM(CAST(AllocatedQty AS DECIMAL(28, 6))),
                0
            )
            AS DECIMAL(18, 2)
        ) AS IssuedSleepDays

    FROM CTE_FIFOAllocation

    WHERE AllocatedQty > 0
      AND (@FromDate IS NULL OR IssueDate >= @FromDate)
      AND (@ToDate IS NULL OR IssueDate <= @ToDate)

    GROUP BY
        IssueDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate

 ' + @Ltr;


Set @SQLStr +=	' )



, CTE_DailyReceiptLayers AS
(
    SELECT
        D.DocumentDate,
        D.WarehouseId,
        D.ProductId,
        D.BatchNo,
        D.EndUserFee,
        D.ExpDate,
        D.MfgDate,
        R.ReceiptLayerId,
        R.ReceiptDate,
        R.ReceiptQty,


        ISNULL(SUM(F.AllocatedQty), 0) AS ConsumedQty,

        R.ReceiptQty
        - ISNULL(SUM(F.AllocatedQty), 0) AS RemainingQty

    FROM CTE_DailyMovement D

    INNER JOIN CTE_ReceiptRanges R
        ON R.WarehouseId = D.WarehouseId
        AND R.ProductId = D.ProductId
        AND ISNULL(R.BatchNo, '''') = ISNULL(D.BatchNo, '''')
        AND R.EndUserFee = D.EndUserFee
        AND R.ExpDate = D.ExpDate
        AND R.MfgDate = D.MfgDate
        AND R.ReceiptDocumentDate <= D.DocumentDate

    LEFT JOIN CTE_FIFOAllocation F
        ON F.ReceiptLayerId = R.ReceiptLayerId
        AND F.WarehouseId = R.WarehouseId
        AND F.ProductId = R.ProductId
        AND ISNULL(F.BatchNo, '''') = ISNULL(R.BatchNo, '''')
        AND F.EndUserFee = R.EndUserFee
        AND F.ExpDate = R.ExpDate
        AND F.MfgDate = R.MfgDate
        AND F.IssueDate <= D.DocumentDate

    GROUP BY
        D.DocumentDate,
        D.WarehouseId,
        D.ProductId,
        D.BatchNo,
        D.EndUserFee,
        D.ExpDate,
        D.MfgDate,
        R.ReceiptLayerId,
        R.ReceiptDate,
        R.ReceiptQty ' + @Ltr;

Set @SQLStr +=	' )

, CTE_DailyAging AS
(
    SELECT
        DocumentDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,
        SUM(RemainingQty) AS EndingInventory,

        CAST
        (
            SUM
            (
                RemainingQty
                * DATEDIFF(DAY, ReceiptDate, DocumentDate)
            )
            / NULLIF(SUM(RemainingQty), 0)
            AS DECIMAL(18, 2)
        ) AS SleepDays,
        SUM
        (
            CASE
                WHEN DATEDIFF(DAY, ReceiptDate, DocumentDate)
                     BETWEEN 0 AND 30
                THEN RemainingQty
                ELSE 0
            END
        ) AS Aging_0_30,
        SUM
        (
            CASE
                WHEN DATEDIFF(DAY, ReceiptDate, DocumentDate)
                     BETWEEN 31 AND 90
                THEN RemainingQty
                ELSE 0
            END
        ) AS Aging_31_90,
        SUM
        (
            CASE
                WHEN DATEDIFF(DAY, ReceiptDate, DocumentDate)
                     BETWEEN 91 AND 180
                THEN RemainingQty
                ELSE 0
            END
        ) AS Aging_91_180,
        SUM
        (
            CASE
                WHEN DATEDIFF(DAY, ReceiptDate, DocumentDate) > 180
                THEN RemainingQty
                ELSE 0
            END
        ) AS Aging_Over_180

    FROM CTE_DailyReceiptLayers

    WHERE RemainingQty > 0

    GROUP BY
        DocumentDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate  ' + @Ltr;

Set @SQLStr +=	' )


, CTE_LastDailyMovement AS
(
    SELECT
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,
        MAX(DocumentDate) AS LastDocumentDate

    FROM CTE_DailyMovement

    GROUP BY
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate  ' + @Ltr;

Set @SQLStr +=	' ) 


,CTE_SummaryIssuedAging AS
(
    SELECT
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

        SUM(IssuedQty) AS IssuedQty,
        SUM(IssuedWeightedAge) AS IssuedWeightedAge,

        CAST
        (
            SUM(IssuedWeightedAge)
            / NULLIF(SUM(IssuedQty), 0)
            AS DECIMAL(18, 2)
        ) AS OutboundDormancyDays

    FROM CTE_DailyIssuedAging

    GROUP BY
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate 
		
		' + @Ltr;

Set @SQLStr +=	' )

,CTE_SummaryEndingAging AS
(
    SELECT
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

        EndingInventory,

        CAST
        (
            SleepDays + DATEDIFF(DAY, DocumentDate, @ToDate)
            AS DECIMAL(18, 2)
        ) AS RemainingInventoryAgeDays

    FROM
    (
        SELECT
            A.*,

            ROW_NUMBER() OVER
            (
                PARTITION BY
                    WarehouseId,
                    ProductId,
                    BatchNo,
                    EndUserFee,
                    ExpDate,
                    MfgDate

                ORDER BY DocumentDate DESC
            ) AS RN

        FROM CTE_DailyAging A

        WHERE DocumentDate <= @ToDate
    ) A

    WHERE RN = 1

' + @Ltr;

Set @SQLStr += ' )

, CTE_PreviousInventoryAging AS
(
    SELECT
        R.WarehouseId,
        R.ProductId,
        R.BatchNo,
        R.EndUserFee,
        R.ExpDate,
        R.MfgDate,
        CAST
        (
            SUM(R.ReceiptQty - ISNULL(PrevIssues.AllocatedQty, 0))
            AS DECIMAL(18, 2)
        ) AS PreviousInventory,
        CAST
        (
            SUM
            (
                (R.ReceiptQty - ISNULL(PrevIssues.AllocatedQty, 0))
                * DATEDIFF
                  (
                      DAY,
                      CASE
                          WHEN @CarryForwardActualAge = 1 THEN R.ReceiptDate
                          ELSE @FromDate
                      END,
                      @FromDate
                  )
            )
            / NULLIF
              (
                  SUM(R.ReceiptQty - ISNULL(PrevIssues.AllocatedQty, 0)),
                  0
              )
            AS DECIMAL(18, 2)
        ) AS PreviousInventorySleepDays
    FROM CTE_ReceiptRanges R
    OUTER APPLY
    (
        SELECT SUM(F.AllocatedQty) AS AllocatedQty
        FROM CTE_FIFOAllocation F
        WHERE F.ReceiptLayerId = R.ReceiptLayerId
          AND F.WarehouseId = R.WarehouseId
          AND F.ProductId = R.ProductId
          AND ISNULL(F.BatchNo, '''') = ISNULL(R.BatchNo, '''')
          AND F.EndUserFee = R.EndUserFee
          AND F.ExpDate = R.ExpDate
          AND F.MfgDate = R.MfgDate
          AND F.IssueDate < @FromDate
    ) PrevIssues
    WHERE @FromDate IS NOT NULL
      AND R.ReceiptDocumentDate < @FromDate
    GROUP BY
        R.WarehouseId,
        R.ProductId,
        R.BatchNo,
        R.EndUserFee,
        R.ExpDate,
        R.MfgDate
    HAVING SUM(R.ReceiptQty - ISNULL(PrevIssues.AllocatedQty, 0)) > 0
)

, CTE_RemainingReceiptLayers AS
(
    SELECT
        R.ReceiptLayerId,
        R.ReceiptDate,

        R.WarehouseId,
        R.ProductId,
        R.BatchNo,
        R.EndUserFee,
        R.ExpDate,
        R.MfgDate,

        R.ReceiptQty,

        ISNULL(SUM(F.AllocatedQty), 0) AS ConsumedQty,

        R.ReceiptQty
            - ISNULL(SUM(F.AllocatedQty), 0) AS RemainingQty

    FROM CTE_ReceiptRanges R

    LEFT JOIN CTE_FIFOAllocation F
        ON F.ReceiptLayerId = R.ReceiptLayerId
        AND F.WarehouseId = R.WarehouseId
        AND F.ProductId = R.ProductId
        AND ISNULL(F.BatchNo, '''') = ISNULL(R.BatchNo, '''')
        AND F.EndUserFee = R.EndUserFee
        AND F.ExpDate = R.ExpDate
        AND F.MfgDate = R.MfgDate

    GROUP BY
        R.ReceiptLayerId,
        R.ReceiptDate,

        R.WarehouseId,
        R.ProductId,
        R.BatchNo,
        R.EndUserFee,
        R.ExpDate,
        R.MfgDate,
        R.ReceiptQty ' + @Ltr;


Set @SQLStr +=	' )

, CTE_DailyTransactionSummary AS
(
    SELECT
        DocumentDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

        SUM(ISNULL(OpeningTotalAmount, 0))
            AS SumOpeningTotalAmount,

        SUM(ISNULL(TransfredReceiptTotalAmount, 0))
            AS SumTransfredReceiptTotalAmount,

        SUM(ISNULL(ReceiptTotalAmount, 0))
            AS SumReceiptTotalAmount,

        SUM(ISNULL(SaleReturnReceiptTotalAmount, 0))
            AS SumSaleReturnReceiptTotalAmount,

        SUM(ISNULL(SaleReturnTotalAmount, 0))
            AS SumSaleReturnTotalAmount,

        SUM(ISNULL(SaleTotalAmount, 0))
            AS SumSaleTotalAmount,

        SUM(ISNULL(PurchaseReturnTotalAmount, 0))
            AS SumPurchaseReturnTotalAmount,

        SUM(ISNULL(NegativeAdjustmentTotalAmount, 0))
            AS SumNegativeAdjustmentTotalAmount,

        SUM(ISNULL(PositiveAdjustmentTotalAmount, 0))
            AS SumPositiveAdjustmentTotalAmount,

        SUM(ISNULL(TransfredTransferenceTotalAmount, 0))
            AS SumTransfredTransferenceTotalAmount,

        SUM(ISNULL(WasteDisposalTotalAmount, 0))
            AS SumWasteDisposalTotalAmount

    FROM CTE_InInventoryTransactions

    GROUP BY
        DocumentDate,
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate ' + @Ltr;

Set @SQLStr +=	' )

, CTE_DetailReport AS
(
    SELECT
        0 AS AGG,

        D.WarehouseId,
        D.ProductId,
        D.EndUserFee,
        D.ExpDate,
        D.MfgDate,
        D.MfgDate AS SortMfgDate,
        D.BatchNo,

        NULL AS MaxDormancyDays,

        D.DocumentDate,

        D.SumOpeningTotalAmount,
        D.SumTransfredReceiptTotalAmount,
        D.SumReceiptTotalAmount,
        D.SumSaleReturnReceiptTotalAmount,
        D.SumSaleReturnTotalAmount,
        D.SumPositiveAdjustmentTotalAmount,

        D.SumSaleTotalAmount,
        D.SumPurchaseReturnTotalAmount,
        D.SumNegativeAdjustmentTotalAmount,
        D.SumTransfredTransferenceTotalAmount,
        D.SumWasteDisposalTotalAmount,

        D.ReceiptQty AS AllReceipt,
        D.IssueQty AS AllTransference,
        D.PreviousInventory AS PreviousDaysBalance,

        ISNULL
        (
            D.PreviousInventory
            + D.ReceiptQty
            - D.IssueQty,
            0
        ) AS Remaind,

        P.Code AS ProductCode,
        P.Name_FA AS ProductName,

        W.Code AS WarehouseCode,
        W.Name_FA AS WarehouseName,

        FORMAT(D.MfgDate, ''yyyy/MM/dd'', ''fa-IR'') AS MfgDateDisplay,
        FORMAT(D.ExpDate, ''yyyy/MM/dd'', ''fa-IR'') AS ExpDateDisplay,
        FORMAT(D.DocumentDate, ''yyyy/MM/dd'', ''fa-IR'') AS DocumentDateDisplay,

        CASE
            WHEN ISNULL(IA.IssuedQty, 0) > 0
                THEN IA.IssuedSleepDays
            ELSE NULL
        END AS OutboundDormancyDays,

		CASE
			WHEN ISNULL(A.EndingInventory, 0) > 0
				THEN
					CASE
						WHEN D.DocumentDate = LDM.LastDocumentDate
							THEN A.SleepDays + DATEDIFF(DAY, D.DocumentDate, @ToDate)
						ELSE A.SleepDays
					END
			ELSE NULL
		END AS RemainingInventoryAgeDays,

		' + @Ltr;

		Set @SQLStr += '

        CASE
            WHEN ISNULL(IA.IssuedQty, 0) <= 0
                 AND ISNULL(A.EndingInventory, 0) > 0
                THEN
                    CASE
                        WHEN D.DocumentDate = LDM.LastDocumentDate
                            THEN A.SleepDays + DATEDIFF(DAY, D.DocumentDate, @ToDate)
                        ELSE A.SleepDays
                    END
            WHEN ISNULL(A.EndingInventory, 0) <= 0
                 AND ISNULL(IA.IssuedQty, 0) > 0
                THEN IA.IssuedSleepDays
            ELSE
                CAST
                (
                    (
                        ISNULL(IA.IssuedWeightedAge, 0)
                        +
                        (
                            CAST(ISNULL(A.EndingInventory, 0) AS DECIMAL(28, 6))
                            *
                            CAST(ISNULL(A.SleepDays, 0) AS DECIMAL(18, 6))
                        )
                    )
                    /
                    NULLIF
                    (
                        CAST(ISNULL(IA.IssuedQty, 0) AS DECIMAL(28, 6))
                        +
                        CAST(ISNULL(A.EndingInventory, 0) AS DECIMAL(28, 6)),
                        0
                    )
                    AS DECIMAL(18, 2)
                )
        END AS CombinedDormancyDays,

        0 AS IsSummary,

        ROW_NUMBER() OVER
        (
            ORDER BY
                D.WarehouseId,
                D.DocumentDate,
                D.ProductId,
                D.EndUserFee,
                D.ExpDate,
                D.MfgDate,
                D.BatchNo
        ) AS RowNumber,

        COUNT(*) OVER () AS TotalCount

    FROM CTE_DailyMovement D

    LEFT JOIN CTE_DailyAging A
        ON A.DocumentDate = D.DocumentDate
        AND A.WarehouseId = D.WarehouseId
        AND A.ProductId = D.ProductId
        AND ISNULL(A.BatchNo, '''') = ISNULL(D.BatchNo, '''')
        AND A.EndUserFee = D.EndUserFee
        AND A.ExpDate = D.ExpDate
        AND A.MfgDate = D.MfgDate

	LEFT JOIN CTE_LastDailyMovement LDM
		ON LDM.WarehouseId = D.WarehouseId
		AND LDM.ProductId = D.ProductId
		AND ISNULL(LDM.BatchNo, '''') = ISNULL(D.BatchNo, '''')
		AND LDM.EndUserFee = D.EndUserFee
		AND LDM.ExpDate = D.ExpDate
		AND LDM.MfgDate = D.MfgDate

    LEFT JOIN CTE_DailyIssuedAging IA
        ON IA.DocumentDate = D.DocumentDate
        AND IA.WarehouseId = D.WarehouseId
        AND IA.ProductId = D.ProductId
        AND ISNULL(IA.BatchNo, '''') = ISNULL(D.BatchNo, '''')
        AND IA.EndUserFee = D.EndUserFee
        AND IA.ExpDate = D.ExpDate
        AND IA.MfgDate = D.MfgDate

    LEFT JOIN Common.Products P
        ON P.Id = D.ProductId

    LEFT JOIN Common.Warehouses W
        ON W.Id = D.WarehouseId

' + @Ltr;

Set @SQLStr += ' )

, CTE_DetailPreviousBalance AS
(
    SELECT
        0 AS AGG,
        B.WarehouseId,
        B.ProductId,
        B.EndUserFee,
        B.ExpDate,
        B.MfgDate,
        B.MfgDate AS SortMfgDate,
        B.BatchNo,
        NULL AS MaxDormancyDays,
        @FromDate AS DocumentDate,
        0 AS SumOpeningTotalAmount,
        0 AS SumTransfredReceiptTotalAmount,
        0 AS SumReceiptTotalAmount,
        0 AS SumSaleReturnReceiptTotalAmount,
        0 AS SumSaleReturnTotalAmount,
        0 AS SumPositiveAdjustmentTotalAmount,
        0 AS SumSaleTotalAmount,
        0 AS SumPurchaseReturnTotalAmount,
        0 AS SumNegativeAdjustmentTotalAmount,
        0 AS SumTransfredTransferenceTotalAmount,
        0 AS SumWasteDisposalTotalAmount,
        0 AS AllReceipt,
        0 AS AllTransference,
        B.PreviousInventory AS PreviousDaysBalance,
        B.PreviousInventory AS Remaind,
        P.Code AS ProductCode,
        P.Name_FA AS ProductName,
        W.Code AS WarehouseCode,
        W.Name_FA AS WarehouseName,
        FORMAT(B.MfgDate, ''yyyy/MM/dd'', ''fa-IR'') AS MfgDateDisplay,
        FORMAT(B.ExpDate, ''yyyy/MM/dd'', ''fa-IR'') AS ExpDateDisplay,
        FORMAT(@FromDate, ''yyyy/MM/dd'', ''fa-IR'') AS DocumentDateDisplay,
        NULL AS OutboundDormancyDays,
        B.PreviousInventorySleepDays AS RemainingInventoryAgeDays,
        B.PreviousInventorySleepDays AS CombinedDormancyDays,
        0 AS IsSummary
    FROM CTE_PreviousInventoryAging B
    LEFT JOIN Common.Products P ON P.Id = B.ProductId
    LEFT JOIN Common.Warehouses W ON W.Id = B.WarehouseId
)

, CTE_DetailAgingAverage AS
(
    SELECT
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate,

        AVG(CombinedDormancyDays) AS AverageCombinedDormancyDays

    FROM CTE_DetailReport

    WHERE
        ISNULL(OutboundDormancyDays, 0) <> 0
        OR ISNULL(RemainingInventoryAgeDays, 0) <> 0

    GROUP BY
        WarehouseId,
        ProductId,
        BatchNo,
        EndUserFee,
        ExpDate,
        MfgDate ' + @Ltr;

Set @SQLStr += ' )

, CTE_SummaryReport AS
(
    SELECT
        1 AS AGG,

        D.WarehouseId,
        D.ProductId,
        D.EndUserFee,
        D.ExpDate,

        NULL AS MfgDate,

        D.BatchNo,

        ISNULL(MAX(SEA.RemainingInventoryAgeDays), 0)
            AS MaxDormancyDays,

        MAX(D.DocumentDate) AS DocumentDate,

        SUM(D.SumOpeningTotalAmount)
            AS SumOpeningTotalAmount,

        SUM(D.SumTransfredReceiptTotalAmount)
            AS SumTransfredReceiptTotalAmount,

        SUM(D.SumReceiptTotalAmount)
            AS SumReceiptTotalAmount,

        SUM(D.SumSaleReturnReceiptTotalAmount)
            AS SumSaleReturnReceiptTotalAmount,

        SUM(D.SumSaleReturnTotalAmount)
            AS SumSaleReturnTotalAmount,

        SUM(D.SumPositiveAdjustmentTotalAmount)
            AS SumPositiveAdjustmentTotalAmount,

        SUM(D.SumSaleTotalAmount)
            AS SumSaleTotalAmount,

        SUM(D.SumPurchaseReturnTotalAmount)
            AS SumPurchaseReturnTotalAmount,

        SUM(D.SumNegativeAdjustmentTotalAmount)
            AS SumNegativeAdjustmentTotalAmount,

        SUM(D.SumTransfredTransferenceTotalAmount)
            AS SumTransfredTransferenceTotalAmount,

        SUM(D.SumWasteDisposalTotalAmount)
            AS SumWasteDisposalTotalAmount,

        NULL AS AllReceipt,
        NULL AS AllTransference,

        NULL AS PreviousDaysBalance,
        NULL AS Remaind,

        P.Code AS ProductCode,
        P.Name_FA AS ProductName,

        W.Code AS WarehouseCode,
        N''خواب کلی کالا:'' AS WarehouseName,

        MAX(SIA.OutboundDormancyDays)
            AS OutboundDormancyDays,

		MAX(DAA.AverageCombinedDormancyDays)
            AS RemainingInventoryAgeDays,

        MAX(DAA.AverageCombinedDormancyDays)
            AS CombinedDormancyDays,

        NULL AS MfgDateDisplay,

        FORMAT(
            D.ExpDate,
            ''yyyy/MM/dd'',
            ''fa-IR''
        ) AS ExpDateDisplay,

        FORMAT(
            MAX(D.DocumentDate),
            ''yyyy/MM/dd'',
            ''fa-IR''
        ) AS DocumentDateDisplay,

        1 AS IsSummary,
        D.MfgDate AS SortMfgDate

    FROM CTE_DailyMovement D ' + @Ltr;

Set @SQLStr += '

    LEFT JOIN CTE_SummaryIssuedAging SIA
        ON SIA.WarehouseId = D.WarehouseId
        AND SIA.ProductId = D.ProductId
        AND ISNULL(SIA.BatchNo, '''') = ISNULL(D.BatchNo, '''')
        AND SIA.EndUserFee = D.EndUserFee
        AND SIA.ExpDate = D.ExpDate
        AND SIA.MfgDate = D.MfgDate

	 LEFT JOIN CTE_DetailAgingAverage DAA
        ON DAA.WarehouseId = D.WarehouseId
        AND DAA.ProductId = D.ProductId
        AND ISNULL(DAA.BatchNo, '''') = ISNULL(D.BatchNo, '''')
        AND DAA.EndUserFee = D.EndUserFee
        AND DAA.ExpDate = D.ExpDate
        AND DAA.MfgDate = D.MfgDate

    LEFT JOIN CTE_SummaryEndingAging SEA
        ON SEA.WarehouseId = D.WarehouseId
        AND SEA.ProductId = D.ProductId
        AND ISNULL(SEA.BatchNo, '''') = ISNULL(D.BatchNo, '''')
        AND SEA.EndUserFee = D.EndUserFee
        AND SEA.ExpDate = D.ExpDate
        AND SEA.MfgDate = D.MfgDate

    LEFT JOIN Common.Products P
        ON P.Id = D.ProductId

    LEFT JOIN Common.Warehouses W
        ON W.Id = D.WarehouseId

    GROUP BY
        D.WarehouseId,
        D.ProductId,
        D.BatchNo,
        D.EndUserFee,
        D.ExpDate,
        D.MfgDate,
        P.Code,
        P.Name_FA,
        W.Code

' + @Ltr;



Set @SQLStr += ' )

, CTE_FinalReport AS
(
    SELECT
        AGG,
        WarehouseId,
        ProductId,
        EndUserFee,
        ExpDate,
        MfgDate,
        BatchNo,
        MaxDormancyDays,
        DocumentDate,

        SumOpeningTotalAmount,
        SumTransfredReceiptTotalAmount,
        SumReceiptTotalAmount,
        SumSaleReturnReceiptTotalAmount,
        SumSaleReturnTotalAmount,
        SumPositiveAdjustmentTotalAmount,
        SumSaleTotalAmount,
        SumPurchaseReturnTotalAmount,
        SumNegativeAdjustmentTotalAmount,
        SumTransfredTransferenceTotalAmount,
        SumWasteDisposalTotalAmount,

        AllReceipt,
        AllTransference,
        PreviousDaysBalance,
        Remaind,

        ProductCode,
        ProductName,
        WarehouseCode,
        WarehouseName,

        OutboundDormancyDays,
        RemainingInventoryAgeDays,
        CombinedDormancyDays,

        MfgDateDisplay,
        ExpDateDisplay,
        DocumentDateDisplay,

        IsSummary,
        SortMfgDate

    FROM CTE_DetailReport

    UNION ALL

    SELECT
        AGG,
        WarehouseId,
        ProductId,
        EndUserFee,
        ExpDate,
        MfgDate,
        BatchNo,
        MaxDormancyDays,
        DocumentDate,
        SumOpeningTotalAmount,
        SumTransfredReceiptTotalAmount,
        SumReceiptTotalAmount,
        SumSaleReturnReceiptTotalAmount,
        SumSaleReturnTotalAmount,
        SumPositiveAdjustmentTotalAmount,
        SumSaleTotalAmount,
        SumPurchaseReturnTotalAmount,
        SumNegativeAdjustmentTotalAmount,
        SumTransfredTransferenceTotalAmount,
        SumWasteDisposalTotalAmount,
        AllReceipt,
        AllTransference,
        PreviousDaysBalance,
        Remaind,
        ProductCode,
        ProductName,
        WarehouseCode,
        WarehouseName,
        OutboundDormancyDays,
        RemainingInventoryAgeDays,
        CombinedDormancyDays,
        MfgDateDisplay,
        ExpDateDisplay,
        DocumentDateDisplay,
        IsSummary,
        SortMfgDate
    FROM CTE_DetailPreviousBalance

    UNION ALL

    SELECT
        AGG,
        WarehouseId,
        ProductId,
        EndUserFee,
        ExpDate,
        MfgDate,
        BatchNo,
        MaxDormancyDays,
        DocumentDate,

        SumOpeningTotalAmount,
        SumTransfredReceiptTotalAmount,
        SumReceiptTotalAmount,
        SumSaleReturnReceiptTotalAmount,
        SumSaleReturnTotalAmount,
        SumPositiveAdjustmentTotalAmount,
        SumSaleTotalAmount,
        SumPurchaseReturnTotalAmount,
        SumNegativeAdjustmentTotalAmount,
        SumTransfredTransferenceTotalAmount,
        SumWasteDisposalTotalAmount,

        AllReceipt,
        AllTransference,
        PreviousDaysBalance,
        Remaind,

        ProductCode,
        ProductName,
        WarehouseCode,
        WarehouseName,

        OutboundDormancyDays,
        RemainingInventoryAgeDays,
        CombinedDormancyDays,

        MfgDateDisplay,
        ExpDateDisplay,
        DocumentDateDisplay,

        IsSummary,
        SortMfgDate

    FROM CTE_SummaryReport

	' + @Ltr;

Set @SQLStr +=	' )

SELECT
    *,
    
	CASE
			WHEN IsSummary = 1
			THEN 0
			ELSE
				SUM
				(
					CASE
						WHEN IsSummary = 0 THEN 1
						ELSE 0
					END
				)
				OVER
				(
					ORDER BY
						WarehouseId,
						ProductId,
						BatchNo,
						SortMfgDate,
						ExpDate,
						EndUserFee,
						CASE
							WHEN IsSummary = 1 THEN 1
							ELSE 0
						END,
						CASE WHEN PreviousDaysBalance > 0 AND AllReceipt = 0 AND AllTransference = 0 AND DocumentDate = @FromDate THEN 0 ELSE 1 END,
						DocumentDate
					ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW
				)
	END AS RowNumber,

    COUNT(*) OVER () AS TotalCount

FROM CTE_FinalReport

ORDER BY
    WarehouseId,
    ProductId,
    BatchNo,
    SortMfgDate,
    ExpDate,
    EndUserFee,

    CASE
        WHEN IsSummary = 1 THEN 1
        ELSE 0
    END,

    CASE WHEN PreviousDaysBalance > 0 AND AllReceipt = 0 AND AllTransference = 0 AND DocumentDate = @FromDate THEN 0 ELSE 1 END,
    DocumentDate
	
	' +  @ltr;
If (@WithPaging IS NOT NULL AND @WithPaging = 1)
    Set @SQLStr +=
        ' OFFSET '
        + CAST(@Skip AS VARCHAR(MAX))
        + ' ROWS FETCH NEXT '
        + CAST(@Fetch AS VARCHAR(MAX))
        + ' ROWS ONLY;' + @Ltr;

--SELECT @SQLStr;

EXECUTE sp_executesql @SQLStr
        ,N'@ToDate DATE, @FromDate DATE, @CarryForwardActualAge INT',
        @ToDate = @ToDate,
        @FromDate = @FromDate,
        @CarryForwardActualAge = @CarryForwardActualAge;
GO
--************************** InventoryAgingReport **************************
