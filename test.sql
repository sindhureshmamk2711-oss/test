 USE [AAD]
GO

/****** Object:  StoredProcedure [dbo].[usp_al_import_order]    Script Date: 4/29/2026 3:18:44 PM ******/
SET ANSI_NULLS ON
GO

SET QUOTED_IDENTIFIER ON
GO

CREATE OR ALTER       PROCEDURE [dbo].[usp_al_import_order]
    @in_vchHostGroupID          NVARCHAR(36)

AS

-- *******************************************************************************
-- Stored Procedure: usp_al_import_order
-- *******************************************************************************
-- Database Name: AAD
-- Database User Name: dbo
-- *******************************************************************************
--
--  The purpose of this stored procedure is to take data from the host interface
--  tables and place that data into the WA base order tables.
--
--  Notes:
--
--
--  Target:
--	    SQL Server
--
-- ********************************************************************************
--      Copyright HighJump.  All Rights Reserved.  HighJump is a trademark of HighJump Software Inc.
--      For a complete copyright notice, see “HighJump Advantage Application Database Installation Guide”.
-- ********************************************************************************

--**************************************************************************
--  	Copyright HelloFresh Inc.  All Rights Reserved.
--**************************************************************************
--	PURPOSE:The purpose of this stored procedure
--	DESCRIPTION:XXXX
--     CALLED BY : Page Id, Process Object
-- 	Date      	Version 	By   	Description
-- 	----------	------- 	---  	------------------------------------
-- 	2024-08-19    v1.0      CH  	HJPDD-8648 Work order import into t_order/order_detail table (with target sub recipe count)
-- 	2024-08-29    v1.1      RB  	HJPDD-8708 Work order import auto release
--  2024-09-24	  v1.2      CH      HJPDD-8924 Use public.rte.work-order.v2 for work order import
--  2024-01-06	  v1.3      CH      HJPDD-13318 Create BOM & Aggregated BOM for missing Garnish Items -> WMS.02
--  2025-02-03    V1.4      CH      HJPDD-14636 Work Order Staging/Cook Day and Shift Editing
-- 	2025-02-11    v1.5      RB	    HJPDD-13300 F_ WO Cancellation and Return from Staging
-- 	2025-04-07    v1.6      Amit    HJPDD-15726 Log in ORC & ORDC tables when order is imported
-- 	2025-05-02    v1.7      RB		HJPDD-18206 Work Order Import Status Errors
-- 	2025-06-02    v1.8      AndyR	HJPDD-19329 Urgent WO processing
-- 	2025-07-02    v1.9      RK		HJPDD-20808 WO Integration: Requested Quantities were Rounded before Summed
-- 	2026-01-07    v2.0     	NC		HJPDD-27031 WO Target Reduction in Staging
-- 	2026-02-03    v2.1      AndyR	HJPDD-28572 Recipe WO processing
--  2026-02-05    v2.2      YA      HJPDD-26164 F_EU - UOM should be in metric units for raw material SKUs in WOs
--  2026-03-06    v2.3      YA      HJPDD-26105 Sub Meal WO Batching - Work Order Import Changes for the Batched Work Orders Schema
-- 	2026-03-12    v2.4      YA      HJPDD-30494 Work Order Import UoM Issue
--  2026-05-04    v2.5      YA      HJPDD-32882 Unbatched WOs processing
-- ***************************************************************************


DECLARE
    -- Error handling and logging variables.
    @c_vchObjName               NVARCHAR(30),
    @v_nLogLevel                INTEGER,
    @v_nSysErrorNum             INTEGER,
    @v_nTranCount				INTEGER,
	@v_nRetryCount				INTEGER,
	@v_nXstate					INTEGER,
    @v_nSysRowCount             INTEGER,
    @v_nReturn                  INTEGER,
    @v_nCount                   INTEGER,
	@v_nErrCount				INTEGER,
	@v_vchErrMsg				NVARCHAR(MAX),
	@v_nHostOrderID				INTEGER,
	@v_vchCode                  uddt_output_code,
    @v_vchMsg                   uddt_output_msg,
    @c_nErrorLineOffSet			INTEGER,

    -- Local Variables
    @v_nOrderCount              INTEGER,
    @v_nRemainingQty            INTEGER,
    @v_nTranPlanQty             INTEGER,
	@v_nguid					UNIQUEIDENTIFIER, -- HJPDD-11318-CH

	@v_inHost_order_detail_id	INTEGER,
	@v_inHost_order_master_id	INTEGER,
	@v_inHost_group_id			NVARCHAR(36),
	@v_vchWh_id					NVARCHAR(10),
	@v_vchOrder_number			NVARCHAR(30),
	@v_vchLine_number			NVARCHAR(3),
	@v_vchItem_number			NVARCHAR(30),
	@v_vchLot_number			NVARCHAR(15),
	@v_vchGen_att_value1		NVARCHAR(250),
	@v_vchGen_att_value2		NVARCHAR(250),
	@v_vchGen_att_value3		NVARCHAR(250),
	@v_vchGen_att_value4		NVARCHAR(250),
	@v_vchGen_att_value5		NVARCHAR(250),
	@v_vchGen_att_value6		NVARCHAR(250),
	@v_vchGen_att_value7		NVARCHAR(250),
	@v_vchGen_att_value8		NVARCHAR(250),
	@v_vchGen_att_value9		NVARCHAR(250),
	@v_vchGen_att_value10		NVARCHAR(250),
	@v_vchGen_att_value11		NVARCHAR(250),
    @out_vchErrMsg				NVARCHAR(100),
    @out_nStoAttId				BIGINT,
    @v_vchReleaseSprocName      NVARCHAR(100),
	@out_vchCode				NVARCHAR(500),
	@out_vchMsg					NVARCHAR(500),
    @out_vchMessage             NVARCHAR(500),
	--TMSIM
    @v_chMsgWh_id  		    	NCHAR(10),
    @v_chMsgOrder_number		NCHAR(30),
	@v_vchWh_id_Loop			NVARCHAR(10),
	@v_vchOrder_number_Loop		NVARCHAR(30),
	@v_MessageName              NVARCHAR(100),
	@v_vchMessageData			NVARCHAR(4000),
    @v_nEndPoint                INTEGER,
	--Import Error description constants
    @c_vchInvWhId			    NVARCHAR(100),
	@c_vchInvOrderNumber		NVARCHAR(100),
    @c_vchInvORMProcCode		NVARCHAR(100),
	@c_vchOrderCanNotBeDeleted	NVARCHAR(100),
	@c_vchInvItemOnOrder		NVARCHAR(100),
	@c_vchDupOrderWhId			NVARCHAR(100),
	@c_vchDupOrderDetailLine	NVARCHAR(100),
	@c_vchDupOrderComment		NVARCHAR(100),
	@c_vchDupOrderDetailComment	NVARCHAR(100),
	@c_vchOrderBeingPicked	    NVARCHAR(100),
	@c_vchWorkOrderBeingPicked	NVARCHAR(100), --v1.4
	@c_vchWorkOrderTargetIncreaseRestricted	NVARCHAR(100), --v2.0
	@c_vchParentRecMissing      NVARCHAR(100),
	@c_vchWrongOrderType		NVARCHAR(100),
	@c_vchLineNumberMissing     NVARCHAR(100),
	@c_vchQuantity				NVARCHAR(100),
	@c_vchMissingComment		NVARCHAR(100),
	@c_vchInvalidLineNumber		NVARCHAR(100),
	@c_vchInvalidClientCode		NVARCHAR(100),
	@c_vchOrderAllocating		NVARCHAR(100),
	@c_vchInvalidCollectionID   NVARCHAR(100),
	@wh_id 						NVARCHAR(30),--v1.8 
	@flag_wo_urgent				INT,--v1.8 
	@cook_shift_time_1			TIME,--v1.8 
	@cook_shift_time_2			TIME --v1.8 
	,@v_vchTargetWhID			NVARCHAR(10), --v2.0
	@v_vchTargetOrderNumber		NVARCHAR(30), --v2.0
	@v_vchOldTarget				NVARCHAR(100), --v2.0
	@v_vchNewTarget				NVARCHAR(100), --v2.0
	@v_ftCalculatedTarget		FLOAT, --v2.0
	@c_vchRecipeWoStatus		NVARCHAR(100) --2.1


--v1.8 start
	CREATE TABLE #tmp_al_host_master
	(	
		host_order_master_id 	INT,
		wo_needed_datetime		DATETIME,
		locked_datetime			DATETIME,
		priority				NVARCHAR(3)		
	)	


--v1.8 end

--v2.0 start
IF OBJECT_ID('tempdb..#tmp_wo_status') IS NOT NULL DROP TABLE #tmp_wo_status;
CREATE TABLE #tmp_wo_status (
    wh_id        NVARCHAR(10),
    order_number NVARCHAR(30),
    wo_status    NVARCHAR(50),
    PRIMARY KEY (wh_id, order_number)
);

--2.1
IF OBJECT_ID('tempdb..#tmp_recipe_wo_status') IS NOT NULL DROP TABLE #tmp_recipe_wo_status;
CREATE TABLE #tmp_recipe_wo_status (
    wh_id        NVARCHAR(10),
    order_number NVARCHAR(30),
    wo_status    NVARCHAR(50),
    PRIMARY KEY (wh_id, order_number)
);

IF OBJECT_ID('tempdb..#tmp_target_update_log') IS NOT NULL DROP TABLE #tmp_target_update_log;
CREATE TABLE #tmp_target_update_log
(
	merge_action    NVARCHAR(50),
    wh_id            NVARCHAR(10),
    order_number     NVARCHAR(30),
    old_target       FLOAT NULL,
    new_target       FLOAT NULL
);
--v2.0 end

	-- table variable that stores error messages
	DECLARE @t_ErrorMsg			TABLE (host_order_id  INTEGER, error_msg NVARCHAR(MAX));

	SET @v_MessageName = N'TMSIM Outbound Order Deleted Msg WA';

	-- Set Constants and Variables
	SET @c_vchObjName = N'usp_al_import_order';
	SET @v_vchCode = N'SUCCESS';
    SET @v_vchMsg  = N'NONE';
	SET @v_nRemainingQty = 0;
	SET @v_nTranPlanQty = 0;
	SET @c_nErrorLineOffSet = 9;

	-- Set transaction retry count
	SET @v_nRetryCount = 3;

	SET NOCOUNT ON;
	---- 	2025-02-11    v1.5      RB	    HJPDD-13300 Cancel the WO order
	IF EXISTS (SELECT '1' 
			FROM t_al_host_order_master WITH (NOLOCK)
			WHERE UPPER(processing_code) = 'DELETE'
			AND order_type = 'Work Orders'
			AND host_group_id = @in_vchHostGroupID
	)
	BEGIN
		EXEC [usp_cancel_work_order] @in_vchHostGroupID, @v_vchMsg OUTPUT
		IF ISNULL(@out_vchMsg, '') = ''
		BEGIN
			GOTO EXIT_LABEL
		END
		ELSE
		BEGIN
			GOTO ERROR_HANDLER
		END
	END
	
--2.1 start
	IF EXISTS (SELECT '1' 
			FROM t_al_host_order_master WITH (NOLOCK)
			WHERE UPPER(processing_code) = 'DELETE'
			AND order_type = 'Recipe Work Orders'
			AND host_group_id = @in_vchHostGroupID
	)
	BEGIN
		EXEC [usp_cancel_recipe_work_order] 
			@in_host_group_id 	= @in_vchHostGroupID, 
			@out_vchSysShortMsg	= @v_vchMsg OUTPUT
		
		IF ISNULL(@out_vchMsg, '') = ''
		BEGIN
			GOTO EXIT_LABEL
		END
		ELSE
		BEGIN
			GOTO ERROR_HANDLER
		END
	END
--2.1 end	
	--v2.0 start
	INSERT INTO #tmp_wo_status (wh_id, order_number, wo_status)
	SELECT DISTINCT
		hom.wh_id,
		hom.order_number,
		ISNULL(
			UPPER(dbo.usf_return_work_order_status(hom.wh_id, hom.order_number)),
			'NOT_FOUND'
		) AS wo_status
	FROM t_al_host_order_master hom WITH (NOLOCK)
	LEFT JOIN t_order o WITH (NOLOCK)
		ON o.wh_id = hom.wh_id
		AND o.order_number = hom.order_number
	WHERE hom.order_type = 'Work Orders'
	AND hom.host_group_id = @in_vchHostGroupID;

	--v2.1 start
	INSERT INTO #tmp_recipe_wo_status (wh_id, order_number, wo_status)
	SELECT DISTINCT
		hom.wh_id,
		hom.order_number,
		ISNULL(
			UPPER(dbo.usf_return_recipe_work_order_status(hom.wh_id, hom.order_number)),
			'NOT_FOUND'
		) AS wo_status
	FROM t_al_host_order_master hom WITH (NOLOCK)
	LEFT JOIN t_order o WITH (NOLOCK)
		ON o.wh_id = hom.wh_id
		AND o.order_number = hom.order_number
	WHERE hom.order_type = 'Recipe Work Orders'
	AND hom.host_group_id = @in_vchHostGroupID;
--2.1 End
	-- Grab the database object log level.
    EXECUTE @v_nReturn = usp_db_obj_log_level @v_nLogLevel OUTPUT
    IF @v_nReturn <> 0 -- A zero means success.
    BEGIN
        SET @v_nSysErrorNum = 0;
		SET @v_vchCode = ERROR_NUMBER();
        SET @v_vchMsg = N'An error occurred in stored procedure usp_db_obj_log_level with a return code of ' +
        	ISNULL(CONVERT(VARCHAR(30),@v_nReturn),N'(NULL)') + N'.';
        GOTO ERROR_MASTER;
    END;


	-- *************** DIA ********************
	-- This Cursor finds the stored attribute id
	-- Only process records that have gen_attribute fields populated.
	DECLARE CurTemp_Att_Value CURSOR FOR
		SELECT ord.host_order_detail_id, ord.wh_id,
            ISNULL(ord.item_number, itm.item_number) AS item_number,
			LTRIM(RTRIM(ord.gen_attribute_value1)), LTRIM(RTRIM(ord.gen_attribute_value2)),
			LTRIM(RTRIM(ord.gen_attribute_value3)),	LTRIM(RTRIM(ord.gen_attribute_value4)),
			LTRIM(RTRIM(ord.gen_attribute_value5)), LTRIM(RTRIM(ord.gen_attribute_value6)),
			LTRIM(RTRIM(ord.gen_attribute_value7)), LTRIM(RTRIM(ord.gen_attribute_value8)),
			LTRIM(RTRIM(ord.gen_attribute_value9)), LTRIM(RTRIM(ord.gen_attribute_value10)),
			LTRIM(RTRIM(ord.gen_attribute_value11))
		FROM t_al_host_order_detail ord WITH(NOLOCK)
			JOIN t_order orm WITH(NOLOCK)
				ON orm.wh_id = ord.wh_id
				AND (ord.order_number = orm.order_number
					OR (ord.display_order_number = orm.display_order_number AND ISNULL(ord.client_code, ord.wh_id) = orm.client_code))
			LEFT OUTER JOIN t_item_master itm WITH(NOLOCK)
				ON ord.display_item_number = itm.display_item_number
				AND ord.wh_id = itm.wh_id
				AND ISNULL(ord.client_code, ord.wh_id) = itm.client_code
				AND itm.attribute_collection_id IS NOT NULL
		WHERE ord.host_group_id = @in_vchHostGroupID
			AND ord.import_status = N'I'
			AND ISNULL(error_msg, '') = ''
			AND (ISNULL(ord.gen_attribute_value1,N'-1') <> N'-1' OR ISNULL(ord.gen_attribute_value2,N'-1') <> N'-1' OR ISNULL(ord.gen_attribute_value3,N'-1') <> N'-1'
			OR ISNULL(ord.gen_attribute_value4,N'-1') <> N'-1' OR ISNULL(ord.gen_attribute_value5,N'-1') <> N'-1' OR ISNULL(ord.gen_attribute_value6,N'-1') <> N'-1'
			OR ISNULL(ord.gen_attribute_value7,N'-1') <> N'-1' OR ISNULL(ord.gen_attribute_value8,N'-1') <> N'-1' OR ISNULL(ord.gen_attribute_value9,N'-1') <> N'-1'
			OR ISNULL(ord.gen_attribute_value10,N'-1') <> N'-1' OR ISNULL(ord.gen_attribute_value11,N'-1') <> N'-1')
		ORDER BY ord.host_order_detail_id ASC;

/*RDS - This will improve performance by about 1600% (by using a cursor)
	-- *************** TMSIM ********************
	DECLARE CurTMSIM CURSOR FOR
		SELECT hom.wh_id, hom.order_number
					FROM t_al_host_order_master hom WITH(NOLOCK)
						INNER JOIN
						t_whse_control whc
							ON whc.wh_id = hom.wh_id
							AND whc.control_type = 'TMSIM OB IMPORTS'
							AND whc.next_value = 1
					WHERE UPPER(hom.processing_code) = 'DELETE'
						--AND (hom.wh_id = @v_vchWh_id_Loop
						--	AND hom.order_number > @v_vchOrder_number_Loop)
						--OR hom.wh_id > @v_vchWh_id_Loop
						AND hom.host_group_id = @in_vchHostGroupID
						AND hom.import_status = 'I'
						AND NOT EXISTS (SELECT '1' FROM t_order ord
										WHERE ord.wh_id = hom.wh_id and ord.order_number = hom.order_number)
					ORDER BY hom.wh_id, hom.order_number;
*/

	--Create temp table that will hold the order numbers where picking has begun already.
	CREATE TABLE #tmp_working_storage
	(
        wh_id                 NVARCHAR(30) COLLATE DATABASE_DEFAULT NOT NULL,
        order_number          NVARCHAR(30) COLLATE DATABASE_DEFAULT NULL
	);
	--sindhu changes

	CREATE TABLE #tmp_missing_order
	(
        wh_id                 NVARCHAR(30) COLLATE DATABASE_DEFAULT NOT NULL,
        client_code           NVARCHAR(30) COLLATE DATABASE_DEFAULT NOT NULL,
        order_number          NVARCHAR(30) COLLATE DATABASE_DEFAULT NULL,
        display_order_number  NVARCHAR(30) COLLATE DATABASE_DEFAULT NULL
	);

	--v2.5 start
	-- Capture Canceled orders before any merges overwrite the status
	IF OBJECT_ID('tempdb..#tmp_canceled_orders') IS NOT NULL
	BEGIN
	    DROP TABLE #tmp_canceled_orders 
	END

	CREATE TABLE #tmp_canceled_orders
	(
        wh_id                 NVARCHAR(30) COLLATE DATABASE_DEFAULT NOT NULL,
        order_number          NVARCHAR(30) COLLATE DATABASE_DEFAULT NULL
	);

	INSERT INTO #tmp_canceled_orders (wh_id, order_number)
	SELECT DISTINCT o.wh_id, o.order_number
	FROM t_order o WITH (NOLOCK)
	JOIN t_al_host_order_master hom WITH (NOLOCK)
	  ON o.wh_id = hom.wh_id AND o.order_number = hom.order_number
	WHERE hom.host_group_id = @in_vchHostGroupID
	  AND o.status = 'X';
	--v2.5 end

	--Need to ensure that if a master record is inserted that a detail is also inserted
	--and if one fails that no partial records are remaining.

-----------------------------------------------------------------------------------------------------------------------
	--Import Data Validation - Length validation and NULL validation of values are covered by GHI table's definitions
-----------------------------------------------------------------------------------------------------------------------
--Order Master
	SET @c_vchInvWhId = N' Invalid Warehouse ID on Outbound Order |';
    SET @c_vchInvOrderNumber = N' Order Number and Display Order Number are missing |';
    SET @c_vchInvORMProcCode = N' Invalid Processing Code on Outbound Order |';
    SET @c_vchOrderCanNotBeDeleted = N' Order-Warehouse combination does not exist for Deletion |';
    SET @c_vchDupOrderWhId = N' Duplicate Order-Warehouse combination on Host Group ID |';
    SET @c_vchDupOrderComment = N' Duplicate Comment on Outbound Order |';
    SET @c_vchDupOrderDetailComment = N' Duplicate Detail Comment on Outbound Order |';
    SET @c_vchOrderBeingPicked = N' Picking has started - cannot make changes to this order |' ;
    SET @c_vchWorkOrderBeingPicked = N' Picking has started - cannot make changes to order Target Portions, can make changes day/shift |' ; --v1.4
	SET @c_vchWorkOrderTargetIncreaseRestricted = N' Target increase is not allowed for Staged or Debox WIP work orders. |' ; --v2.0
	SET @c_vchInvItemOnOrder = N' Invalid Item-Warehouse combination on Order |';
    SET @c_vchDupOrderDetailLine = N' Duplicate Order Line on Order |';
	SET @c_vchParentRecMissing = N' Parent Record Missing |';
	SET @c_vchWrongOrderType = N' Invalid Order Type |';
	SET @c_vchLineNumberMissing = N' Line Number Missing |';
	SET @c_vchQuantity = N' Quantity must be greater than zero |' ;
	SET @c_vchMissingComment = N' Missing comment text |';
	SET @c_vchInvalidLineNumber = N' Invalid Line Number |';
	SET @c_vchInvalidClientCode = N' Invalid Client Code |';
	SET @c_vchInvalidCollectionID = N' Invalid Attribute Collection ID |';
	SET @c_vchOrderAllocating = N' Order is being allocated - cannot make changes to this order |';
	SET @c_vchRecipeWoStatus = N' Recipe Order is in Complete or Cancelled status |'; --2.1

-------------------------------------------------
	--Clear error_msg and import_status
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

CLEAR_COMMENT:
    BEGIN TRY
		UPDATE
			t_al_host_order_comment
		SET
			error_msg = NULL,
		    import_status = NULL
		WHERE
			import_status = N'E'
			AND host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO CLEAR_COMMENT;
			END;
		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while resetting t_al_host_order_comment import columns.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

    -- Set transaction retry count
	SET @v_nRetryCount = 3;

CLEAR_DCOMMENT:
	BEGIN TRY
		UPDATE
			t_al_host_order_detail_comment
		SET
			error_msg = NULL,
		    import_status = NULL
		WHERE
			import_status = N'E'
			AND host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO CLEAR_DCOMMENT;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while resetting t_al_host_order_detail_comment import columns.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

    -- Set transaction retry count
	SET @v_nRetryCount = 3;

CLEAR_DETAIL:
	BEGIN TRY
		UPDATE
			t_al_host_order_detail
		SET
			error_msg = NULL,
		    import_status = NULL
		WHERE
			import_status = N'E'
			AND host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
        IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO CLEAR_DETAIL;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while resetting t_al_host_order_detail import columns.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

    -- Set transaction retry count
	SET @v_nRetryCount = 3;

CLEAR_MASTER:
	BEGIN TRY
		UPDATE
			t_al_host_order_master
		SET
			error_msg = NULL,
		    import_status = NULL
		WHERE
			import_status = N'E'
			AND host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
        IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO CLEAR_MASTER;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while resetting t_al_host_order_master import columns.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

-------------------------------------------------
  --Fix al host order master order number
    --this allows simple join to t_item_master downstream instead of OR
-------------------------------------------------
  -- Set transaction retry count
  SET @v_nRetryCount = 3;

-- update t_al_host_order_master.order number where t_al_host_order_master.order_number is NULL or does not exists in t_order (3PL).
-- This is used later during merge to easily join across order_number and improve performance
FIXORNUM_MASTER:
BEGIN TRY
  UPDATE horm
     SET order_number = orm.order_number
    FROM t_al_host_order_master horm
   INNER JOIN  t_order orm with (NOLOCK)
      ON orm.wh_id = horm.wh_id
     AND orm.order_number <> ISNULL(horm.order_number, '')
     AND orm.display_order_number = horm.display_order_number
     AND orm.client_code = ISNULL(horm.client_code, horm.wh_id)
   WHERE horm.host_group_id = @in_vchHostGroupID;

END TRY
    --Check for errors
BEGIN CATCH
    SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
    IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
      BEGIN
        SET @v_nRetryCount = @v_nRetryCount - 1;
        GOTO FIXORNUM_MASTER;
      END;

    SET @v_vchCode = ERROR_NUMBER();
    SET @v_vchMsg = N'A SQL error occured while fix t_al_host_order_master order number.';
    SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
    GOTO ERROR_DETAIL;
END CATCH

-------------------------------------------------
	--Data Scrubbing t_al_host_order_master
-------------------------------------------------
-- Set transaction retry count
	SET @v_nRetryCount = 3;

SCRUB_MASTER:
	BEGIN TRY
		UPDATE
			al_orm
		SET
			al_orm.error_msg = (CASE
									WHEN NOT EXISTS (SELECT 1 FROM t_whse whse WHERE whse.wh_id = al_orm.wh_id)
									THEN @c_vchInvWhId
									ELSE ''
								END)
								+
								(CASE
									WHEN (ISNULL(al_orm.order_number, '-1') = '-1' AND ISNULL(al_orm.display_order_number, '-1') = '-1')
									THEN @c_vchInvOrderNumber
									ELSE ''
								END)
								+
								(CASE
									WHEN (al_orm.processing_code <> N'New' AND al_orm.processing_code <> N'Update' AND al_orm.processing_code <> N'Delete')
									THEN @c_vchInvORMProcCode
									ELSE ''
								END)
								+
								(CASE
									WHEN NOT EXISTS (SELECT 1
                                                     FROM t_order orm WITH (NOLOCK)
                                                     WHERE orm.wh_id = al_orm.wh_id
                                                       AND orm.order_number = al_orm.order_number)
												AND al_orm.processing_code = N'Delete'
									THEN @c_vchOrderCanNotBeDeleted
									ELSE ''
								END)
								+
								(CASE
									WHEN EXISTS (SELECT 1
													FROM t_al_host_order_master al_orm1 WITH(NOLOCK)
													WHERE al_orm1.host_group_id = @in_vchHostGroupID
													AND al_orm1.host_order_master_id <> al_orm.host_order_master_id
													AND ISNULL(al_orm1.order_number,'-1') = ISNULL(al_orm.order_number,'-1')
													AND (ISNULL(al_orm1.display_order_number,'-1') = ISNULL(al_orm.display_order_number,'-1')
														AND al_orm1.client_code = ISNULL(al_orm.client_code,al_orm.wh_id))
													AND al_orm1.wh_id = al_orm.wh_id
													)
									THEN @c_vchDupOrderWhId
									ELSE ''
								END)
								+
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK) --2024-08-29    v1.1      RB  	HJPDD-8708 Added to not run this validation on work orders
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_orm.wh_id
                                                    AND orm.order_number = al_orm.order_number
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status <> 'U')
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  <> 'Work Orders'
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+
								--2024-08-29    v1.1      RB  	HJPDD-8708 Added for work order validation
								--v2.0 Exclude STAGED and DEBOX WIP statuses from picked_quantity validation
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK)
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_orm.wh_id
                                                    AND orm.order_number = al_orm.order_number
													AND NOT EXISTS (SELECT 1 FROM #tmp_canceled_orders tco WHERE tco.wh_id = al_orm.wh_id AND tco.order_number = al_orm.order_number) --v2.5
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status  IN ( 'A','C')
													   --OR wkq.work_status <> 'H'
													   )
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  = 'Work Orders'
													AND EXISTS (
													    SELECT 1
													    FROM #tmp_wo_status ws
													    WHERE ws.wh_id = orm.wh_id
													      AND ws.order_number = orm.order_number
													      AND ws.wo_status NOT IN ('STAGED','DEBOX WIP')
														) --v2.0 Exclude STAGED and DEBOX WIP
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+								
								--v2.0 Allow Only target reduction for Staged and Debox WIP work orders
								-- Only check target_amount_hf as other fields are derived from it
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_order orm WITH(NOLOCK)
                                                   JOIN t_lookup lk WITH (NOLOCK)
													ON lk.lookup_id = orm.type_id
                                                   JOIN t_al_host_order_master al_orm_val WITH(NOLOCK)
													ON al_orm_val.wh_id = orm.wh_id
													AND al_orm_val.order_number = orm.order_number
													AND al_orm_val.host_group_id = al_orm.host_group_id
                                                  WHERE orm.wh_id = al_orm.wh_id
                                                    AND orm.order_number = al_orm.order_number
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  = 'Work Orders'
													AND EXISTS (
													    SELECT 1
													    FROM #tmp_wo_status ws
													    WHERE ws.wh_id = orm.wh_id
													      AND ws.order_number = orm.order_number
													      AND ws.wo_status IN ('STAGED','DEBOX WIP')
														) --v2.0 Check STAGED and DEBOX WIP
													AND ISNULL(al_orm_val.target_amount_hf, 0) > ISNULL(orm.target_amount_hf, 0)
													)
									THEN @c_vchWorkOrderTargetIncreaseRestricted
									ELSE ''
								END)
--2.1 start
								+
								(CASE
									WHEN EXISTS (SELECT 1
													 FROM #tmp_recipe_wo_status ws
													    WHERE ws.wh_id = al_orm.wh_id
													      AND ws.order_number = al_orm.order_number
														  AND ws.wo_status IN ('Complete','Canceled')
									)
									THEN @c_vchRecipeWoStatus
									ELSE ''
								END)
--2.1 end
								+
								(CASE
									WHEN NOT EXISTS (SELECT 1
													FROM v_type vlkp WITH(NOLOCK)
														WHERE UPPER(al_orm.order_type) = UPPER(vlkp.type)
													AND UPPER(vlkp.source) = UPPER(N't_order')
									)
									THEN @c_vchWrongOrderType
									ELSE ''
								END)
								+
								(CASE
									WHEN (al_orm.client_code IS NOT NULL AND NOT EXISTS (SELECT 1
													FROM t_client cl WITH(NOLOCK)
														WHERE cl.wh_id = al_orm.wh_id
															AND cl.client_code = al_orm.client_code
													)
											)
									THEN @c_vchInvalidClientCode
									ELSE ''
								END)
								+
								(CASE
									WHEN EXISTS (SELECT
													 1
                                                 FROM
												     t_af_result_data ard WITH (NOLOCK)
												 WHERE
												     ard.wh_id = al_orm.wh_id
													 AND ard.order_number = al_orm.order_number
									                 AND ard.thread_status = N'N'
											)
									THEN @c_vchOrderAllocating
									ELSE ''
								END),
								import_status = 'I'
		FROM
			t_al_host_order_master al_orm WITH(NOLOCK)
		WHERE
			al_orm.host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SCRUB_MASTER;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while validating t_al_host_order_master data.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

-------------------------------------------------
	--Set import status for failed rows
-------------------------------------------------
-- Set transaction retry count
	SET @v_nRetryCount = 3;

SET_ERROR_MASTER:
	BEGIN TRY
		UPDATE
			t_al_host_order_master
		SET
			import_status = 'E'
		WHERE
			host_group_id = @in_vchHostGroupID
			AND import_status = 'I'
			AND ISNULL(error_msg,'') <> '';

		IF @@ROWCOUNT > 0
		BEGIN
			/*BEGIN>>> HJPDD-14636-CH*/
			IF EXISTS (SELECT '1'
					FROM t_al_host_order_master alorm WITH (NOLOCK)
					INNER JOIN t_order orm WITH (NOLOCK)
					ON orm.wh_id = alorm.wh_id
					AND orm.order_number = alorm.order_number
					WHERE alorm.host_group_id = @in_vchHostGroupID
					AND alorm.order_type = 'Work Orders')
				BEGIN
					IF EXISTS (SELECT '1'
					FROM t_al_host_order_master alorm WITH (NOLOCK)
					INNER JOIN t_order orm WITH (NOLOCK)
					ON orm.wh_id = alorm.wh_id
					AND orm.order_number = alorm.order_number
					WHERE alorm.host_group_id = @in_vchHostGroupID
					AND UPPER(dbo.usf_return_work_order_status(orm.wh_id, orm.order_number))
					IN (
						'PICKING','PARTIALLY STAGED','STAGED','DEBOX TRANSFER',
						'DEBOX VALIDATION','DEBOX WIP'))
					BEGIN
						UPDATE orm
						SET orm.order_date =
							CASE
								WHEN orm.order_date <> alorm.order_date
								THEN alorm.order_date
								ELSE orm.order_date
							END,
							orm.scheduled_shift_hf =
							CASE
								WHEN orm.scheduled_shift_hf <> alorm.scheduled_shift_hf
								THEN alorm.scheduled_shift_hf
								ELSE orm.scheduled_shift_hf
							END,
							orm.promised_date =
							CASE
								WHEN orm.promised_date <> alorm.promised_date THEN alorm.promised_date
								ELSE orm.promised_date
							END,
							orm.staging_shift_hf =
							CASE
								WHEN orm.staging_shift_hf <> alorm.staging_shift_hf THEN alorm.staging_shift_hf
								ELSE orm.staging_shift_hf
							END
						FROM t_order orm
						INNER JOIN t_al_host_order_master alorm
						ON orm.wh_id = alorm.wh_id
						AND orm.order_number = alorm.order_number
						WHERE alorm.host_group_id = @in_vchHostGroupID
					END
				END
			/*<<<END HJPDD-14636*/
			GOTO ERROR_MASTER --Added 11/22/24
		END
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SET_ERROR_MASTER;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_master import_status column.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH



-------------------------------------------------
	--Log error for failed rows
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

MASTER_LOGSEND:
	BEGIN TRY

		-- insert any errors that occured on current group into a variable table to be used in sending to t_log_send
		INSERT INTO @t_ErrorMsg (host_order_id, error_msg)
		SELECT host_order_master_id, error_msg
		FROM t_al_host_order_master WITH (NOLOCK)
		WHERE host_group_id = @in_vchHostGroupID
		AND import_status = N'E';

		SET @v_nErrCount = @@ROWCOUNT;
		SET @v_nCount = 1;

		WHILE @v_nCount <= @v_nErrCount
			BEGIN

				SELECT TOP 1 @v_nHostOrderID = host_order_id, @v_vchErrMsg = error_msg
				FROM @t_ErrorMsg;

				SET @v_vchErrMsg =  N'Process: Import Outbound Order. Errors occured importing for t_al_host_order_master: ' + @v_vchErrMsg + '. ';
				EXEC usp_log_message NULL, NULL, NULL, 2,  @v_vchErrMsg, 1;

				DELETE FROM @t_ErrorMsg
				WHERE host_order_id = @v_nHostOrderID;

				SET @v_nCount = @v_nCount + 1;
			END
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO MASTER_LOGSEND;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_master records to t_logsend.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

	-- Set transaction retry count
	SET @v_nRetryCount = 3;

MASTER_EXCEPTION:
	BEGIN TRY
		INSERT INTO
			t_exception_log (tran_type, exception_date, wh_id, description, error_message)
		SELECT
			N'IMPOR', GETDATE(), wh_id, N'Scrubbing rules caught erros for t_al_host_order_master', N'Process: Import Outbound Order. ' + error_msg + '. '
		FROM
			t_al_host_order_master WITH (NOLOCK)
		WHERE
			host_group_id = @in_vchHostGroupID
			AND import_status = N'E'
			AND ISNULL(error_msg,'') <> '';
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO MASTER_EXCEPTION;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_master records to t_exception_log.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

--v1.8 start
	BEGIN TRY
		--Find the wh_id we are dealing with
		SELECT TOP 1 
			@wh_id = wh_id
		FROM t_al_host_order_master WITH (NOLOCK)
		WHERE host_group_id = @in_vchHostGroupID
			AND import_status <> N'E'

		--If urgent WO flag is on then we need to determine if its urgent and set priority to 90	
		SELECT @flag_wo_urgent = ISNULL(next_value ,0)
		FROM t_whse_control WITH (NOLOCK)
		WHERE control_type = 'URGENT_WO_FLAG'
			AND wh_id = @wh_id

		IF @flag_wo_urgent = 1
		BEGIN 
			SELECT 
				@cook_shift_time_1 = ISNULL(c1 ,'4:00'),
				@cook_shift_time_2 = ISNULL(c2 ,'17:00')
			FROM t_whse_control WITH (NOLOCK)
			WHERE control_type = 'COOK_SHIFT_TIME'
				AND wh_id = @wh_id


			INSERT INTO #tmp_al_host_master(host_order_master_id, wo_needed_datetime, locked_datetime, priority)
			SELECT 
				host_order_master_id,
				CASE WHEN shift_needed_hf = 1 THEN order_date + CAST (@cook_shift_time_1 AS NVARCHAR(10))
					 WHEN shift_needed_hf = 2 THEN order_date + CAST (@cook_shift_time_2 AS NVARCHAR(10))
						ELSE order_date
				END AS wo_needed_datetime,
				dbo.usf_get_offset_time(wh_id,earliest_ship_date)  AS locked_datetime,
				0 AS priority
			FROM t_al_host_order_master WITH (NOLOCK)
			WHERE host_group_id = @in_vchHostGroupID
				AND import_status = N'I'
				AND UPPER(processing_code) <> N'DELETE'

			UPDATE al_ord
				SET priority = CASE WHEN locked_datetime> wo_needed_datetime and locked_datetime <= DATEADD(hh,10.5,wo_needed_datetime) THEN 90 ELSE 10 END
			FROM #tmp_al_host_master al_ord
		END 
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
		BEGIN
			SET @v_nRetryCount = @v_nRetryCount - 1;
			GOTO MASTER_EXCEPTION;
		END
		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'Loading #tmp_al_host_master for Urgent WO processing';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH		
--v1.8 End		

-------------------------------------------------
	--Merge master records into order master table.
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

MERGE_MASTER:
	BEGIN TRY
		MERGE
			t_order AS target_orm
		USING
		(
		SELECT
			al_orm.wh_id,
			ISNULL(al_orm.client_code, al_orm.wh_id) AS client_code,
			--Order number
			CASE
				WHEN al_orm.order_number IS NOT NULL THEN al_orm.order_number
				-- order exists lookup value
				WHEN (SELECT N'1' FROM t_order o WITH(NOLOCK)
						WHERE  o.wh_id = al_orm.wh_id
						AND  (o.display_order_number = al_orm.display_order_number and o.client_code = ISNULL(al_orm.client_code,al_orm.wh_id))) = N'1'
				THEN (SELECT o.order_number FROM t_order o WITH(NOLOCK)
						WHERE o.wh_id = al_orm.wh_id
							AND (o.display_order_number = al_orm.display_order_number and o.client_code = ISNULL(al_orm.client_code,al_orm.wh_id)))
				-- order does not exists use aggregate
				ELSE dbo.usf_3PLAggregateFunction(ISNULL(al_orm.client_code, al_orm.wh_id), al_orm.display_order_number,
						(SELECT c1 FROM t_whse_control WITH(NOLOCK) WHERE control_type = N'AGGREGATE CONTROL' AND wh_id = al_orm.wh_id),
						(SELECT c2 FROM t_whse_control WITH(NOLOCK) WHERE control_type = N'AGGREGATE CONTROL' AND wh_id = al_orm.wh_id))
			END AS order_number,
			--Display Order number
			CASE WHEN al_orm.display_order_number IS NULL AND al_orm.order_number IS NOT NULL THEN al_orm.order_number
				WHEN al_orm.display_order_number IS NOT NULL THEN al_orm.display_order_number
				END AS display_order_number,
			--v2.3 start
			--al_orm.store_order_number,
			CASE
			    WHEN vlkp.type_id = 33 AND EXISTS (SELECT 1 FROM t_item_master itm WITH(NOLOCK) WHERE itm.wh_id = al_orm.wh_id AND itm.item_number = al_orm.store_order_number + '-G')
			    THEN al_orm.store_order_number + '-G'
			    ELSE al_orm.store_order_number
			END AS store_order_number,
			--v2.3 end
			vlkp.type_id AS type_id,
			cst.customer_id as customer_id,
			al_orm.customer_po_number,
			cst.customer_name,
			cst.customer_phone,
			cst.customer_email,
			al_orm.department,
            CASE
                WHEN al_orm.load_id IS NOT NULL THEN al_orm.load_id
                WHEN al_orm.load_id IS NULL AND al_orm.order_number IS NOT NULL THEN al_orm.order_number
                WHEN al_orm.load_id IS NULL AND al_orm.order_number IS NULL THEN
                    dbo.usf_3PLAggregateFunction(ISNULL(al_orm.client_code, al_orm.wh_id), al_orm.display_order_number,
                        (SELECT c1 FROM t_whse_control WITH(NOLOCK) WHERE control_type = N'AGGREGATE CONTROL' AND wh_id = al_orm.wh_id),
                        (SELECT c2 FROM t_whse_control WITH(NOLOCK) WHERE control_type = N'AGGREGATE CONTROL' AND wh_id = al_orm.wh_id))

            END AS load_id,
			al_orm.load_seq,
			al_orm.bol_number,
			al_orm.pro_number,
			al_orm.master_bol_number,
			al_orm.carrier,
			al_orm.carrier_scac,
			al_orm.carrier_mode,
			al_orm.freight_terms,
			al_orm.rush,
			ISNULL(al_orm.order_date, GETDATE()) AS order_date,
			ISNULL(al_orm.arrive_date, N'01/01/1900 00:00:00') AS arrive_date,
			al_orm.date_expected,
			ISNULL(al_orm.promised_date, N'01/01/1900 00:00:00') AS promised_date,
			ISNULL(al_orm.weight, 0) AS weight,
			ISNULL(al_orm.cubic_volume, 0) AS cubic_volume,
			al_orm.containers,
			ISNULL(al_orm.backorder, N'N') AS backorder,
			al_orm.pre_paid,
			al_orm.cod_amount,
			al_orm.insurance_amount,
			ISNULL(al_orm.pip_amount, 0) AS pip_amount,
			ISNULL(al_orm.freight_cost, 0) AS freight_cost,
			al_orm.bill_to_code,
			al_orm.bill_to_name,
			al_orm.bill_to_addr1,
			al_orm.bill_to_addr2,
			al_orm.bill_to_addr3,
			al_orm.bill_to_city,
			al_orm.bill_to_state,
			al_orm.bill_to_zip,
			al_orm.bill_to_country_code,
			al_orm.bill_to_country_name,
			al_orm.bill_to_phone,
			al_orm.ship_to_code,
			al_orm.ship_to_name,
			al_orm.ship_to_addr1,
			al_orm.ship_to_addr2,
			al_orm.ship_to_addr3,
			al_orm.ship_to_city,
			al_orm.ship_to_state,
			al_orm.ship_to_zip,
			al_orm.ship_to_country_code,
			al_orm.ship_to_country_name,
			al_orm.ship_to_phone,
			CASE WHEN 	al_orm.ship_to_residential_flag IS NULL
				THEN	N'N'
				ELSE 	al_orm.ship_to_residential_flag
			    END AS ship_to_residential_flag,
			al_orm.ship_to_attention,
			al_orm.ship_to_ein,
			al_orm.delivery_name,
			al_orm.delivery_addr1,
			al_orm.delivery_addr2,
			al_orm.delivery_addr3,
			al_orm.delivery_city,
			al_orm.delivery_state,
			al_orm.delivery_zip,
			al_orm.delivery_country_code,
			al_orm.delivery_country_name,
			al_orm.delivery_phone,
			al_orm.bill_frght_to_code,
			al_orm.bill_frght_to_name,
			al_orm.bill_frght_to_addr1,
			al_orm.bill_frght_to_addr2,
			al_orm.bill_frght_to_addr3,
			al_orm.bill_frght_to_city,
			al_orm.bill_frght_to_state,
			al_orm.bill_frght_to_zip,
			al_orm.bill_frght_to_country_code,
			al_orm.bill_frght_to_country_name,
			al_orm.bill_frght_to_phone,
			al_orm.carton_label,
			al_orm.ver_flag,
			N'N' AS status,
			CASE WHEN 	al_orm.partial_order_flag IS NULL
			    THEN	N'N'
			    ELSE 	al_orm.partial_order_flag
			    END AS partial_order_flag,
			al_orm.earliest_ship_date,
			al_orm.latest_ship_date,
			al_orm.earliest_delivery_date,
			al_orm.latest_delivery_date,
			CAST(ISNULL(al_orm.earliest_appt_time,N'00:00')  as datetime ) AS earliest_appt_time,
			CAST(ISNULL(al_orm.latest_appt_time,N'23:59')  as datetime ) AS latest_appt_time,
			al_orm.service_level,
			dbo.usf_carrier_id(al_orm.carrier) AS carrier_id,
			dbo.usf_manifest_carrier_id(dbo.usf_carrier_id(al_orm.carrier),al_orm.service_level) AS manifest_carrier_id,
			dbo.usf_ship_via_id(al_orm.ship_via) AS ship_via_id,
			/*>>>BEGIN HJPDD-8648 CH v1.0*/
			al_orm.menu_week_hf,
			al_orm.recipe_name_hf,
			al_orm.sub_recipe_name_hf,
			al_orm.target_amount_hf,
			al_orm.scheduled_shift_hf,
			al_orm.scheduled_start_hf,
			al_orm.staging_shift_hf,
			al_orm.shift_needed_hf,
			al_orm.cook_start_shift_hf,
			al_orm.cook_shift_hf,
			al_orm.cook_methods_hf,
			al_orm.run_percentage_hf,
			al_orm.work_order_id_hf,
			/*<<<END HJPDD-8648 CH v1.0*/
			/*>>>BEGIN HJPDD-8924 CH v1.2*/
			al_orm.run_number_hf,
			/*<<<END HJPDD-8924 CH v1.2*/
			--v2.3 start
			al_orm.lbs_qty_hf,
			al_orm.grams_qty_hf,
			al_orm.oz_qty_hf,
			al_orm.ea_qty_hf,
			--v2.3 end
			ISNULL(tmp_al.priority,'10') AS priority --v1.8 start
		FROM
			t_al_host_order_master al_orm WITH(NOLOCK)
		LEFT OUTER JOIN v_type vlkp WITH(NOLOCK)
			ON UPPER(al_orm.order_type) = UPPER(vlkp.type)
			AND UPPER(vlkp.source) = UPPER(N't_order')
			AND vlkp.locale_id = N'1033' -- US English Locale only supported.
		LEFT OUTER JOIN t_customer cst
			ON al_orm.customer_code = cst.customer_code
		LEFT JOIN #tmp_al_host_master tmp_al --v1.8 start
			ON al_orm.host_order_master_id = tmp_al.host_order_master_id
		WHERE al_orm.host_group_id = @in_vchHostGroupID
			AND al_orm.import_status = N'I'
			AND UPPER(al_orm.processing_code) <> N'DELETE'
		) al_orm
		ON
			(target_orm.wh_id = al_orm.wh_id
			AND target_orm.order_number = al_orm.order_number)
		WHEN NOT MATCHED
			THEN
				INSERT (wh_id,
						client_code,
						order_number,
						display_order_number,
						store_order_number,
						type_id,
						customer_id,
						cust_po_number,
						customer_name,
						customer_phone,
						customer_email,
						department,
						load_id,
						load_seq,
						bol_number,
						pro_number,
						master_bol_number,
						carrier,
						carrier_scac,
						carrier_mode,
						freight_terms,
						rush,
						order_date,
						arrive_date,
						date_expected,
						promised_date,
						weight,
						cubic_volume,
						containers,
						backorder,
						pre_paid,
						cod_amount,
						insurance_amount,
						pip_amount,
						freight_cost,
						bill_to_code,
						bill_to_name,
						bill_to_addr1,
						bill_to_addr2,
						bill_to_addr3,
						bill_to_city,
						bill_to_state,
						bill_to_zip,
						bill_to_country_code,
						bill_to_country_name,
						bill_to_phone,
						ship_to_code,
						ship_to_name,
						ship_to_addr1,
						ship_to_addr2,
						ship_to_addr3,
						ship_to_city,
						ship_to_state,
						ship_to_zip,
						ship_to_country_code,
						ship_to_country_name,
						ship_to_phone,
						ship_to_residential_flag,
						ship_to_attention,
						ship_to_ein,
						delivery_name,
						delivery_addr1,
						delivery_addr2,
						delivery_addr3,
						delivery_city,
						delivery_state,
						delivery_zip,
						delivery_country_code,
						delivery_country_name,
						delivery_phone,
						bill_frght_to_code,
						bill_frght_to_name,
						bill_frght_to_addr1,
						bill_frght_to_addr2,
						bill_frght_to_addr3,
						bill_frght_to_city,
						bill_frght_to_state,
						bill_frght_to_zip,
						bill_frght_to_country_code,
						bill_frght_to_country_name,
						bill_frght_to_phone,
						carton_label,
						ver_flag,
						status,
						partial_order_flag,
						earliest_ship_date,
						latest_ship_date,
						earliest_delivery_date,
						latest_delivery_date,
						earliest_appt_time,
						latest_appt_time,
						service_level,
						carrier_id,
						manifest_carrier_id,
						ship_via_id,
						/*>>>BEGIN HJPDD-8648 CH v1.0*/
						menu_week_hf,
						recipe_name_hf,
						sub_recipe_name_hf,
						target_amount_hf,
						scheduled_shift_hf,
						scheduled_start,
						staging_shift_hf,
						shift_needed_hf,
						cook_start_shift_hf,
						cook_shift_hf,
						cook_methods_hf,
						run_percentage_hf,
						work_order_id_hf,
						/*<<<END HJPDD-8648 CH v1.0*/
						/*>>>BEGIN HJPDD-8924 CH v1.2*/
						run_number_hf,
						/*<<<END HJPDD-8924 CH v1.2*/
						--v2.3 start
						lbs_qty_hf,
						grams_qty_hf,
						oz_qty_hf,
						ea_qty_hf,
						--v2.3 end
						priority--v1.8 
						)
				VALUES
						( al_orm.wh_id,
						al_orm.client_code,
						al_orm.order_number,
						al_orm.display_order_number,
						al_orm.store_order_number,
						al_orm.type_id,
						al_orm.customer_id,
						al_orm.customer_po_number,
						al_orm.customer_name,
						al_orm.customer_phone,
						al_orm.customer_email,
						al_orm.department,
						al_orm.load_id,
						al_orm.load_seq,
						al_orm.bol_number,
						al_orm.pro_number,
						al_orm.master_bol_number,
						al_orm.carrier,
						al_orm.carrier_scac,
						al_orm.carrier_mode,
						al_orm.freight_terms,
						al_orm.rush,
						al_orm.order_date,
						al_orm.arrive_date,
						al_orm.date_expected,
						al_orm.promised_date,
						al_orm.weight,
						al_orm.cubic_volume,
						al_orm.containers,
						al_orm.backorder,
						al_orm.pre_paid,
						al_orm.cod_amount,
						al_orm.insurance_amount,
						al_orm.pip_amount,
						al_orm.freight_cost,
						al_orm.bill_to_code,
						al_orm.bill_to_name,
						al_orm.bill_to_addr1,
						al_orm.bill_to_addr2,
						al_orm.bill_to_addr3,
						al_orm.bill_to_city,
						al_orm.bill_to_state,
						al_orm.bill_to_zip,
						al_orm.bill_to_country_code,
						al_orm.bill_to_country_name,
						al_orm.bill_to_phone,
						al_orm.ship_to_code,
						al_orm.ship_to_name,
						al_orm.ship_to_addr1,
						al_orm.ship_to_addr2,
						al_orm.ship_to_addr3,
						al_orm.ship_to_city,
						al_orm.ship_to_state,
						al_orm.ship_to_zip,
						al_orm.ship_to_country_code,
						al_orm.ship_to_country_name,
						al_orm.ship_to_phone,
						al_orm.ship_to_residential_flag,
						al_orm.ship_to_attention,
						al_orm.ship_to_ein,
						al_orm.delivery_name,
						al_orm.delivery_addr1,
						al_orm.delivery_addr2,
						al_orm.delivery_addr3,
						al_orm.delivery_city,
						al_orm.delivery_state,
						al_orm.delivery_zip,
						al_orm.delivery_country_code,
						al_orm.delivery_country_name,
						al_orm.delivery_phone,
						al_orm.bill_frght_to_code,
						al_orm.bill_frght_to_name,
						al_orm.bill_frght_to_addr1,
						al_orm.bill_frght_to_addr2,
						al_orm.bill_frght_to_addr3,
						al_orm.bill_frght_to_city,
						al_orm.bill_frght_to_state,
						al_orm.bill_frght_to_zip,
						al_orm.bill_frght_to_country_code,
						al_orm.bill_frght_to_country_name,
						al_orm.bill_frght_to_phone,
						al_orm.carton_label,
						al_orm.ver_flag,
						al_orm.status,
						al_orm.partial_order_flag,
						al_orm.earliest_ship_date,
						al_orm.latest_ship_date,
						al_orm.earliest_delivery_date,
						al_orm.latest_delivery_date,
						al_orm.earliest_appt_time,
						al_orm.latest_appt_time,
						al_orm.service_level,
						al_orm.carrier_id,
						al_orm.manifest_carrier_id,
						al_orm.ship_via_id,
						/*>>>BEGIN HJPDD-8648 CH v1.0*/
						al_orm.menu_week_hf,
						al_orm.recipe_name_hf,
						al_orm.sub_recipe_name_hf,
						al_orm.target_amount_hf,
						al_orm.scheduled_shift_hf,
						al_orm.scheduled_start_hf,
						al_orm.staging_shift_hf,
						al_orm.shift_needed_hf,
						al_orm.cook_start_shift_hf,
						al_orm.cook_shift_hf,
						al_orm.cook_methods_hf,
						al_orm.run_percentage_hf,
						al_orm.work_order_id_hf,
						/*<<<END HJPDD-8648 CH v1.0*/
						/*>>>BEGIN HJPDD-8924 CH v1.2*/
						al_orm.run_number_hf,
						/*<<<END HJPDD-8924 CH v1.2*/
						--v2.3 start
						al_orm.lbs_qty_hf,
						al_orm.grams_qty_hf,
						al_orm.oz_qty_hf,
						al_orm.ea_qty_hf,
						--v2.3 end
						al_orm.priority--v1.8 
						)
		WHEN MATCHED
			THEN
				UPDATE
					SET
						bill_frght_to_code = al_orm.bill_frght_to_code,
						bill_frght_to_name = al_orm.bill_frght_to_name,
						bill_frght_to_addr1 = al_orm.bill_frght_to_addr1,
						bill_frght_to_addr2 = al_orm.bill_frght_to_addr2,
						bill_frght_to_addr3 = al_orm.bill_frght_to_addr3,
						bill_frght_to_city = al_orm.bill_frght_to_city,
						bill_frght_to_state = al_orm.bill_frght_to_state,
						bill_frght_to_zip =  al_orm.bill_frght_to_zip,
						ship_to_code = al_orm.ship_to_code,
						ship_to_name = al_orm.ship_to_name,
						ship_to_addr1 = al_orm.ship_to_addr1,
						ship_to_addr2 = al_orm.ship_to_addr2,
						ship_to_addr3 = al_orm.ship_to_addr3,
						ship_to_city = al_orm.ship_to_city,
						ship_to_state = al_orm.ship_to_state,
						ship_to_zip = al_orm.ship_to_zip,
						ship_to_country_code = al_orm.ship_to_country_code,
						ship_to_country_name = al_orm.ship_to_country_name,
						ship_to_phone        = al_orm.ship_to_phone,
						ship_to_residential_flag = al_orm.ship_to_residential_flag,
						ship_to_attention = al_orm.ship_to_attention,
						ship_to_ein = al_orm.ship_to_ein,
						bill_to_code = al_orm.bill_to_code,
						bill_to_name = al_orm.bill_to_name,
						bill_to_addr1 = al_orm.bill_to_addr1,
						bill_to_addr2 = al_orm.bill_to_addr2,
						bill_to_addr3 = al_orm.bill_to_addr3,
						bill_to_city = al_orm.bill_to_city,
						bill_to_state = al_orm.bill_to_state,
						bill_to_zip = al_orm.bill_to_zip,
						bill_to_country_code = al_orm.bill_to_country_code,
						bill_to_country_name = al_orm.bill_to_country_name,
						bill_to_phone        = al_orm.bill_to_phone,
						order_date =  al_orm.order_date,
						arrive_date = al_orm.arrive_date,
						promised_date = al_orm.promised_date,
						weight = al_orm.weight,
						cubic_volume = al_orm.cubic_volume,
						containers = al_orm.containers,
						backorder = al_orm.backorder,
						pre_paid = al_orm.pre_paid,
						cod_amount = al_orm.cod_amount,
						insurance_amount = al_orm.insurance_amount,
						pip_amount = al_orm.pip_amount,
						freight_cost = al_orm.freight_cost,
						carrier = al_orm.carrier,
						carrier_scac = al_orm.carrier_scac,
						carrier_mode = al_orm.carrier_mode,
						freight_terms = al_orm.freight_terms,
						rush = al_orm.rush,
						department = al_orm.department,
						load_seq = al_orm.load_seq,
						bol_number = al_orm.bol_number,
						master_bol_number = al_orm.master_bol_number,
						pro_number = al_orm.pro_number,
						customer_id = al_orm.customer_id,
						status = al_orm.status ,
						earliest_delivery_date = al_orm.earliest_delivery_date,
						latest_delivery_date = al_orm.latest_delivery_date,
						earliest_ship_date = al_orm.earliest_ship_date,
						latest_ship_date = al_orm.latest_ship_date,
						earliest_appt_time = al_orm.earliest_appt_time,
						latest_appt_time = al_orm.latest_appt_time,
						service_level = al_orm.service_level,
						store_order_number = al_orm.store_order_number,
						cust_po_number = al_orm.customer_po_number,
						delivery_name = al_orm.delivery_name,
						delivery_addr1 = al_orm.delivery_addr1,
						delivery_addr2 = al_orm.delivery_addr2,
						delivery_addr3 = al_orm.delivery_addr3,
						delivery_city = al_orm.delivery_city,
						delivery_state = al_orm.delivery_state,
						delivery_zip = al_orm.delivery_zip,
						delivery_country_code = al_orm.delivery_country_code,
						delivery_country_name = al_orm.delivery_country_name,
						delivery_phone = al_orm.delivery_phone,
						bill_frght_to_country_code = al_orm.bill_frght_to_country_code,
						bill_frght_to_country_name = al_orm.bill_frght_to_country_name,
						type_id = al_orm.type_id,
						/*>>>BEGIN HJPDD-8648 CH v1.0*/
						menu_week_hf = al_orm.menu_week_hf,
						recipe_name_hf = al_orm.recipe_name_hf,
						sub_recipe_name_hf = al_orm.sub_recipe_name_hf,
						--v2.0 Allow target reduction only for Staged and Debox WIP work orders
						target_amount_hf = CASE 
							WHEN EXISTS (SELECT 1
									FROM t_lookup lk WITH (NOLOCK)
									WHERE lk.lookup_id = target_orm.type_id
									AND lk.source = 't_order'
									AND lk.lookup_type = 'TYPE'
									AND lk.description = 'Work Orders'
									AND EXISTS (
												 SELECT 1
												 FROM #tmp_wo_status ws
												 WHERE ws.wh_id = target_orm.wh_id
												   AND ws.order_number = target_orm.order_number
												   AND ws.wo_status IN ('STAGED','DEBOX WIP')
												) --v2.0 Check STAGED and DEBOX WIP
									AND ISNULL(al_orm.target_amount_hf, 0) > ISNULL(target_orm.target_amount_hf, 0))
							THEN target_orm.target_amount_hf
							ELSE al_orm.target_amount_hf
							END,
						scheduled_shift_hf = al_orm.scheduled_shift_hf,
						scheduled_start = al_orm.scheduled_start_hf,
						staging_shift_hf = al_orm.staging_shift_hf,
						shift_needed_hf = al_orm.shift_needed_hf,
						cook_start_shift_hf = al_orm.cook_start_shift_hf,
						cook_shift_hf = al_orm.cook_shift_hf,
						cook_methods_hf = al_orm.cook_methods_hf,
						run_percentage_hf = al_orm.run_percentage_hf,
						work_order_id_hf = al_orm.work_order_id_hf,
						/*<<<END HJPDD-8648 CH v1.0*/
						/*>>>BEGIN HJPDD-8924 CH v1.2*/
						run_number_hf = al_orm.run_number_hf,
						/*<<<END HJPDD-8924 CH v1.2*/
						--v2.3 start
						lbs_qty_hf = al_orm.lbs_qty_hf,
						grams_qty_hf = al_orm.grams_qty_hf,
						oz_qty_hf = al_orm.oz_qty_hf,
						ea_qty_hf = al_orm.ea_qty_hf
						--v2.3 end

		--v2.0 Start added to capture target changes						
		OUTPUT
			$action,
		   	inserted.wh_id,
		   	inserted.order_number,
		   	deleted.target_amount_hf,
		   	inserted.target_amount_hf
		INTO #tmp_target_update_log (merge_action, wh_id, order_number, old_target, new_target);
		--v2.0 End
		END TRY
		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
            -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					GOTO MERGE_MASTER;
				END;

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while merging t_order and t_al_host_order_master.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

	--v2.0 Log target changes
	DELETE FROM #tmp_target_update_log
	WHERE merge_action <> 'UPDATE'
	   OR ISNULL(old_target,0) = ISNULL(new_target,0);

	IF EXISTS (SELECT 1 FROM #tmp_target_update_log)
	BEGIN
		SELECT	TOP 1 @v_vchTargetWhID = wh_id,
				@v_vchOldTarget = TRY_CONVERT(NVARCHAR(100),old_target),
				@v_vchTargetOrderNumber = order_number,
				@v_vchNewTarget = TRY_CONVERT(NVARCHAR(100),new_target),
				@v_ftCalculatedTarget = new_target - old_target
		FROM #tmp_target_update_log
		
		BEGIN TRY
		    EXEC usp_log_transaction
		        @tran_type				= '369',
		        @description			= 'WO Target Update',
		        @wh_id					= @v_vchTargetWhID,
		        @control_number			= @v_vchTargetOrderNumber,
				@employee_id			= 'WO IMPORT',
				@tran_qty				= @v_ftCalculatedTarget,
		        @generic_attribute_1	= @v_vchOldTarget,
		        @generic_attribute_2	= @v_vchNewTarget;
		END TRY
		BEGIN CATCH
		    SET @v_vchCode = ERROR_NUMBER();
		    SET @v_vchMsg  = N'Error logging tx: ' + ERROR_MESSAGE();
		    GOTO ERROR_HANDLER;
		END CATCH
	END
	--v2.0 End
-------------------------------------------------
	--Merge order manifest records
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

MERGE_MANIFEST:
	BEGIN TRY
		MERGE
			t_order_manifest target_orm
		USING
		(
			SELECT
				orm.order_id,
				ormm.ship_to_attention,
				ISNULL(ormm.sat_delivery_flag, N'N') AS sat_delivery_flag,
				ISNULL(ormm.registered_mail_flag, N'N') AS registered_mail_flag,
				ISNULL(ormm.restricted_mail_flag, N'N') AS restricted_mail_flag,
				ISNULL(ormm.cod_flag, N'N') AS cod_flag,
				ISNULL(ormm.cod_pay_type, N'N') AS cod_pay_type,
				ISNULL(ormm.cod_option, N'N') AS cod_option,
				ISNULL(ormm.insurance_flag, N'N') AS insurance_flag,
				ISNULL(ormm.cod_amount, 0) AS cod_amount,
				ormm.bill_frght_to_attention,
				ormm.wh_id,
				orm.order_number
			FROM
				t_al_host_order_master ormm WITH(NOLOCK)
			INNER JOIN t_order orm
		        ON orm.wh_id = ormm.wh_id
		       AND orm.order_number = ormm.order_number
			WHERE
				ormm.host_group_id = @in_vchHostGroupID
				AND ormm.import_status = N'I'
				AND UPPER(ormm.processing_code) <> N'DELETE'
		) al_orm
		ON
			(al_orm.order_id = target_orm.order_id)
		WHEN NOT MATCHED
			THEN
				INSERT
					(order_id,
					ship_to_attention,
					sat_delivery_flag,
					registered_mail_flag,
					restricted_mail_flag,
					cod_flag,
					cod_pay_type,
					cod_option,
					insurance_flag,
					cod_amount,
					bill_frght_to_attention)
				VALUES
					(dbo.usf_order_id(al_orm.order_number, al_orm.wh_id),
					al_orm.ship_to_attention,
					al_orm.sat_delivery_flag,
					al_orm.registered_mail_flag,
					al_orm.restricted_mail_flag,
					al_orm.cod_flag,
					al_orm.cod_pay_type,
					al_orm.cod_option,
					al_orm.insurance_flag,
					al_orm.cod_amount,
					al_orm.bill_frght_to_attention
					)
		WHEN MATCHED
			THEN
				UPDATE
				SET
					ship_to_attention = al_orm.ship_to_attention,
					sat_delivery_flag = al_orm.sat_delivery_flag,
					registered_mail_flag = al_orm.registered_mail_flag,
					restricted_mail_flag = al_orm.restricted_mail_flag,
					cod_flag = al_orm.cod_flag,
					cod_pay_type = al_orm.cod_pay_type,
					cod_option = al_orm.cod_option,
					insurance_flag = al_orm.insurance_flag,
					cod_amount = al_orm.cod_amount,
					bill_frght_to_attention = al_orm.bill_frght_to_attention;
	END TRY
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					GOTO MERGE_MANIFEST;
				END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while merging t_order_manifest.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

-------------------------------------------------
  --Fix al host order detail itme number
    --this allows simple join to t_item_master downstream instead of OR
-------------------------------------------------
  -- Set transaction retry count
  SET @v_nRetryCount = 3;

-- update t_al_host_order_detail.item_number where t_al_host_order_detail.item_number is NULL or does not exists in t_item_master (3PL).
-- This is used later during merge to easily join across item_number and improve performance
FIXITM_DETAIL:
BEGIN TRY
  UPDATE hord
     SET item_number = itm.item_number
    FROM t_al_host_order_detail hord
   INNER JOIN t_item_master itm  with (NOLOCK)
      ON itm.wh_id = hord.wh_id
     AND itm.item_number <> ISNULL(hord.item_number, '')
     AND itm.display_item_number = hord.display_item_number
     AND itm.client_code = ISNULL(hord.client_code, hord.wh_id)
   WHERE hord.host_group_id = @in_vchHostGroupID;

END TRY
    --Check for errors
BEGIN CATCH
    SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
    IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
      BEGIN
        SET @v_nRetryCount = @v_nRetryCount - 1;
        GOTO FIXITM_DETAIL;
      END;

    SET @v_vchCode =ERROR_NUMBER();
    SET @v_vchMsg = N'A SQL error occured while fix t_al_host_order_detail item number.';
    SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
    GOTO ERROR_DETAIL;
END CATCH

-------------------------------------------------
  --Fix al host order detail order number
    --this allows simple join to t_item_master downstream instead of OR
-------------------------------------------------
  -- Set transaction retry count
  SET @v_nRetryCount = 3;

-- update t_al_host_order_detail.order_number where t_al_host_order_detail.order_number is NULL or does not exists in t_order (3PL).
-- This is used later during merge to easily join across order_number and improve performance
FIXORNUM_DETAIL:
BEGIN TRY
  UPDATE hord
     SET order_number = orm.order_number
    FROM t_al_host_order_detail hord
   INNER JOIN  t_order orm with (NOLOCK)
      ON orm.wh_id = hord.wh_id
     AND orm.order_number <> ISNULL(hord.order_number, '')
     AND orm.display_order_number = hord.display_order_number
     AND orm.client_code = ISNULL(hord.client_code, hord.wh_id)
   WHERE hord.host_group_id = @in_vchHostGroupID;

END TRY
    --Check for errors
BEGIN CATCH
    SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
    IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
      BEGIN
        SET @v_nRetryCount = @v_nRetryCount - 1;
        GOTO FIXORNUM_DETAIL;
      END;

    SET @v_vchCode = ERROR_NUMBER();
    SET @v_vchMsg = N'A SQL error occured while fix t_al_host_order_detail order number.';
    SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
    GOTO ERROR_DETAIL;
END CATCH

-------------------------------------------------
	--Data Scrubbing t_al_host_order_detail
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

SCRUB_DETAIL:
	BEGIN TRY
		UPDATE
			al_ord
		SET al_ord.error_msg = (CASE
									WHEN NOT EXISTS (SELECT 1 FROM t_whse whse WHERE whse.wh_id = al_ord.wh_id)
									THEN @c_vchInvWhId
									ELSE ''
								END)
								+
								(CASE
									WHEN (ISNULL(al_ord.order_number, '-1') = '-1' AND ISNULL(al_ord.display_order_number, '-1') = '-1')
									THEN @c_vchInvOrderNumber
									ELSE ''
								END)
								+
								(CASE
									WHEN (al_ord.processing_code <> N'New' AND al_ord.processing_code <> N'Update' AND al_ord.processing_code <> N'Delete')
									THEN @c_vchInvORMProcCode
									ELSE ''
								END)
								+
								(CASE
									WHEN NOT EXISTS (SELECT 1
				                                     FROM t_item_master itm WITH(NOLOCK)
						                             INNER JOIN t_item_uom itu WITH(NOLOCK)
						                                ON itm.item_number = itu.item_number
						                                AND itm.wh_id = itu.wh_id
					                                    WHERE al_ord.item_number = itm.item_number
					                                      AND al_ord.wh_id = itm.wh_id
													)
								THEN @c_vchInvItemOnOrder
									ELSE ''
								END)
								+
								(CASE
									WHEN EXISTS (SELECT 1
													FROM (SELECT al_ord1.host_group_id, al_ord1.wh_id,ISNULL(al_ord.client_code,al_ord.client_code) AS client_code, al_ord1.order_number, al_ord1.display_order_number, al_ord1.line_number, COUNT(0) AS b
															FROM t_al_host_order_detail al_ord1 WITH(NOLOCK)
															GROUP BY al_ord1.host_group_id, al_ord1.wh_id,ISNULL(al_ord1.client_code,al_ord1.client_code) , al_ord1.order_number, al_ord1.display_order_number, al_ord1.line_number) a
													WHERE a.b > 1
													AND al_ord.line_number = a.line_number
													AND al_ord.host_group_id = a.host_group_id
													AND ISNULL(al_ord.order_number,'-1') = ISNULL(a.order_number,'-1')
													AND (ISNULL(al_ord.display_order_number,'-1') = ISNULL(a.display_order_number,'-1')
														AND ISNULL(al_ord.client_code,al_ord.client_code) = a.client_code)
													AND al_ord.wh_id = a.wh_id)
									THEN @c_vchDupOrderDetailLine
									ELSE ''
								END)
								+
								(CASE
									WHEN NOT EXISTS (SELECT 1
				                                     FROM t_order orm WITH(NOLOCK)
				                                     WHERE orm.wh_id = al_ord.wh_id
				                                      AND orm.order_number = al_ord.order_number)
									THEN @c_vchParentRecMissing --Master record failed
									ELSE ''
								END)
								+
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK) --2024-08-29    v1.1      RB  	HJPDD-8708 Added to not run this validation on work orders
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_ord.wh_id
                                                    AND orm.order_number = al_ord.order_number
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status <> 'U')
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  <> 'Work Orders'
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+
								--2024-08-29    v1.1      RB  	HJPDD-8708 Added for work order validation
								--v2.0 Exclude STAGED and DEBOX WIP statuses from picked_quantity validation
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK)
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_ord.wh_id
                                                    AND orm.order_number = al_ord.order_number
													AND NOT EXISTS (SELECT 1 FROM #tmp_canceled_orders tco WHERE tco.wh_id = al_ord.wh_id AND tco.order_number = al_ord.order_number) --v2.5
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status  IN ( 'A','C'))
													   --OR wkq.work_status <> 'H'
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  = 'Work Orders'
													AND EXISTS (
													    SELECT 1
													    FROM #tmp_wo_status ws
													    WHERE ws.wh_id = orm.wh_id
													      AND ws.order_number = orm.order_number
													      AND ws.wo_status NOT IN ('STAGED','DEBOX WIP')
														) --v2.0 Exclude STAGED and DEBOX WIP
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+
								--v2.0 Allow Only target reduction for Staged and Debox WIP work orders
								-- Only check target_amount_hf as other fields are derived from it
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_order orm WITH(NOLOCK)
                                                   JOIN t_lookup lk WITH (NOLOCK)
													ON lk.lookup_id = orm.type_id
                                                   JOIN t_al_host_order_master al_orm_val WITH(NOLOCK)
													ON al_orm_val.wh_id = orm.wh_id
													AND al_orm_val.order_number = orm.order_number
													AND al_orm_val.host_group_id = al_ord.host_group_id
                                                  WHERE orm.wh_id = al_ord.wh_id
                                                    AND orm.order_number = al_ord.order_number
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  = 'Work Orders'
													AND EXISTS (
													    SELECT 1
													    FROM #tmp_wo_status ws
													    WHERE ws.wh_id = orm.wh_id
													      AND ws.order_number = orm.order_number
													      AND ws.wo_status IN ('STAGED','DEBOX WIP')
														) --v2.0 Check STAGED and DEBOX WIP
													AND ISNULL(al_orm_val.target_amount_hf, 0) > ISNULL(orm.target_amount_hf, 0)
													)
									THEN @c_vchWorkOrderTargetIncreaseRestricted
									ELSE ''
								END)
								+
								(CASE
									WHEN (ISNULL(al_ord.line_number, '-1') = '-1')
									THEN @c_vchLineNumberMissing
									ELSE ''
								END)
								+
								(CASE
									WHEN (al_ord.client_code IS NOT NULL AND NOT EXISTS (SELECT 1
													FROM t_client cl WITH(NOLOCK)
														WHERE cl.wh_id = al_ord.wh_id
															AND cl.client_code = al_ord.client_code
													)
											)
									THEN @c_vchInvalidClientCode
									ELSE ''
								END)
								+
								(CASE
									WHEN (ISNULL(qty, 0) <= 0) -- 	2025-05-02    v1.7      RB		HJPDD-18206 Work Order Import Status Errors
									THEN @c_vchQuantity
									ELSE ''
								END)
								+
								(CASE
									WHEN EXISTS (SELECT
													 1
                                                 FROM
												     t_af_result_data ard WITH (NOLOCK)
												 WHERE
												     ard.wh_id = al_ord.wh_id
													 AND ard.order_number = al_ord.order_number
													 AND ard.item_number = al_ord.item_number
									                 AND ard.thread_status = N'N'
											)
									THEN @c_vchOrderAllocating
									ELSE ''
								END),
								import_status = N'I'
		FROM
			t_al_host_order_detail al_ord WITH(NOLOCK)
		WHERE
			al_ord.host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SCRUB_DETAIL;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while validating t_al_host_order_detail data.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DETAIL;
	END CATCH

	-- *************** DIA ********************
	-- This Cursor finds the stored attribute id
	OPEN CurTemp_Att_Value
	FETCH NEXT FROM CurTemp_Att_Value INTO
		@v_inHost_order_detail_id,@v_vchWh_id,@v_vchItem_number,
		@v_vchGen_att_value1, @v_vchGen_att_value2,	@v_vchGen_att_value3,
		@v_vchGen_att_value4, @v_vchGen_att_value5,	@v_vchGen_att_value6,
		@v_vchGen_att_value7, @v_vchGen_att_value8,	@v_vchGen_att_value9,
		@v_vchGen_att_value10, @v_vchGen_att_value11
	WHILE @@FETCH_STATUS = 0
	BEGIN
		EXECUTE @v_nReturn =  usp_get_po_stored_attribute_id @v_vchItem_number, @v_vchWh_id,
										   @v_vchGen_att_value1,
										   @v_vchGen_att_value2,
										   @v_vchGen_att_value3,
										   @v_vchGen_att_value4,
										   @v_vchGen_att_value5,
										   @v_vchGen_att_value6,
										   @v_vchGen_att_value7,
										   @v_vchGen_att_value8,
										   @v_vchGen_att_value9,
										   @v_vchGen_att_value10,
										   @v_vchGen_att_value11,
										   @out_vchErrMsg OUTPUT,
										   @out_nStoAttId OUTPUT

		SELECT @v_nSysErrorNum = @@ERROR, @v_nSysRowCount = @@ROWCOUNT
		IF @v_nReturn <> 0 AND @v_nReturn <> -1 -- A zero means success.
		BEGIN
			SET @v_nSysErrorNum = 0;
			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'An error occurred in stored procedure usp_get_po_stored_attribute_id with a return code of ' +
				ISNULL(CONVERT(VARCHAR(30),@v_nReturn),'(NULL)') + N'.';
			CLOSE CurTemp_Att_Value;
			DEALLOCATE CurTemp_Att_Value;
			GOTO ERROR_DETAIL;
		END;

		IF @v_nReturn = -1 --This means that the the stored attibure id sent is invalid.
			SET @out_nStoAttId = -1;

		IF @out_nStoAttId IS NOT NULL
			UPDATE
				t_al_host_order_detail
			SET
				processing_satt_id = @out_nStoAttId,
				error_msg = CASE
								WHEN @out_nStoAttId = -1
								THEN @c_vchInvalidCollectionID
								ELSE ''
							END
			WHERE
				host_order_detail_id = @v_inHost_order_detail_id;

		FETCH NEXT FROM CurTemp_Att_Value INTO
		@v_inHost_order_detail_id,@v_vchWh_id,@v_vchItem_number,
		@v_vchGen_att_value1, @v_vchGen_att_value2,	@v_vchGen_att_value3,
		@v_vchGen_att_value4, @v_vchGen_att_value5,	@v_vchGen_att_value6,
		@v_vchGen_att_value7, @v_vchGen_att_value8,	@v_vchGen_att_value9,
		@v_vchGen_att_value10, @v_vchGen_att_value11
	END;
	CLOSE CurTemp_Att_Value;
	DEALLOCATE CurTemp_Att_Value;


	-- Set transaction retry count
	SET @v_nRetryCount = 3;

SET_ERROR_DETAIL:
	BEGIN TRY
		UPDATE
			t_al_host_order_detail
		SET
			import_status = N'E',
			error_msg = CASE
							WHEN ISNULL(error_msg, '') = ''
							THEN ' At least one detail row failed validation |'
							ELSE error_msg
						END
		 WHERE
			host_group_id = @in_vchHostGroupID
		 --Update orders that have any error_msg not blank
			AND EXISTS (SELECT 1
							FROM
								t_al_host_order_detail ord WITH(NOLOCK)
						WHERE
							ord.host_group_id = t_al_host_order_detail.host_group_id
							AND ord.wh_id = t_al_host_order_detail.wh_id
							AND ISNULL(ord.order_number, '-1') = ISNULL(t_al_host_order_detail.order_number, '-1')
							AND (ISNULL(ord.display_order_number,'-1') = ISNULL(t_al_host_order_detail.display_order_number,'-1')
								AND ISNULL(ord.client_code,ord.wh_id) = ISNULL(t_al_host_order_detail.client_code,t_al_host_order_detail.wh_id))
							--AND import_status = 'E'
							AND ISNULL(error_msg,'') <> '')
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SET_ERROR_DETAIL;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_detail import_status column.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DETAIL;
	END CATCH


-------------------------------------------------
	--Log error for failed rows
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

DETAIL_LOGSEND:
	BEGIN TRY

		-- insert any errors that occured on current group into a variable table to be used in sending to t_log_send
		INSERT INTO @t_ErrorMsg (host_order_id, error_msg)
		SELECT host_order_detail_id, error_msg
		FROM t_al_host_order_detail WITH (NOLOCK)
		WHERE host_group_id = @in_vchHostGroupID
		AND import_status = N'E';

		SET @v_nErrCount = @@ROWCOUNT;
		SET @v_nCount = 1;

		WHILE @v_nCount <= @v_nErrCount
			BEGIN

				SELECT TOP 1 @v_nHostOrderID = host_order_id, @v_vchErrMsg = error_msg
				FROM @t_ErrorMsg;

				SET @v_vchErrMsg =  N'Process: Import Outbound Order. Errors occured importing for t_al_host_order_detail: ' + @v_vchErrMsg + '. ';
				EXEC usp_log_message NULL, NULL, NULL, 2,  @v_vchErrMsg, 1;

				DELETE FROM @t_ErrorMsg
				WHERE host_order_id = @v_nHostOrderID;

				SET @v_nCount = @v_nCount + 1;
			END
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO DETAIL_LOGSEND;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_detail records to t_logsend.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DETAIL;
	END CATCH

	-- Set transaction retry count
	SET @v_nRetryCount = 3;

DETAIL_EXCEPTION:
	BEGIN TRY
		INSERT INTO
			t_exception_log (tran_type, exception_date, wh_id, description, error_message)
		SELECT
			N'IMPOR', GETDATE(), wh_id, N'Scrubbing rules caught erros for t_al_host_order_detail', N'Process: Import Outbound Order. ' + error_msg + '. '
		FROM
			t_al_host_order_detail WITH (NOLOCK)
		WHERE
			host_group_id = @in_vchHostGroupID
			AND import_status = N'E'
			AND ISNULL(error_msg,'') <> '';
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO DETAIL_EXCEPTION;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_detail records to t_exception_log.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DETAIL;
	END CATCH


-------------------------------------------------
	--Merge order detail records
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

MERGE_DETAIL:
	BEGIN TRY
		MERGE
			t_order_detail AS target_ord
		USING
		(
		SELECT
			alod.host_order_detail_id,
			alod.host_order_master_id,
			orm.order_id,
			alod.host_group_id,
			alod.record_create_date,
			alod.processing_code,
			alod.wh_id,
            wh.country_code,  --v2.2
			ISNULL(alod.client_code, alod.wh_id) AS client_code,
			--Order number
			CASE WHEN alod.order_number IS NOT NULL THEN alod.order_number
				-- order exists lookup value
				WHEN (SELECT N'1' FROM t_order o
						WHERE  o.wh_id = alod.wh_id
						AND  (o.display_order_number = alod.display_order_number and o.client_code = ISNULL(alod.client_code,alod.wh_id))) = '1'
					THEN (SELECT o.order_number FROM t_order o
						WHERE o.wh_id = alod.wh_id
							AND (o.display_order_number = alod.display_order_number and o.client_code = ISNULL(alod.client_code,alod.wh_id)))
				-- order does not exists use aggregate
				ELSE dbo.usf_3PLAggregateFunction(ISNULL(alod.client_code, alod.wh_id), alod.display_order_number,
					(SELECT c1 FROM t_whse_control WHERE control_type = N'AGGREGATE CONTROL' AND wh_id = alod.wh_id),
					(SELECT c2 FROM t_whse_control WHERE control_type = N'AGGREGATE CONTROL' AND wh_id = alod.wh_id))
				END AS order_number,
			--Display Order number
			CASE WHEN alod.display_order_number IS NULL AND alod.order_number IS NOT NULL THEN alod.order_number
				WHEN alod.display_order_number IS NOT NULL THEN alod.display_order_number
				END AS display_order_number,
			alod.line_number,
			i.item_number,
			i.display_item_number,
			i.item_master_id,
			i.uom, --v2.4
			alod.item_description,
			alod.cust_part,
			alod.lot_number,
			alod.qty,
			alod.unit_weight,
			alod.unit_volume,
			alod.extended_weight,
			alod.extended_volume,
			alod.haz_material,
			alod.bol_class,
			alod.bol_code,
			alod.order_uom,
			alod.host_wave_id,
			CASE WHEN (orm.manifest_carrier_id IS NOT NULL OR
						orm.ship_via_id IS NOT NULL)
			THEN CASE WHEN (SELECT COUNT(itm.item_number)
	                        FROM t_item_uom uom WITH(NOLOCK)
	                        INNER JOIN t_item_master itm WITH(NOLOCK)
	                           ON itm.wh_id = uom.wh_id
	                           AND itm.item_number = uom.item_number
	                        WHERE uom.wh_id = alod.wh_id
	                           AND itm.wh_id = alod.wh_id
	                           AND (itm.item_number = alod.item_number   )
							   AND shippable_uom = 'Y') >= 1
							THEN 'Y'
							ELSE 'N'
						END
			ELSE 'N'
			END AS use_shippable_uom,
			alod.processing_satt_id AS stored_attribute_id,
			alod.hold_reason_id,
			-- This is only needed if Wave or Load flag is set.
			-- load is "set" when next_value = 2, 3, or 5
			-- wave is "set" when next_value = 1, 2, or 4
			CASE WHEN whse.next_value IN (1, 2, 3, 4, 5)
					   THEN N'E' ELSE NULL
						END AS unit_pack,
			CASE WHEN whse.next_value IN (1, 2, 4)
					   THEN alod.qty ELSE 0  
						END AS afo_plan_qty,
			CASE WHEN whse.next_value IN (2, 3, 5)
					   THEN alod.qty ELSE 0
						END AS tran_plan_qty,
			CASE WHEN whse.next_value IN (1, 2, 3, 4, 5)
					   THEN N'P' ELSE NULL
						END AS line_type,
			ISNULL(alod.unit_insurance_amount, 0) AS unit_insurance_amount,
			/*>>>BEGIN HJPDD-8648 CH v1.0*/
			alod.sub_recipe_code_hf,
			alod.sub_recipe_description_hf,
			/*>>>END HJPDD-8648 CH v1.0*/
			/*>>>BEGIN HJPDD-8924 CH v1.2*/
			alod.lbs_qty_hf,
			alod.grams_qty_hf,
			alod.oz_qty_hf,
			alod.ea_qty_hf
			/*>>>END HJPDD-8924 CH v1.2*/
		FROM
			t_al_host_order_detail alod WITH(NOLOCK)
		INNER JOIN t_order orm WITH(NOLOCK)
	        ON alod.order_number = orm.order_number
	        AND alod.wh_id = orm.wh_id
		LEFT OUTER JOIN t_whse_control whse WITH(NOLOCK)
			ON orm.wh_id = whse.wh_id
			AND whse.control_type = N'AFA_INSTALLED'
		INNER JOIN t_item_master i WITH(NOLOCK)--Item must exists in item master table.
			ON i.wh_id = alod.wh_id
	        AND i.item_number = alod.item_number
        --v2.2 start
		INNER JOIN t_whse wh WITH(NOLOCK)
			ON alod.wh_id = wh.wh_id
        --v2.2 end
		WHERE alod.host_group_id = @in_vchHostGroupID
			AND alod.import_status = N'I'
			AND UPPER(alod.processing_code) <> N'DELETE'
		) alod
			ON (target_ord.wh_id = alod.wh_id
			AND target_ord.order_number = alod.order_number
			AND target_ord.line_number = alod.line_number)
		WHEN NOT MATCHED
			THEN
				INSERT
					(order_id,
					wh_id,
					item_master_id,
					order_number,
					line_number,
					item_number,
					qty,
					haz_material,
					b_o_l_class,
					b_o_l_code,
					item_description,
					cust_part,
					lot_number,
					unit_weight,
					unit_volume,
					extended_weight,
					extended_volume,
					order_uom,
					host_wave_id,
					use_shippable_uom,
					stored_attribute_id,
					hold_reason_id,
					unit_pack,
					afo_plan_qty,
					tran_plan_qty,
					line_type,
					unit_insurance_amount,
					/*>>>BEGIN HJPDD-8648 CH v1.0*/
					sub_recipe_code_hf,
					sub_recipe_description_hf,
					/*>>>END HJPDD-8648 CH v1.0*/
					/*>>>BEGIN HJPDD-8924 CH v1.2*/
					lbs_qty_hf,
					grams_qty_hf,
					oz_qty_hf,
					ea_qty_hf
					/*>>>END HJPDD-8924 CH v1.2*/
					)
				VALUES
					(alod.order_id,
					alod.wh_id,
					alod.item_master_id,
					alod.order_number,
					alod.line_number,
					alod.item_number,
					--CEILING(alod.lbs_qty_hf), --v1.9 alod.qty, --v2.4
					--CASE WHEN ISNULL(alod.uom, '') = 'EA' THEN ISNULL(CEILING(alod.ea_qty_hf), 0) 
					--	 ELSE ISNULL(CEILING(alod.lbs_qty_hf), 0) 
					--END, --v2.4
					CASE 
						WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
						WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.lbs_qty_hf),  0)
						WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
						WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.grams_qty_hf),0)
					END, --v2.2
					alod.haz_material,
					alod.bol_class,
					alod.bol_code,
					alod.item_description,
					alod.cust_part,
					alod.lot_number,
					alod.unit_weight,
					alod.unit_volume,
					alod.extended_weight,
					alod.extended_volume,
					alod.order_uom,
					alod.host_wave_id,
					alod.use_shippable_uom,
					alod.stored_attribute_id,
					alod.hold_reason_id,
					alod.unit_pack,
					--CEILING(alod.lbs_qty_hf), --v1.9 alod.afo_plan_qty, --v2.4
					--CEILING(alod.lbs_qty_hf), --v1.9 alod.tran_plan_qty,--v2.4
					--CASE WHEN ISNULL(alod.uom, '') = 'EA' THEN ISNULL(CEILING(alod.ea_qty_hf), 0) 
					--	 ELSE ISNULL(CEILING(alod.lbs_qty_hf), 0) 
					--END, --v2.4
					--CASE WHEN ISNULL(alod.uom, '') = 'EA' THEN ISNULL(CEILING(alod.ea_qty_hf), 0) 
					--	 ELSE ISNULL(CEILING(alod.lbs_qty_hf), 0) 
					--END, --v2.4
					CASE 
						WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
						WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.lbs_qty_hf),  0)
						WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
						WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.grams_qty_hf),0)
					END, --v2.2
					CASE 
						WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
						WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.lbs_qty_hf),  0)
						WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
						WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.grams_qty_hf),0)
					END, --v2.2
					alod.line_type,
					alod.unit_insurance_amount,
					/*>>>BEGIN HJPDD-8648 CH v1.0*/
					alod.sub_recipe_code_hf,
					alod.sub_recipe_description_hf,
					/*>>>END HJPDD-8648 CH v1.0*/
					/*>>>BEGIN HJPDD-8924 CH v1.2*/
					alod.lbs_qty_hf,
					alod.grams_qty_hf,
					alod.oz_qty_hf,
					alod.ea_qty_hf
					/*>>>END HJPDD-8924 CH v1.2*/
					)
		WHEN MATCHED
			THEN
				UPDATE
					SET
						wh_id = alod.wh_id,
						order_number = alod.order_number,
						line_number = alod.line_number,
						item_number = alod.item_number,
						--qty = CEILING(alod.lbs_qty_hf), --v1.9 alod.qty, --v2.4
						--qty = CASE WHEN ISNULL(alod.uom, '') = 'EA' THEN ISNULL(CEILING(alod.ea_qty_hf), 0) 
						--		   ELSE ISNULL(CEILING(alod.lbs_qty_hf), 0) 
						--	  END, --v2.4
						qty = CASE 
								WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
								WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.lbs_qty_hf),  0)
								WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
								WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.grams_qty_hf),0)
							  END, --v2.2
						haz_material = alod.haz_material,
						b_o_l_class = alod.bol_class,
						b_o_l_code = alod.bol_code,
						item_description = alod.item_description,
						cust_part = alod.cust_part,
						lot_number = alod.lot_number,
						unit_weight = alod.unit_weight,
						unit_volume = alod.unit_volume,
						extended_weight = alod.extended_weight,
						extended_volume = alod.extended_volume,
						order_uom = alod.order_uom,
						host_wave_id = alod.host_wave_id,
						stored_attribute_id = alod.stored_attribute_id,
						hold_reason_id = alod.hold_reason_id,
						unit_pack = alod.unit_pack,
						--afo_plan_qty = CEILING(alod.lbs_qty_hf), --v1.9 alod.afo_plan_qty,  --v2.4
						--tran_plan_qty = CEILING(alod.lbs_qty_hf), --v1.9 alod.tran_plan_qty,--v2.4					
						--afo_plan_qty = CASE WHEN ISNULL(alod.uom, '') = 'EA' THEN ISNULL(CEILING(alod.ea_qty_hf), 0) 
						--					ELSE ISNULL(CEILING(alod.lbs_qty_hf), 0) 
						--					END, --v2.4
						--tran_plan_qty = CASE WHEN ISNULL(alod.uom, '') = 'EA' THEN ISNULL(CEILING(alod.ea_qty_hf), 0) 
						--					 ELSE ISNULL(CEILING(alod.lbs_qty_hf), 0) 
						--					 END, --v2.4
						afo_plan_qty = CASE 
											WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
											WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.lbs_qty_hf),  0)
											WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
											WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.grams_qty_hf),0)
									   END, --v2.2
						tran_plan_qty = CASE 
											WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
											WHEN ISNULL(alod.country_code, '') =  'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.lbs_qty_hf),  0)
											WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') =  'EA' THEN ISNULL(CEILING(alod.ea_qty_hf),   0)
											WHEN ISNULL(alod.country_code, '') <> 'US' AND ISNULL(alod.uom, '') <> 'EA' THEN ISNULL(CEILING(alod.grams_qty_hf),0)
										END, --v2.2
						line_type = alod.line_type,
						unit_insurance_amount = alod.unit_insurance_amount,
						/*>>>BEGIN HJPDD-8648 CH v1.0*/
						sub_recipe_code_hf = alod.sub_recipe_code_hf,
						sub_recipe_description_hf = alod.sub_recipe_description_hf,
						/*>>>END HJPDD-8648 CH v1.0*/
						/*>>>BEGIN HJPDD-8924 CH v1.2*/
						lbs_qty_hf = alod.lbs_qty_hf,
						grams_qty_hf = alod.grams_qty_hf,
						oz_qty_hf = alod.oz_qty_hf,
						ea_qty_hf = alod.ea_qty_hf
						/*>>>END HJPDD-8924 CH v1.2*/;

	END TRY
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO MERGE_DETAIL;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while merging t_order_detail and t_al_host_order_detail.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DETAIL;
	END CATCH
    
--v2.3 start
	SET @v_nRetryCount = 3;

INSERT_MISSING_DETAIL:
	BEGIN TRY
		INSERT INTO t_order_detail
			(order_id,
			wh_id,
			item_master_id,
			order_number,
			line_number,
			item_number,
			qty,
			afo_plan_qty,
			tran_plan_qty,
			line_type,
			unit_pack,
			use_shippable_uom,
			lbs_qty_hf,
			grams_qty_hf,
			oz_qty_hf,
			ea_qty_hf,
			sub_recipe_code_hf)
		SELECT
			orm.order_id,
			al_orm.wh_id,
			itm.item_master_id,
			orm.order_number,
			'1' AS line_number,
			al_orm.store_order_number AS item_number,
			CASE
				WHEN ISNULL(wh.country_code, '') =  'US' AND ISNULL(itm.uom, '') =  'EA' THEN ISNULL(CEILING(al_orm.ea_qty_hf),   0)
				WHEN ISNULL(wh.country_code, '') =  'US' AND ISNULL(itm.uom, '') <> 'EA' THEN ISNULL(CEILING(al_orm.lbs_qty_hf),  0)
				WHEN ISNULL(wh.country_code, '') <> 'US' AND ISNULL(itm.uom, '') =  'EA' THEN ISNULL(CEILING(al_orm.ea_qty_hf),   0)
				WHEN ISNULL(wh.country_code, '') <> 'US' AND ISNULL(itm.uom, '') <> 'EA' THEN ISNULL(CEILING(al_orm.grams_qty_hf),0)
			END AS qty,
			CASE
				WHEN ISNULL(wh.country_code, '') =  'US' AND ISNULL(itm.uom, '') =  'EA' THEN ISNULL(CEILING(al_orm.ea_qty_hf),   0)
				WHEN ISNULL(wh.country_code, '') =  'US' AND ISNULL(itm.uom, '') <> 'EA' THEN ISNULL(CEILING(al_orm.lbs_qty_hf),  0)
				WHEN ISNULL(wh.country_code, '') <> 'US' AND ISNULL(itm.uom, '') =  'EA' THEN ISNULL(CEILING(al_orm.ea_qty_hf),   0)
				WHEN ISNULL(wh.country_code, '') <> 'US' AND ISNULL(itm.uom, '') <> 'EA' THEN ISNULL(CEILING(al_orm.grams_qty_hf),0)
			END AS afo_plan_qty,
			CASE
				WHEN ISNULL(wh.country_code, '') =  'US' AND ISNULL(itm.uom, '') =  'EA' THEN ISNULL(CEILING(al_orm.ea_qty_hf),   0)
				WHEN ISNULL(wh.country_code, '') =  'US' AND ISNULL(itm.uom, '') <> 'EA' THEN ISNULL(CEILING(al_orm.lbs_qty_hf),  0)
				WHEN ISNULL(wh.country_code, '') <> 'US' AND ISNULL(itm.uom, '') =  'EA' THEN ISNULL(CEILING(al_orm.ea_qty_hf),   0)
				WHEN ISNULL(wh.country_code, '') <> 'US' AND ISNULL(itm.uom, '') <> 'EA' THEN ISNULL(CEILING(al_orm.grams_qty_hf),0)
			END AS tran_plan_qty,
			CASE WHEN whse.next_value IN (1, 2, 3, 4, 5) THEN N'P' ELSE NULL END AS line_type,
			CASE WHEN whse.next_value IN (1, 2, 3, 4, 5) THEN N'E' ELSE NULL END AS unit_pack,
			'N' AS use_shippable_uom,
			al_orm.lbs_qty_hf,
			al_orm.grams_qty_hf,
			al_orm.oz_qty_hf,
			al_orm.ea_qty_hf,
			al_orm.store_order_number + '-G' AS sub_recipe_code_hf
		FROM t_al_host_order_master al_orm WITH(NOLOCK)
		INNER JOIN t_order orm WITH(NOLOCK)
			ON orm.wh_id = al_orm.wh_id AND orm.order_number = al_orm.order_number
		INNER JOIN t_whse wh WITH(NOLOCK)
			ON wh.wh_id = al_orm.wh_id
		INNER JOIN t_item_master itm WITH(NOLOCK)
			ON itm.wh_id = al_orm.wh_id AND itm.item_number = al_orm.store_order_number
		LEFT OUTER JOIN t_whse_control whse WITH(NOLOCK)
			ON orm.wh_id = whse.wh_id AND whse.control_type = N'AFA_INSTALLED'
		LEFT OUTER JOIN v_type vlkp WITH(NOLOCK)
			ON UPPER(al_orm.order_type) = UPPER(vlkp.type)
			AND UPPER(vlkp.source) = UPPER(N't_order')
			AND vlkp.locale_id = N'1033'
		WHERE al_orm.host_group_id = @in_vchHostGroupID
			AND al_orm.import_status = N'I'
			AND UPPER(al_orm.processing_code) <> N'DELETE'
			AND vlkp.type_id = 33
			AND al_orm.store_order_number IS NOT NULL
			AND NOT EXISTS (
				SELECT 1 FROM t_al_host_order_detail alod WITH(NOLOCK)
				WHERE alod.host_group_id = @in_vchHostGroupID
				AND alod.wh_id = al_orm.wh_id
				AND alod.display_order_number = al_orm.display_order_number
			)
			AND NOT EXISTS (
				SELECT 1 FROM t_order_detail od WITH(NOLOCK)
				WHERE od.wh_id = orm.wh_id
				AND od.order_number = orm.order_number
			);
	END TRY
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO INSERT_MISSING_DETAIL;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while inserting missing t_order_detail.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DETAIL;
	END CATCH
--v2.3 end

-------------------------------------------------
  --Fix al host order comment order number
    --this allows simple join to t_item_master downstream instead of OR
-------------------------------------------------
  -- Set transaction retry count
  SET @v_nRetryCount = 3;

-- update t_al_host_order_comment.order_number where t_al_host_order_comment.order_number is NULL or does not exists in t_order (3PL).
-- This is used later during merge to easily join across order_number and improve performance
FIXORNUM_COMMENT:
BEGIN TRY
  UPDATE horc
     SET order_number = orm.order_number
    FROM t_al_host_order_comment horc
   INNER JOIN  t_order orm with (NOLOCK)
      ON orm.wh_id = horc.wh_id
     AND orm.order_number <> ISNULL(horc.order_number, '')
     AND orm.display_order_number = horc.display_order_number
     AND orm.client_code = ISNULL(horc.client_code, horc.wh_id)
   WHERE horc.host_group_id = @in_vchHostGroupID;

END TRY
    --Check for errors
BEGIN CATCH
    SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
    IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
      BEGIN
        SET @v_nRetryCount = @v_nRetryCount - 1;
        GOTO FIXORNUM_COMMENT;
      END;

    SET @v_vchCode = ERROR_NUMBER();
    SET @v_vchMsg = N'A SQL error occured while fix t_al_host_order_detail order number.';
    SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
    GOTO ERROR_DETAIL;
END CATCH

-------------------------------------------------
	--Data Scrubbing t_al_host_order_comment
-------------------------------------------------
-- Set transaction retry count
	SET @v_nRetryCount = 3;

SCRUB_COMMENT:
	BEGIN TRY
		UPDATE
			al_orc
		SET
			al_orc.error_msg =
								(CASE
									WHEN NOT EXISTS (SELECT 1 FROM t_whse whse WHERE whse.wh_id = al_orc.wh_id)
									THEN @c_vchInvWhId
									ELSE ''
								END)
								+
								(CASE
									WHEN (ISNULL(al_orc.order_number, '-1') = '-1' AND ISNULL(al_orc.display_order_number, '-1') = '-1')
									THEN @c_vchInvOrderNumber
									ELSE ''
								END)
								+
								(CASE
									WHEN (al_orc.processing_code <> N'New' AND al_orc.processing_code <> N'Update' AND al_orc.processing_code <> N'Delete')
									THEN @c_vchInvORMProcCode
									ELSE ''
								END)
								+
								(CASE
									WHEN EXISTS (SELECT 1
													FROM (SELECT al_orc1.host_group_id, al_orc1.wh_id, al_orc1.order_number, al_orc1.display_order_number, al_orc1.header_footer, al_orc1.comment_type, al_orc1.comment_sequence, COUNT(0) AS b
															FROM t_al_host_order_comment al_orc1
															GROUP BY al_orc1.host_group_id, al_orc1.wh_id, al_orc1.order_number, al_orc1.display_order_number, al_orc1.header_footer, al_orc1.comment_type, al_orc1.comment_sequence) a
													WHERE a.b > 1
													AND a.host_group_id = al_orc.host_group_id
													AND a.wh_id = al_orc.wh_id
													AND a.order_number = al_orc.order_number
													AND a.display_order_number = al_orc.display_order_number
													AND a.header_footer = al_orc.header_footer
													AND a.comment_type = al_orc.comment_type
													AND a.comment_sequence = al_orc.comment_sequence)
									THEN @c_vchDupOrderComment
									ELSE ''
								END)
								+
								(CASE
									WHEN NOT EXISTS (SELECT 1
				                                     FROM t_order orm
				                                     WHERE orm.wh_id = al_orc.wh_id
				                                     AND al_orc.order_number = orm.order_number)
									THEN @c_vchParentRecMissing --Master record failed
									ELSE ''
								END)

								+
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK) --2024-08-29    v1.1      RB  	HJPDD-8708 Added to not run this validation on work orders
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_orc.wh_id
                                                    AND orm.order_number = al_orc.order_number
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status <> 'U')
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  <> 'Work Orders'
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+
								--2024-08-29    v1.1      RB  	HJPDD-8708 Added for work order validation
								--v2.0 Exclude STAGED and DEBOX WIP statuses from picked_quantity validation
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK)
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_orc.wh_id
                                                    AND orm.order_number = al_orc.order_number
													AND NOT EXISTS (SELECT 1 FROM #tmp_canceled_orders tco WHERE tco.wh_id = al_orc.wh_id AND tco.order_number = al_orc.order_number) --v2.5
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status  IN ( 'A','C'))
													   --OR wkq.work_status <> 'H'
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  = 'Work Orders'
													AND EXISTS (
													    SELECT 1
													    FROM #tmp_wo_status ws
													    WHERE ws.wh_id = orm.wh_id
													      AND ws.order_number = orm.order_number
													      AND ws.wo_status NOT IN ('STAGED','DEBOX WIP')
														) --v2.0 Exclude STAGED and DEBOX WIP
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+
								(CASE
									WHEN (ISNULL(al_orc.comment_text, '-1') = '-1')
									THEN @c_vchMissingComment
									ELSE ''
								END)
								+
								(CASE
									WHEN (al_orc.client_code IS NOT NULL AND NOT EXISTS (SELECT 1
													FROM t_client cl WITH(NOLOCK)
														WHERE cl.wh_id = al_orc.wh_id
															AND cl.client_code = al_orc.client_code
													)
											)
									THEN @c_vchInvalidClientCode
									ELSE ''
								END),
								import_status = N'I'
		FROM
			t_al_host_order_comment al_orc
		WHERE
			al_orc.host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SCRUB_COMMENT;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while validating t_al_host_order_comment data.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_COMMENT;
	END CATCH

	-- Set transaction retry count
	SET @v_nRetryCount = 3;

SET_ERROR_COMMENT:
	BEGIN TRY
		UPDATE
			t_al_host_order_comment
		SET
			import_status = 'E'
		WHERE
			host_group_id = @in_vchHostGroupID
			AND import_status = 'I'
			AND ISNULL(error_msg,'') <> '';
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SET_ERROR_COMMENT;
			END;

		SET @v_vchCode =ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_detail import_status column.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_COMMENT;
	END CATCH


-------------------------------------------------
	--Log error for failed rows
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

COMMENT_LOGSEND:
	BEGIN TRY

		-- insert any errors that occured on current group into a variable table to be used in sending to t_log_send
		INSERT INTO @t_ErrorMsg (host_order_id, error_msg)
		SELECT host_order_comment_id, error_msg
		FROM t_al_host_order_comment WITH (NOLOCK)
		WHERE host_group_id = @in_vchHostGroupID
		AND import_status = N'E';

		SET @v_nErrCount = @@ROWCOUNT;
		SET @v_nCount = 1;

		WHILE @v_nCount <= @v_nErrCount
			BEGIN

				SELECT TOP 1 @v_nHostOrderID = host_order_id, @v_vchErrMsg = error_msg
				FROM @t_ErrorMsg;

				SET @v_vchErrMsg =  N'Process: Import Outbound Order. Errors occured importing for t_al_host_order_comment: ' + @v_vchErrMsg + '. ';
				EXEC usp_log_message NULL, NULL, NULL, 2,  @v_vchErrMsg, 1;

				DELETE FROM @t_ErrorMsg
				WHERE host_order_id = @v_nHostOrderID;

				SET @v_nCount = @v_nCount + 1;
			END
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO COMMENT_LOGSEND;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_comment records to t_logsend.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_COMMENT;
	END CATCH

	-- Set transaction retry count
	SET @v_nRetryCount = 3;

COMMENT_EXCEPTION:
	BEGIN TRY
		INSERT INTO
			t_exception_log (tran_type, exception_date, wh_id, description, error_message)
		SELECT
			N'IMPOR', GETDATE(), wh_id, N'Scrubbing rules caught erros for t_al_host_order_comment', N'Process: Import Outbound Order. ' + error_msg + '. '
		FROM
			t_al_host_order_comment WITH (NOLOCK)
		WHERE
			host_group_id = @in_vchHostGroupID
			AND import_status = N'E'
			AND ISNULL(error_msg,'') <> '';
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO COMMENT_EXCEPTION;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_comment records to t_exception_log.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_COMMENT;
	END CATCH

-------------------------------------------------
	--Merge order comment records
-------------------------------------------------
    -- Set transaction retry count
	SET @v_nRetryCount = 3;

MERGE_COMMENTS:
	BEGIN TRY
		MERGE t_order_comment target_orc
		USING
		(
		SELECT
			orm.order_id,
			al_orc.wh_id,
			--Order number
			CASE
				WHEN al_orc.order_number IS NOT NULL THEN al_orc.order_number
				-- order exists lookup value
				WHEN (SELECT N'1' FROM t_order o
						WHERE  o.wh_id = al_orc.wh_id
						AND  (o.display_order_number = al_orc.display_order_number and o.client_code = ISNULL(al_orc.client_code,al_orc.wh_id))) = '1'
					THEN (SELECT o.order_number FROM t_order o
						WHERE o.wh_id = al_orc.wh_id
							AND (o.display_order_number = al_orc.display_order_number and o.client_code = ISNULL(al_orc.client_code,al_orc.wh_id)))
			END AS order_number,
			ISNULL(al_orc.header_footer, N'H') AS header_footer,
			ISNULL(al_orc.comment_type, N'W') AS comment_type,
			ISNULL(al_orc.comment_sequence, 0) AS comment_sequence,
			ISNULL(al_orc.comment_date, GETDATE()) AS comment_date,
			al_orc.comment_text
		FROM
			t_al_host_order_comment al_orc WITH(NOLOCK)
		INNER JOIN t_order orm WITH(NOLOCK)
       		ON al_orc.order_number = orm.order_number
      		AND al_orc.wh_id        = orm.wh_id
		WHERE al_orc.host_group_id = @in_vchHostGroupID
			AND UPPER(al_orc.processing_code) <> 'DELETE'
			AND al_orc.import_status = 'I'
		) al_orc
			ON (target_orc.wh_id = al_orc.wh_id
			AND target_orc.order_number = al_orc.order_number
			AND target_orc.header_footer = al_orc.header_footer
			AND target_orc.comment_type = al_orc.comment_type
			AND target_orc.sequence = al_orc.comment_sequence)
		WHEN NOT MATCHED
			THEN
				INSERT
					(order_id,
					wh_id,
					order_number,
					header_footer,
					comment_type,
					sequence,
					comment_date,
					comment_text
					)
				VALUES
					(
					al_orc.order_id,
					al_orc.wh_id,
					al_orc.order_number,
					al_orc.header_footer,
					al_orc.comment_type,
					al_orc.comment_sequence,
					al_orc.comment_date,
					al_orc.comment_text)
		WHEN MATCHED THEN
			UPDATE
				SET
					comment_date = al_orc.comment_date,
					comment_text = al_orc.comment_text;
	END TRY
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO MERGE_COMMENTS;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while merging t_order_comment and t_al_order_comment.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_COMMENT;
	END CATCH

-------------------------------------------------
  --Fix al host order detail comment order number
    --this allows simple join to t_item_master downstream instead of OR
-------------------------------------------------
  -- Set transaction retry count
  SET @v_nRetryCount = 3;

-- update t_al_host_order_detail_comment.order_number where t_al_host_order_detail_comment.order_number is NULL or does not exists in t_order (3PL).
-- This is used later during merge to easily join across order_number and improve performance
FIXORNUM_DETCOM:
BEGIN TRY
  UPDATE hordc
     SET order_number = orm.order_number
    FROM t_al_host_order_detail_comment hordc
   INNER JOIN  t_order orm with (NOLOCK)
      ON orm.wh_id = hordc.wh_id
     AND orm.order_number <> ISNULL(hordc.order_number, '')
     AND orm.display_order_number = hordc.display_order_number
     AND orm.client_code = ISNULL(hordc.client_code, hordc.wh_id)
   WHERE hordc.host_group_id = @in_vchHostGroupID;

END TRY
    --Check for errors
BEGIN CATCH
    SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
    IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
      BEGIN
        SET @v_nRetryCount = @v_nRetryCount - 1;
        GOTO FIXORNUM_DETCOM;
      END;

    SET @v_vchCode = ERROR_NUMBER();
    SET @v_vchMsg = N'A SQL error occured while fix t_al_host_order_detail comment order number.';
    SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
    GOTO ERROR_DETAIL;
END CATCH

-------------------------------------------------
	--Data Scrubbing t_al_host_order_detail_comment
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

SCRUB_DETAIL_COMMENT:
	BEGIN TRY
		UPDATE
			al_ordc
		SET
			al_ordc.error_msg =
			(CASE
				WHEN NOT EXISTS (SELECT 1 FROM t_whse whse WHERE whse.wh_id = al_ordc.wh_id)
				THEN @c_vchInvWhId
				ELSE ''
			END)
			+
			(CASE
				WHEN (ISNULL(al_ordc.order_number, '-1') = '-1' AND ISNULL(al_ordc.display_order_number, '-1') = '-1')
				THEN @c_vchInvOrderNumber
				ELSE ''
			END)
			+
			(CASE
				WHEN (al_ordc.processing_code <> N'New' AND al_ordc.processing_code <> N'Update' AND al_ordc.processing_code <> N'Delete')
				THEN @c_vchInvORMProcCode
				ELSE ''
			END)
			+
			(CASE
				WHEN EXISTS (SELECT 1
								FROM (SELECT al_ord.host_order_master_id, al_ordc.host_order_detail_comment_id, al_ordc.host_order_detail_id, al_ordc.comment_type, al_ordc.comment_sequence, COUNT(0) AS b
										FROM t_al_host_order_detail al_ord WITH(NOLOCK)
										INNER JOIN t_al_host_order_detail_comment al_ordc WITH(NOLOCK)
											ON al_ord.host_order_detail_id = al_ordc.host_order_detail_id
										GROUP BY al_ord.host_order_master_id,al_ordc.host_order_detail_comment_id, al_ordc.host_order_detail_id, al_ordc.comment_type, al_ordc.comment_sequence) a
								WHERE a.b > 1
								AND al_ordc.host_order_detail_comment_id = a.host_order_detail_comment_id)
				THEN @c_vchDupOrderDetailComment
				ELSE ''
			END)
			+
			(CASE
				WHEN NOT EXISTS (SELECT 1
		                         FROM t_order orm WITH(NOLOCK)
		                         WHERE orm.wh_id = al_ordc.wh_id
		                         AND al_ordc.order_number = orm.order_number)
				THEN @c_vchParentRecMissing
				ELSE ''
			END)

								+
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK) --2024-08-29    v1.1      RB  	HJPDD-8708 Added to not run this validation on work orders
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_ordc.wh_id
                                                    AND orm.order_number = al_ordc.order_number
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status <> 'U')
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  <> 'Work Orders'
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+
								--2024-08-29    v1.1      RB  	HJPDD-8708 Added for work order validation
								--v2.0 Exclude STAGED and DEBOX WIP statuses from picked_quantity validation
								(CASE
									WHEN EXISTS (SELECT 1
                                                   FROM t_pick_detail pkd WITH(NOLOCK)
                                                   JOIN t_work_q wkq WITH(NOLOCK)
                                                     ON wkq.work_q_id = pkd.work_q_id
                                                    AND wkq.wh_id = pkd.wh_id
                                                   JOIN t_order orm WITH(NOLOCK)
                                                     ON pkd.order_number = orm.order_number
                                                    AND pkd.wh_id = orm.wh_id
													JOIN t_lookup lk WITH (NOLOCK)
													ON lk.lookup_id = orm.type_id
                                                  WHERE orm.wh_id = al_ordc.wh_id
                                                    AND orm.order_number = al_ordc.order_number
													AND NOT EXISTS (SELECT 1 FROM #tmp_canceled_orders tco WHERE tco.wh_id = al_ordc.wh_id AND tco.order_number = al_ordc.order_number) --v2.5
                                                    AND ( pkd.picked_quantity <> 0
                                                       OR wkq.work_status  IN ( 'A','C'))
													   --OR wkq.work_status <> 'H'
													AND lk.source = 't_order'
													AND lk.lookup_type = 'TYPE'
													AND lk.description  = 'Work Orders'
													AND EXISTS (
													    SELECT 1
													    FROM #tmp_wo_status ws
													    WHERE ws.wh_id = orm.wh_id
													      AND ws.order_number = orm.order_number
													      AND ws.wo_status NOT IN ('STAGED','DEBOX WIP')
														) --v2.0 Exclude STAGED and DEBOX WIP
													)
									-- THEN @c_vchOrderBeingPicked v1.4
									THEN @c_vchWorkOrderBeingPicked
									ELSE ''
								END)
								+
			(CASE
				WHEN (ISNULL(al_ordc.line_number, '-1') = '-1')
					THEN @c_vchLineNumberMissing
				WHEN NOT EXISTS (SELECT 1
				                 FROM t_order_detail ord WITH(NOLOCK)
				                 JOIN t_order ordm WITH(NOLOCK)
				                 	ON ord.wh_id = ordm.wh_id
				                 	AND ordm.order_number = ord.order_number
				                 WHERE ord.wh_id = al_ordc.wh_id
				                 AND al_ordc.order_number = ordm.order_number
				                 AND ord.line_number = al_ordc.line_number)
					THEN @c_vchInvalidLineNumber
				ELSE ''
			END)
			+
			(CASE
				WHEN (ISNULL(al_ordc.comment_text, '-1') = '-1')
				THEN @c_vchMissingComment
				ELSE ''
			END)
			+
			(CASE
				WHEN (al_ordc.client_code IS NOT NULL AND NOT EXISTS (SELECT 1
								FROM t_client cl WITH(NOLOCK)
									WHERE cl.wh_id = al_ordc.wh_id
										AND cl.client_code = al_ordc.client_code
								)
						)
				THEN @c_vchInvalidClientCode
				ELSE ''
			END),
			import_status = N'I'
		FROM
			t_al_host_order_detail_comment al_ordc
		WHERE
			al_ordc.host_group_id = @in_vchHostGroupID;
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SCRUB_DETAIL_COMMENT;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while validating t_al_host_order_comment data.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DTLCOMMENT;
	END CATCH

	-- Set transaction retry count
	SET @v_nRetryCount = 3;

SET_ERROR_DETAIL_COMMENT:
	BEGIN TRY
		UPDATE
			t_al_host_order_detail_comment
		SET
			import_status = N'E'
		WHERE
			host_group_id = @in_vchHostGroupID
			AND import_status = N'I'
			AND ISNULL(error_msg,'') <> ''
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO SET_ERROR_DETAIL_COMMENT;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_detail import_status column.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DTLCOMMENT;
	END CATCH


-------------------------------------------------
	--Log error for failed rows
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

DETAIL_COMMENT_LOGSEND:
	BEGIN TRY

		-- insert any errors that occured on current group into a variable table to be used in sending to t_log_send
		INSERT INTO @t_ErrorMsg (host_order_id, error_msg)
		SELECT host_order_detail_comment_id, error_msg
		FROM t_al_host_order_detail_comment WITH (NOLOCK)
		WHERE host_group_id = @in_vchHostGroupID
		AND import_status = N'E';

		SET @v_nErrCount = @@ROWCOUNT;
		SET @v_nCount = 1;

		WHILE @v_nCount <= @v_nErrCount
			BEGIN

				SELECT TOP 1 @v_nHostOrderID = host_order_id, @v_vchErrMsg = error_msg
				FROM @t_ErrorMsg;

				SET @v_vchErrMsg =  N'Process: Import Outbound Order. Errors occured importing for t_al_host_order_detail_comment: ' + @v_vchErrMsg + '. ';
				EXEC usp_log_message NULL, NULL, NULL, 2,  @v_vchErrMsg, 1;

				DELETE FROM @t_ErrorMsg
				WHERE host_order_id = @v_nHostOrderID;

				SET @v_nCount = @v_nCount + 1;
			END
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO DETAIL_COMMENT_LOGSEND;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_detail_comment records to t_logsend.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DTLCOMMENT;
	END CATCH

	-- Set transaction retry count
	SET @v_nRetryCount = 3;

DETAIL_COMMENT_EXCEPTION:
	BEGIN TRY
		INSERT INTO
			t_exception_log (tran_type, exception_date, wh_id, description, error_message)
		SELECT
			N'IMPOR', GETDATE(), wh_id, N'Scrubbing rules caught erros for t_al_host_order_detail_comment', N'Process: Import Outbound Order. ' + error_msg + '. '
		FROM
			t_al_host_order_detail_comment WITH (NOLOCK)
		WHERE
			host_group_id = @in_vchHostGroupID
			AND import_status = N'E'
			AND ISNULL(error_msg,'') <> '';
	END TRY
    --Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO DETAIL_COMMENT_EXCEPTION;
			END

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while logging t_al_host_order_detail_comment records to t_exception_log.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DTLCOMMENT;
	END CATCH

-------------------------------------------------
	--Merge order detail comment records
-------------------------------------------------
	-- Set transaction retry count
	SET @v_nRetryCount = 3;

MERGE_DETAIL_COMMENT:
	BEGIN TRY
		MERGE
		INTO t_order_detail_comment target_ordc
		USING
		(
		SELECT
			od.order_detail_id,
			al_ordc.wh_id,
			--Order number
			CASE
				WHEN al_ordc.order_number IS NOT NULL THEN al_ordc.order_number
				-- order exists lookup value
				WHEN (SELECT N'1' FROM t_order o
						WHERE  o.wh_id = al_ordc.wh_id
						AND  (o.display_order_number = al_ordc.display_order_number and o.client_code = ISNULL(al_ordc.client_code,al_ordc.wh_id))) = '1'
					THEN (SELECT o.order_number FROM t_order o
						WHERE o.wh_id = al_ordc.wh_id
							AND (o.display_order_number = al_ordc.display_order_number and o.client_code = ISNULL(al_ordc.client_code,al_ordc.wh_id)))
			END AS order_number,
			al_ordc.display_order_number,
			ISNULL(al_ordc.comment_type, N'W') AS comment_type,
			al_ordc.line_number,
			od.item_number,
			ISNULL(al_ordc.comment_sequence, 0) AS comment_sequence,
			ISNULL(al_ordc.comment_date, GETDATE()) AS comment_date,
			al_ordc.comment_text
		FROM
			t_al_host_order_detail_comment al_ordc WITH(NOLOCK)
		INNER JOIN t_order ord WITH(NOLOCK)
			ON ord.wh_id = al_ordc.wh_id
      		AND ord.order_number = al_ordc.order_number
		INNER JOIN t_order_detail od WITH(NOLOCK)
			ON ord.wh_id = od.wh_id
			AND ord.order_number = od.order_number
			AND al_ordc.line_number  = od.line_number
		WHERE al_ordc.host_group_id = @in_vchHostGroupID
			AND UPPER(al_ordc.processing_code) <> N'DELETE'
			AND al_ordc.import_status = N'I'
		GROUP BY od.order_detail_id, al_ordc.wh_id,
			al_ordc.order_number,
			al_ordc.display_order_number,
			al_ordc.client_code,
			al_ordc.comment_type,
			al_ordc.line_number,
			od.item_number,
			al_ordc.comment_sequence,
			al_ordc.comment_date,
			al_ordc.comment_text
		) al_ordc
			  ON (target_ordc.wh_id = al_ordc.wh_id
			 AND target_ordc.order_number = al_ordc.order_number
			 AND target_ordc.comment_type = al_ordc.comment_type
			 AND target_ordc.line_number = al_ordc.line_number
			 AND target_ordc.sequence = al_ordc.comment_sequence)
		WHEN NOT MATCHED
			THEN
				INSERT
					(order_detail_id,
					wh_id,
					order_number,
					comment_type,
					line_number,
					item_number,
					sequence,
					comment_date,
					comment_text)
				VALUES
					(
					al_ordc.order_detail_id,
					al_ordc.wh_id,
					al_ordc.order_number,
					al_ordc.comment_type,
					al_ordc.line_number,
					al_ordc.item_number,
					al_ordc.comment_sequence,
					al_ordc.comment_date,
					al_ordc.comment_text
					)
		WHEN MATCHED THEN
			UPDATE
				SET
					comment_date = al_ordc.comment_date,
					comment_text = al_ordc.comment_text;
	END TRY
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				GOTO MERGE_DETAIL_COMMENT;
			END;

		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while merging t_order_detail_comment and t_al_order_detail_comment.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_DTLCOMMENT;
	END CATCH


---------------------------------------------------------------------------------------------------
--		If WA Adapter for Schedule is installed, insert outbound orders into schedule table for processing
---------------------------------------------------------------------------------------------------
		IF (SELECT --WA Adapter for Schedule is installed and set up to auto-request appointments for Orders's
				COUNT(1)
			FROM
				t_control WITH(NOLOCK)
			WHERE control_type = N'HJSCHDL_ORDER_REQ'
			AND next_value = 2) > 0

		BEGIN
			-- Set transaction retry count
			SET @v_nRetryCount = 3;

			SCHEDULE:
	        -------------------------------------------------------------------------------------------
	        -- Insert t_schl_Fulfillment Records
	        -------------------------------------------------------------------------------------------
	        BEGIN TRY
				INSERT INTO t_schdl_fulfillment (
		            order_type,
		            document_id,
		            wh_id,
		            action,
		            status,
		            allow_partial_shipment,
		            freight_terms,
		            type_id,
		            pre_paid,
		            rush,
		            order_status)
				SELECT
					vlkp.type,
					ISNULL(al_orm.order_number, al_orm.display_order_number),
					al_orm.wh_id,
					al_orm.processing_code,
					N'N',
					ISNULL(al_orm.partial_order_flag, N'N'),
					al_orm.freight_terms,
					vlkp.type_id,
					al_orm.pre_paid,
					al_orm.rush,
					N'N'
				FROM t_al_host_order_master al_orm WITH (NOLOCK)
				LEFT OUTER JOIN v_type vlkp WITH(NOLOCK)
					ON UPPER(al_orm.order_type) = UPPER(vlkp.type)
					AND UPPER(vlkp.source) = UPPER(N't_order')
					AND vlkp.locale_id = N'1033' -- US English Locale only supported.
				WHERE al_orm.host_group_id = @in_vchHostGroupID
					AND al_orm.import_status = N'I';
	        END TRY

	        BEGIN CATCH
				SET @v_nSysErrorNum = ERROR_NUMBER();
		        -- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
				IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
					BEGIN
						SET @v_nRetryCount = @v_nRetryCount - 1;
						GOTO SCHEDULE;
					END;

				SET @v_vchCode = ERROR_NUMBER();
				SET @v_vchMsg = N'A SQL error occured while inserting into t_schdl_fulfillment.';
				SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
				GOTO ERROR_HANDLER;
			END CATCH

	        -------------------------------------------------------------------------------------------
	        -- Insert t_schdl_fulfillment_party Records
	        -------------------------------------------------------------------------------------------
	        BEGIN TRY
				INSERT INTO t_schdl_fulfillment_party (
		            order_type,
		            document_id,
		            party_type,
		            wh_id,
		            status,
		            party_code,
		            name,
		            attention,
		            address_1,
		            address_2,
		            city,
		            state,
		            postal_code,
		            country)
				SELECT
					vlkp.type,
					ISNULL(al_orm.order_number, al_orm.display_order_number),
					CASE WHEN dbo.usf_carrier_id(al_orm.carrier) IS NULL THEN NULL ELSE N'Carrier' END,
					al_orm.wh_id,
					N'N',
					car.carrier_code,
					car.carrier_name,
					NULL,
					car.address1,
					car.address2,
					car.city,
					car.state,
					car.zip,
					car.country_code
				FROM t_al_host_order_master al_orm WITH (NOLOCK)
				LEFT OUTER JOIN v_type vlkp WITH(NOLOCK)
					ON UPPER(al_orm.order_type) = UPPER(vlkp.type)
					AND UPPER(vlkp.source) = UPPER(N't_order')
					AND vlkp.locale_id = N'1033' -- US English Locale only supported.
				LEFT OUTER JOIN t_carrier car WITH (NOLOCK)
					ON dbo.usf_carrier_id(al_orm.carrier) = car.carrier_id
				WHERE al_orm.host_group_id = @in_vchHostGroupID
					AND al_orm.import_status = N'I';
		    END TRY

		    BEGIN CATCH
				SET @v_nSysErrorNum = ERROR_NUMBER();
				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
				IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
					BEGIN
						SET @v_nRetryCount = @v_nRetryCount - 1;
						GOTO SCHEDULE;
					END

				SET @v_vchCode = ERROR_LINE();
				SET @v_vchMsg = N'A SQL error occured while inserting into t_schdl_fulfillment_party.';
				SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
				GOTO ERROR_HANDLER;
			END CATCH
		END
---------------------------------------------------------------------------------------------------
--		End WA Adapter for Schedule
---------------------------------------------------------------------------------------------------


	--Start transaction
	TRAN_SAVEPOINT:
	SET @v_nTranCount = @@TRANCOUNT;

	IF @v_nTranCount = 0
		BEGIN TRANSACTION;
	ELSE
		SAVE TRANSACTION savepoint;

	-- Set XACT_ABORT ON if the Transaction is called from teh Stored Procedure.
	-- When SET XACT_ABORT is ON, if a Transact-SQL statement raises a run-time.
	-- error, the entire transaction is terminated and rolled back
	SET XACT_ABORT ON;

	-------------------------------------------obtaining of the data-----------------------------
	--Process Orders where Processing Code is either DELETE or UPDATE.

	BEGIN
		BEGIN TRY
			DELETE FROM #tmp_missing_order;
		END TRY

		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in #tmp_missing_order.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		BEGIN TRY;
				WITH CTE (wh_id, client_code, order_number, display_order_number, row_num)
				AS
				(
				SELECT ex.wh_id,
					ex.client_code,
					ex.order_number,
					ex.display_order_number, ROW_NUMBER() OVER(PARTITION BY ex.wh_id,
																			ex.client_code,
																			ex.order_number,
																			ex.display_order_number ORDER BY ex.wh_id,
																											ex.client_code,
																											ex.order_number,
																											ex.display_order_number) row_num
				FROM
					(
					SELECT
						hom.wh_id,
						ISNULL(hom.client_code, hom.wh_id) AS client_code,
						--Order number
						CASE
							WHEN hom.order_number IS NOT NULL THEN hom.order_number
							-- order exists lookup value
							WHEN (SELECT N'1' FROM t_order o
									WHERE  o.wh_id = hom.wh_id
									AND  (o.display_order_number = hom.display_order_number and o.client_code = ISNULL(hom.client_code,hom.wh_id))) = '1'
								THEN (SELECT o.order_number FROM t_order o
									WHERE o.wh_id = hom.wh_id
										AND (o.display_order_number = hom.display_order_number and o.client_code = ISNULL(hom.client_code,hom.wh_id)))
						END AS order_number,
						hom.display_order_number
					FROM
						t_al_host_order_master hom WITH(NOLOCK)
					WHERE
						hom.host_group_id = @in_vchHostGroupID
						AND hom.import_status = N'I'
						AND UPPER(hom.processing_code) IN (UPPER(N'New'),UPPER(N'Update'),UPPER(N'Delete'))
				UNION
					SELECT
						homd.wh_id,
						ISNULL(homd.client_code, homd.wh_id) AS client_code,
						--Order number
						CASE
							WHEN homd.order_number IS NOT NULL THEN homd.order_number
							-- order exists lookup value
							WHEN (SELECT N'1' FROM t_order o
									WHERE  o.wh_id = homd.wh_id
									AND  (o.display_order_number = homd.display_order_number and o.client_code = ISNULL(homd.client_code,homd.wh_id))) = '1'
								THEN (SELECT o.order_number FROM t_order o
									WHERE o.wh_id = homd.wh_id
										AND (o.display_order_number = homd.display_order_number and o.client_code = ISNULL(homd.client_code,homd.wh_id)))
						END AS order_number,
						homd.display_order_number
					FROM
						t_al_host_order_detail homd WITH(NOLOCK)
					WHERE
						homd.host_group_id = @in_vchHostGroupID
						AND homd.import_status = N'I'
						AND UPPER(homd.processing_code) IN (UPPER(N'New'),UPPER(N'Update'),UPPER(N'Delete'))
					) ex
					)
					INSERT INTO #tmp_missing_order (wh_id, client_code, order_number, display_order_number)
					SELECT wh_id, client_code, order_number, display_order_number
					FROM
						CTE
					WHERE row_num = 1
						AND EXISTS (
										SELECT 1
										FROM #tmp_wo_status ws
										WHERE ws.wh_id = wh_id
										  AND ws.order_number = order_number
										  AND ws.wo_status NOT IN ('STAGED','DEBOX WIP')
									) --v2.0 Exclude STAGED and DEBOX WIP


				SET @v_nSysRowCount = @@ROWCOUNT;
		END TRY

		BEGIN CATCH
			SET @v_nSysRowCount = @@ROWCOUNT;
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END


			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while inserting records into #tmp_missing_order.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH
	END

	--Check to see if any rows were inserted.
	IF @v_nSysRowCount > 0
	BEGIN
		--If AFO is installed and contained orders or order details that need to be updated
		--or deleted, update all AFO tables to reflect changes.
		-- Wave Planning set when next_value for 'AFA_INSTALLED' is set to 1, 2, or 4.
		IF (SELECT COUNT(1)
		    FROM t_whse_control whse WITH (NOLOCK)
			INNER JOIN #tmp_missing_order orm WITH (NOLOCK)
			ON orm.wh_id = whse.wh_id
			WHERE control_type = 'AFA_INSTALLED'
			AND next_value IN (1, 2, 4)) > 0
		BEGIN
			SET @v_vchReleaseSprocName = N'usp_reconcile_afo_wave';
			EXECUTE @v_nReturn = @v_vchReleaseSprocName
				 @in_HostGroupID = @in_vchHostGroupID,
				 @out_vchMessage = @out_vchMessage OUTPUT

			-- ERROR check the called sproc's results.
			IF @v_nReturn <> 0 -- A zero means success.
			BEGIN
				SET @v_nSysErrorNum = 0;
				SET @v_nTranCount = @@TRANCOUNT;
				SET @v_nXstate = XACT_STATE();

				IF @v_nXstate = -1
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount = 0
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount > 0
					ROLLBACK TRANSACTION savepoint;

					-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
				IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
					BEGIN
						SET @v_nRetryCount = @v_nRetryCount - 1;
						SET XACT_ABORT OFF;
						GOTO TRAN_SAVEPOINT;
					END

				SET @v_vchCode = ERROR_NUMBER();
				SET @v_vchMsg = N'An error occurred in stored procedure usp_reconcile_afo_wave with a return code of ' +
					ISNULL(CONVERT(VARCHAR(30),@v_nReturn),N'(NULL)') + N'.';
				GOTO ERROR_MASTER;
			END;
		END

        --If AFO is installed and contained orders or order details that need to be updated
		--or deleted, update all AFO tables to reflect changes.
		-- Load Planning set when next_value for 'AFA_INSTALLED' is set to 2, 3, or 5.
		IF (SELECT COUNT(1)
		    FROM t_whse_control whse WITH (NOLOCK)
			INNER JOIN #tmp_missing_order orm WITH (NOLOCK)
			ON orm.wh_id = whse.wh_id
			WHERE control_type = 'AFA_INSTALLED'
			AND next_value IN (2, 3, 5)) > 0
		BEGIN
			SET @v_vchReleaseSprocName = N'usp_reconcile_afa_load'
			EXECUTE @v_nReturn = @v_vchReleaseSprocName
					@in_HostGroupID = @in_vchHostGroupID,
					@out_vchCode = @out_vchCode OUTPUT,
					@out_vchMsg = @out_vchMsg OUTPUT

			-- ERROR check the called sproc's results.
			IF @v_nReturn <> 0 -- A zero means success.
			BEGIN
				SET @v_nSysErrorNum = 0;
				SET @v_nTranCount = @@TRANCOUNT;
				SET @v_nXstate = XACT_STATE();

				IF @v_nXstate = -1
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount = 0
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount > 0
					ROLLBACK TRANSACTION savepoint;

					-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
				IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
					BEGIN
						SET @v_nRetryCount = @v_nRetryCount - 1;
						SET XACT_ABORT OFF;
						GOTO TRAN_SAVEPOINT;
					END

				SET @v_vchCode = ERROR_NUMBER();
				SET @v_vchMsg = N'An error occurred in stored procedure usp_reconcile_afa_load with a return code of ' +
					ISNULL(CONVERT(VARCHAR(30),@v_nReturn),N'(NULL)') + N'.';
				GOTO ERROR_MASTER;
			END;
		END

		--Removing all the work q's for orders that have a been released already.
		BEGIN TRY
			DELETE
				wkq
			FROM
				t_work_q wkq
			WHERE EXISTS (SELECT 1
							FROM
								#tmp_missing_order tmp --Order that had update ord delete.
							WHERE
								wkq.pick_ref_number = tmp.order_number
								AND wkq.wh_id = tmp.wh_id
								AND wkq.work_type IN (N'10',N'11',N'12'))
				OR EXISTS (SELECT 1
							FROM
								t_pick_detail pkd
							JOIN #tmp_missing_order tmp2 --Order that had update ord delete.
								ON pkd.wh_id = tmp2.wh_id
								AND pkd.order_number = tmp2.order_number
							WHERE pkd.work_q_id = wkq.work_q_id
								AND pkd.wh_id = wkq.wh_id
								AND wkq.work_type IN (N'02',N'03',N'04',N'15',N'31')
							);
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_work_q for the orders that have been released.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		--Delete WKQ dependency records
		BEGIN TRY
			DELETE
				wqd
			FROM
				t_work_q_dependency wqd
			WHERE NOT EXISTS
							(SELECT 1
							FROM
								t_work_q WITH(NOLOCK)
							JOIN
								#tmp_missing_order tmo WITH(NOLOCK)
									ON t_work_q.wh_id = tmo.wh_id
							WHERE
								wqd.parent_work_q_id = t_work_q.work_q_id
								AND wqd.wh_id = t_work_q.wh_id) --Warehouses within the group id
						OR NOT EXISTS
								(SELECT 1
								FROM
									t_work_q WITH(NOLOCK)
								JOIN
									#tmp_missing_order tmo WITH(NOLOCK)
									ON t_work_q.wh_id = tmo.wh_id
								WHERE
									wqd.dependent_work_q_id = t_work_q.work_q_id
									AND wqd.wh_id = t_work_q.wh_id); --Warehouses within the group id;
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_work_q_dependency.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		--Delete label for details
		BEGIN TRY
			DELETE t_label
			WHERE EXISTS (  SELECT 1
							FROM
								t_pick_detail pkd WITH(NOLOCK)
							JOIN
								#tmp_missing_order tmo WITH(NOLOCK)
								ON pkd.order_number = tmo.order_number
								AND pkd.wh_id        = tmo.wh_id
							JOIN t_allocation alo
								ON pkd.pick_id = alo.pick_id
							WHERE
								alo.allocation_id      = t_label.allocation_id
								);
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_label.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		--Delete pick details
		BEGIN TRY
			DELETE
				pkd
			FROM
				t_pick_detail pkd
			WHERE EXISTS (SELECT 1
						FROM
							#tmp_missing_order tmo WITH(NOLOCK)
						WHERE
							tmo.order_number = pkd.order_number
							AND tmo.wh_id = pkd.wh_id
						 );
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_pick_detail.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH


		--Update order status to N
		BEGIN TRY
			UPDATE
				t_order
			SET
				status = N'N'
			WHERE EXISTS  (SELECT 1
							FROM
								#tmp_missing_order tmo
							WHERE
								tmo.order_number = t_order.order_number
								AND tmo.wh_id = t_order.wh_id
							);
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while updating new records in t_order.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

	END--

--------------------------------------------------------------
		-- Delete order master records and all children.
--------------------------------------------------------------
	IF EXISTS (SELECT
					1
			   FROM t_order orm WITH (NOLOCK)
               INNER JOIN t_al_host_order_master hom WITH (NOLOCK)
			   	   ON orm.wh_id = hom.wh_id
                   AND orm.order_number = hom.order_number
               WHERE UPPER(hom.processing_code) = UPPER(N'Delete')
                   AND hom.host_group_id = @in_vchHostGroupID
                   AND hom.import_status = N'I'
				)
	BEGIN
		--Delete order detail comments
		BEGIN TRY
			DELETE odc
			FROM
				t_order_detail_comment odc
			WHERE EXISTS (SELECT 1
						  FROM t_al_host_order_master orm WITH(NOLOCK)
					 	  INNER JOIN t_order orm2 WITH (NOLOCK)
					      	ON orm.wh_id = orm2.wh_id
                          	AND orm2.order_number = orm.order_number
			              WHERE odc.wh_id = orm2.wh_id
			                AND odc.order_number = orm2.order_number
			                AND UPPER(orm.processing_code) = UPPER(N'Delete')
			                AND orm.host_group_id = @in_vchHostGroupID
			                AND orm.import_status = N'I'
						);
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_order_detail_comment.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		--Delete order detail
		BEGIN TRY
			DELETE ord
			FROM
				t_order_detail ord
			WHERE EXISTS (SELECT 1
	                      FROM t_al_host_order_master orm WITH(NOLOCK)
						  INNER JOIN t_order orm2 WITH(NOLOCK)
						     ON orm.wh_id = orm2.wh_id
	                         AND orm2.order_number = orm.order_number
			              WHERE orm2.order_number = ord.order_number
			                 AND orm2.wh_id        = ord.wh_id
			                 AND UPPER(orm.processing_code) = UPPER(N'Delete')
			                 AND orm.host_group_id = @in_vchHostGroupID
			                 AND orm.import_status = N'I'
						);
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_order_detail.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		--Delete order comments
		BEGIN TRY
			DELETE
				orc
			FROM
				t_order_comment orc
			WHERE EXISTS (SELECT 1
                       	  FROM t_al_host_order_master orm WITH (NOLOCK)
					  	  INNER JOIN t_order orm2 WITH(NOLOCK)
					      	 ON orm.wh_id = orm2.wh_id
                          	 AND orm2.order_number = orm.order_number
				          WHERE orm2.order_number = orc.order_number
				             AND orm2.wh_id        = orc.wh_id
				             AND UPPER(orm.processing_code) = UPPER(N'Delete')
				             AND orm.host_group_id = @in_vchHostGroupID
				             AND orm.import_status = N'I'
						);
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_order_comment.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		--Delete order
		BEGIN TRY

		SELECT @v_vchOrder_number = MAX(orm.order_number) , @v_vchWh_id = MAX(orm.wh_id)
		                  FROM t_al_host_order_master orm WITH(NOLOCK)
		              	  WHERE UPPER(orm.processing_code) = UPPER(N'Delete')
			                 AND orm.host_group_id = @in_vchHostGroupID
			                 AND orm.import_status = N'I'

		--Send the WO Status to Kafka
		EXEC [usp_wo_export_status]
			@in_wh_id			= @v_vchWh_id
			,@in_wo_number		= @v_vchOrder_number
			,@in_status			= 'Canceled'
			,@in_user_id		= 'SYSAUTO'

			DELETE
				o
			FROM
				t_order o
			WHERE EXISTS (SELECT 1
		                  FROM t_al_host_order_master orm WITH(NOLOCK)
						  INNER JOIN t_order orm2 WITH(NOLOCK)
		                     ON orm.wh_id = orm2.wh_id
		                     AND orm2.order_number = orm.order_number
		              	  WHERE orm2.order_number = o.order_number
			                 AND orm2.wh_id = o.wh_id
			                 AND UPPER(orm.processing_code) = UPPER(N'Delete')
			                 AND orm.host_group_id = @in_vchHostGroupID
			                 AND orm.import_status = N'I'
						);

		SET @v_vchWh_id = NULL
		SET @v_vchOrder_number = NULL

		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_order.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH
	END

	-- Delete order comments.(Project Axapta)
	IF EXISTS (SELECT 1
               FROM t_order_comment orc WITH(NOLOCK)
			   INNER JOIN t_order orm2 WITH(NOLOCK)
                 ON orc.wh_id = orm2.wh_id
                 AND orc.order_number  = orm2.order_number
               INNER JOIN t_al_host_order_comment hoc WITH(NOLOCK)
                 ON hoc.wh_id = orm2.wh_id
                 AND orm2.order_number = hoc.order_number
                 AND orc.header_footer = hoc.header_footer
                 AND orc.sequence = hoc.comment_sequence
		       WHERE UPPER(hoc.processing_code) = UPPER(N'Delete')
		         AND hoc.host_group_id = @in_vchHostGroupID
		         AND hoc.import_status = N'I'
				)
	BEGIN
		--delete this comments of the order
		BEGIN TRY
			DELETE orc
	        FROM t_order_comment orc WITH(NOLOCK)
	        INNER JOIN t_order orm2 WITH(NOLOCK)
	        	ON orc.wh_id = orm2.wh_id
	        	AND orc.order_number  = orm2.order_number
	        INNER JOIN t_al_host_order_comment hoc WITH(NOLOCK)
	        	ON hoc.wh_id = orm2.wh_id
	        	AND orm2.order_number = hoc.order_number
	        	AND orc.header_footer = hoc.header_footer
	        	AND orc.sequence = hoc.comment_sequence
	        WHERE UPPER(hoc.processing_code) = UPPER(N'Delete')
	        	AND hoc.host_group_id = @in_vchHostGroupID
	        	AND hoc.import_status = N'I';
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_order_comment.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH
	END

	-- Delete order detail.(Project Axapta)
	IF EXISTS (SELECT DISTINCT ord.order_number
               FROM t_order_detail ord WITH(NOLOCK),
			        t_al_host_order_detail hod WITH(NOLOCK),
			        t_order orm2 WITH(NOLOCK),
			        t_item_master itm WITH(NOLOCK)
		       WHERE hod.wh_id        = orm2.wh_id
	             AND orm2.order_number = hod.order_number
	             AND ord.wh_id          = orm2.wh_id
	             AND ord.order_number = orm2.order_number
	          	AND itm.item_number = hod.item_number
	          	AND itm.item_number = ord.item_number
	          	AND itm.wh_id = ord.wh_id
	          	AND ord.line_number = hod.line_number
	          	AND UPPER(hod.processing_code) = UPPER(N'Delete')
	          	AND hod.host_group_id = @in_vchHostGroupID
	          	AND hod.import_status = N'I'
				)
	BEGIN
		BEGIN TRY
			DELETE
				ordc
			FROM
				t_order_detail_comment ordc
			WHERE EXISTS (SELECT 1
			              FROM
			                t_order_detail ord WITH(NOLOCK),
			                t_al_host_order_detail hod WITH(NOLOCK),
			                t_order orm2 WITH(NOLOCK),
			                t_item_master itm WITH(NOLOCK)
			              WHERE hod.wh_id        = orm2.wh_id
			                AND orm2.order_number = hod.order_number
			                AND ord.wh_id          = orm2.wh_id
			                AND ord.order_number = orm2.order_number
			                AND itm.item_number = hod.item_number
			                AND itm.item_number = ord.item_number
			                AND itm.wh_id = ord.wh_id
			                AND ord.line_number = hod.line_number
			                AND UPPER(hod.processing_code) = UPPER(N'Delete')
			                AND hod.host_group_id = @in_vchHostGroupID
			                AND hod.import_status = N'I'
			                AND ord.order_detail_id = ordc.order_detail_id
						);
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_order_detail_comment.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH


		BEGIN TRY
			DELETE
				ord2
			FROM
				t_order_detail ord2
			WHERE EXISTS (SELECT 1
			              FROM
			                t_order_detail ord WITH(NOLOCK),
			                t_al_host_order_detail hod WITH(NOLOCK),
			                t_order orm2 WITH(NOLOCK),
			                t_item_master itm WITH(NOLOCK)
			              WHERE hod.wh_id        = orm2.wh_id
			                AND orm2.order_number = hod.order_number
			                AND ord.wh_id          = orm2.wh_id
			                AND ord.order_number = orm2.order_number
			                AND itm.item_number = hod.item_number
			                AND itm.item_number = ord.item_number
			                AND itm.wh_id = ord.wh_id
			                AND ord.line_number = hod.line_number
			                AND UPPER(hod.processing_code) = UPPER(N'Delete')
			                AND hod.host_group_id = @in_vchHostGroupID
			                AND hod.import_status = N'I'
			                AND ord.order_detail_id = ord2.order_detail_id
						);

			SET @v_nSysRowCount = @@ROWCOUNT;
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_nSysErrorNum = ERROR_NUMBER();
			SET @v_nTranCount = @@TRANCOUNT;
			SET @v_nXstate = XACT_STATE();

			IF @v_nXstate = -1
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount = 0
				ROLLBACK;
			IF @v_nXstate = 1 AND @v_nTranCount > 0
				ROLLBACK TRANSACTION savepoint;

				-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
			IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
				BEGIN
					SET @v_nRetryCount = @v_nRetryCount - 1;
					SET XACT_ABORT OFF;
					GOTO TRAN_SAVEPOINT;
				END

			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while deleting records in t_order_detail.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_MASTER;
		END CATCH

		--RDS - This is done above with #tmp_missing_order logic
		/*
		--delete this detail of the t_pick_detail table
		IF @v_nSysRowCount > 0
		BEGIN
			BEGIN TRY
				DELETE FROM t_pick_detail
				WHERE pick_id IN (SELECT pkd.pick_id
									FROM t_pick_detail pkd WITH(NOLOCK),
											t_al_host_order_detail hod WITH(NOLOCK)
									WHERE pkd.wh_id = hod.wh_id
										AND pkd.order_number = hod.order_number
										AND pkd.item_number = hod.item_number
										AND pkd.line_number = hod.line_number
										AND ISNULL(pkd.stored_attribute_id,-1)=ISNULL(hod.stored_attribute_id,-1)
										AND UPPER(hod.processing_code) = UPPER('Delete')
										AND hod.host_group_id = @in_vchHostGroupID
										AND hod.import_status = 'I'
									);

				SET @v_nSysRowCount = @@ROWCOUNT;
			END TRY

			--Check for errors
			BEGIN CATCH
				SET @v_nSysErrorNum = ERROR_NUMBER();
				SET @v_vchCode = N'-20018';
				SET @v_vchMsg = N'A SQL error occured while deleting records in t_pick_detail.';
				SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
				GOTO ERROR_MASTER;
			END CATCH
		END
		*/
	END

    --Delete comments detail (Project Axapta)
	BEGIN TRY
		DELETE
			ordc
		FROM
			t_order_detail_comment ordc
		WHERE EXISTS (SELECT 1
	                  FROM t_al_host_order_detail_comment hcd WITH(NOLOCK)
	                  INNER JOIN t_order orm2 WITH(NOLOCK)
	                     ON hcd.wh_id = orm2.wh_id
	                     AND orm2.order_number = hcd.order_number
	                  INNER JOIN t_order_detail_comment odc WITH(NOLOCK)
	                     ON odc.order_number = orm2.order_number
	                     AND odc.line_number = hcd.line_number
	                     AND odc.sequence = hcd.comment_sequence
	                     AND odc.comment_type = hcd.comment_type
	                     AND odc.wh_id = orm2.wh_id
	                     AND ordc.order_detail_comment_id = odc.order_detail_comment_id
			          WHERE hcd.host_group_id = @in_vchHostGroupID
			             AND UPPER(hcd.processing_code) = UPPER(N'Delete')
			             AND hcd.import_status = N'I'
					 );
	END TRY

	--Check for errors
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		SET @v_nTranCount = @@TRANCOUNT;
		SET @v_nXstate = XACT_STATE();

		IF @v_nXstate = -1
			ROLLBACK;
		IF @v_nXstate = 1 AND @v_nTranCount = 0
			ROLLBACK;
		IF @v_nXstate = 1 AND @v_nTranCount > 0
			ROLLBACK TRANSACTION savepoint;

			-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
		IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
			BEGIN
				SET @v_nRetryCount = @v_nRetryCount - 1;
				SET XACT_ABORT OFF;
				GOTO TRAN_SAVEPOINT;
			END
		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while deleting records in t_order_detail_comment.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH

/*RDS - This will improve performance by about 1600% (by using a cursor)
--TMSIM--
		--Loop through all the deleted Orders and send one publish message to TMSIM
				--Check if whse contorl TMSIM OB IMPORTS is ON for any warehouse
		IF EXISTS (SELECT TOP 1 '1' FROM t_whse_control whc
		           WHERE whc.control_type = 'TMSIM OB IMPORTS'
                     AND whc.next_value = 1 )
		BEGIN
				OPEN CurTMSIM
				FETCH NEXT FROM CurTMSIM INTO
					@v_chMsgWh_id, @v_chMsgOrder_number
				WHILE @@FETCH_STATUS = 0
				BEGIN
					SET @v_vchWh_id_Loop = @v_chMsgWh_id;
					SET @v_vchOrder_number_Loop = @v_chMsgOrder_number;
					SET @v_vchMessageData = '';
					SET @v_vchMessageData = @v_chMsgWh_id + @v_chMsgOrder_number;

					--Publish Message
					EXECUTE @v_nReturn = dbo.usp_advpublish_msg @v_MessageName, 'WA', @v_vchMessageData
					IF @v_nReturn <> 0 -- A zero means success.
					BEGIN
						SET @v_nSysErrorNum = 0;
						SET @v_vchCode = N'-20001';
						SET @v_vchMsg = N'An error occurred in stored procedure usp_advpublish_msg with a return code of ' +
							ISNULL(CONVERT(VARCHAR(30),@v_nReturn),'(NULL)') + '.';
						GOTO ERROR_MASTER;
					END;

					FETCH NEXT FROM CurTMSIM INTO
						@v_chMsgWh_id, @v_chMsgOrder_number

				END;
				CLOSE CurTMSIM;
				DEALLOCATE CurTMSIM;
		END
*/
 --TMSIM--
	--Loop through all the deleted Orders and send one publish message to TMSIM

	--Check if whse contorl TMSIM OB IMPORTS is ON for any warehouse
	IF EXISTS (SELECT TOP 1 '1' FROM t_whse_control whc
		        WHERE whc.control_type = N'TMSIM OB IMPORTS'
                    AND whc.next_value = 1 )
	BEGIN
        SET @v_chMsgWh_id	= '';
	    SET @v_chMsgOrder_number = '';
		SET @v_vchMessageData = '';

		WHILE 1=1
		BEGIN
			SET @v_vchWh_id_Loop = @v_chMsgWh_id;
			SET @v_vchOrder_number_Loop = @v_chMsgOrder_number;
            SET @v_vchMessageData = '';

			BEGIN TRY
				SELECT TOP 1
                    @v_chMsgWh_id = wh_id,
                    @v_chMsgOrder_number = order_number,
                    @v_vchMessageData = @v_chMsgWh_id + @v_chMsgOrder_number
                FROM
                (   SELECT ROW_NUMBER() OVER (PARTITION BY wh_id, order_number, client_code, display_order_number ORDER BY wh_id, order_number) AS row_num,
                        wh_id, order_number
                    FROM
                    (
                        SELECT hom.wh_id, hom.order_number, hom.display_order_number, hom.client_code
                            FROM t_al_host_order_master hom WITH(NOLOCK)
                                INNER JOIN t_whse_control whc WITH(NOLOCK)
                            ON whc.wh_id = hom.wh_id
                            AND whc.control_type = N'TMSIM OB IMPORTS'
                            AND whc.next_value = 1
                        WHERE
                            UPPER(hom.processing_code) = N'DELETE'
                            AND (hom.wh_id = @v_vchWh_id_Loop
                                AND hom.order_number > @v_vchOrder_number_Loop)
                            OR hom.wh_id > @v_vchWh_id_Loop
                            AND NOT EXISTS (SELECT N'1'
                                            FROM
                                                t_order ord WITH(NOLOCK)
                                            WHERE
                                                ord.wh_id = hom.wh_id
                                                AND ord.order_number = hom.order_number)
                    UNION ALL
                        SELECT hod.wh_id, hod.order_number, hod.display_order_number, hod.client_code
                            FROM t_al_host_order_detail hod WITH(NOLOCK)
                                INNER JOIN t_whse_control whc WITH(NOLOCK)
                            ON whc.wh_id = hod.wh_id
                            AND whc.control_type = N'TMSIM OB IMPORTS'
                            AND whc.next_value = 1
                        WHERE
                            UPPER(hod.processing_code) = N'DELETE'
                            AND (hod.wh_id = @v_vchWh_id_Loop
                                AND hod.order_number > @v_vchOrder_number_Loop)
                            OR hod.wh_id > @v_vchWh_id_Loop
                            AND NOT EXISTS (SELECT N'1'
                                            FROM
                                                t_order ord WITH(NOLOCK)
                                            WHERE
                                                ord.wh_id = hod.wh_id
                                                AND ord.order_number = hod.order_number)
                    UNION ALL
                        SELECT hoc.wh_id, hoc.order_number, hoc.display_order_number, hoc.client_code
                            FROM t_al_host_order_comment hoc WITH(NOLOCK)
                                INNER JOIN t_whse_control whc WITH(NOLOCK)
                            ON whc.wh_id = hoc.wh_id
                            AND whc.control_type = N'TMSIM OB IMPORTS'
                            AND whc.next_value = 1
                        WHERE
                            UPPER(hoc.processing_code) = N'DELETE'
                            AND (hoc.wh_id = @v_vchWh_id_Loop
                                AND hoc.order_number > @v_vchOrder_number_Loop)
                            OR hoc.wh_id > @v_vchWh_id_Loop
                            AND NOT EXISTS (SELECT N'1'
                                            FROM
                                                t_order ord WITH(NOLOCK)
                                            WHERE
                                                ord.wh_id = hoc.wh_id
                                                AND ord.order_number = hoc.order_number)
                    UNION ALL
                        SELECT hodc.wh_id, hodc.order_number, hodc.display_order_number, hodc.client_code
                            FROM t_al_host_order_detail_comment hodc WITH(NOLOCK)
                                INNER JOIN t_whse_control whc WITH(NOLOCK)
                            ON whc.wh_id = hodc.wh_id
                            AND whc.control_type = N'TMSIM OB IMPORTS'
                            AND whc.next_value = 1
                        WHERE
                            UPPER(hodc.processing_code) = N'DELETE'
                            AND (hodc.wh_id = @v_vchWh_id_Loop
                                AND hodc.order_number > @v_vchOrder_number_Loop)
                            OR hodc.wh_id > @v_vchWh_id_Loop
                            AND NOT EXISTS (SELECT N'1'
                                            FROM
                                                t_order ord WITH(NOLOCK)
                                            WHERE
                                                ord.wh_id = hodc.wh_id
                                                AND ord.order_number = hodc.order_number)
                    ) tbl_inner
                )tbl_outter
                WHERE row_num = 1;

				SET @v_nSysRowCount = @@ROWCOUNT;
			END TRY

			--Check for errors
			BEGIN CATCH
				SET @v_nSysErrorNum = ERROR_NUMBER();
				SET @v_nTranCount = @@TRANCOUNT;
				SET @v_nXstate = XACT_STATE();

				IF @v_nXstate = -1
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount = 0
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount > 0
					ROLLBACK TRANSACTION savepoint;

					-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
				IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
					BEGIN
						SET @v_nRetryCount = @v_nRetryCount - 1;
						SET XACT_ABORT OFF;
						GOTO TRAN_SAVEPOINT;
					END
				SET @v_vchCode = ERROR_NUMBER();
				SET @v_vchMsg = N'Missing data in #tmp_al_host_order_master.';
				SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
				GOTO ERROR_MASTER;
			END CATCH

            --Break if no more rows
			IF @v_nSysRowCount < 1
                BREAK

            --Publish Message
			EXECUTE @v_nReturn = dbo.usp_advpublish_msg @v_MessageName, N'WA', @v_vchMessageData
			IF @v_nReturn <> 0 -- A zero means success.
			BEGIN
				SET @v_nSysErrorNum = 0;
				SET @v_nTranCount = @@TRANCOUNT;
				SET @v_nXstate = XACT_STATE();

				IF @v_nXstate = -1
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount = 0
					ROLLBACK;
				IF @v_nXstate = 1 AND @v_nTranCount > 0
					ROLLBACK TRANSACTION savepoint;

					-- Check for Deadlock and Retry as long as the Retry Counter is greater than zero
				IF (@v_nRetryCount > 0 AND @v_nSysErrorNum = 1205)
					BEGIN
						SET @v_nRetryCount = @v_nRetryCount - 1;
						SET XACT_ABORT OFF;
						GOTO TRAN_SAVEPOINT;
					END

				SET @v_vchCode = ERROR_NUMBER();
				SET @v_vchMsg = N'An error occurred in stored procedure usp_advpublish_msg with a return code of ' +
					ISNULL(CONVERT(VARCHAR(30),@v_nReturn),'(NULL)') + '.';
				GOTO ERROR_MASTER;
			END;
        END --WHILE

	END  --IF
    --TMSIM Complete

	--END --End of updating master and detail records


	 -- If the Transaction is Successful, COMMIT the transaction	in the TRY block else it goes to the CATCH block.
    SET @v_nTranCount = @@TRANCOUNT;

	IF @v_nTranCount > 0
		COMMIT TRANSACTION;

	SET XACT_ABORT OFF;

CLEANUP:
	--Clean up temp tables
	--RDS - This will improve performance by about 1600% (by using a cursor)
	--DEALLOCATE CurTMSIM;
	DROP TABLE #tmp_working_storage;
	DROP TABLE #tmp_missing_order;
	DROP TABLE #tmp_canceled_orders; --v2.5
	DROP TABLE #tmp_target_update_log; --v2.0
	--Upon success commit work
	--COMMIT TRANSACTION

-----------------------------------------------------------------------------------
--                            Update import_status to success
-----------------------------------------------------------------------------------
	-- if @v_vchCode is still 'SUCCESS', then there were no errors. So update import_status to 'S' for Success.
	IF @v_vchCode = N'SUCCESS'
	BEGIN

		BEGIN TRY
			UPDATE
				t_al_host_order_detail_comment
			SET
				import_status = N'S'
			WHERE
				host_group_id = @in_vchHostGroupID
				AND import_status = N'I';
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_detail_comment.import_status to success.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_HANDLER;
		END CATCH

		BEGIN TRY
			UPDATE
				t_al_host_order_comment
			SET
				import_status = N'S'
			WHERE
				host_group_id = @in_vchHostGroupID
				AND import_status = N'I';
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_comment.import_status to success.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_HANDLER;
		END CATCH

		BEGIN TRY
			UPDATE
				t_al_host_order_detail
			SET
				import_status = N'S'
			WHERE
				host_group_id = @in_vchHostGroupID
				AND import_status = N'I';
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_detail.import_status to success.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_HANDLER;
		END CATCH

		BEGIN TRY
			UPDATE
				t_al_host_order_master
			SET
				import_status = N'S'
			WHERE
				host_group_id = @in_vchHostGroupID
				AND import_status = N'I';
		END TRY

		--Check for errors
		BEGIN CATCH
			SET @v_vchCode = ERROR_NUMBER();
			SET @v_vchMsg = N'A SQL error occured while updating t_al_host_order_master.import_status to success.';
			SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
			GOTO ERROR_HANDLER;
		END CATCH

	END
--v2.1  start
	SELECT 
		alorm.wh_id, alorm.order_number, alorm.order_type, alorm.store_order_number
	INTO #tmp_al_host_order_master
	FROM t_al_host_order_master alorm WITH (NOLOCK)
	INNER JOIN t_order orm WITH (NOLOCK)
		ON orm.wh_id = alorm.wh_id
		AND orm.order_number = alorm.order_number
	WHERE alorm.host_group_id = @in_vchHostGroupID
--v2.1  end	
	
-- 	2024-08-29    v1.1      RB  	HJPDD-8708 Work order import auto release
BEGIN TRY
	IF EXISTS (SELECT '1'
				FROM #tmp_al_host_order_master alorm--v2.1
				WHERE alorm.order_type = 'Work Orders'
				AND EXISTS (
								SELECT 1
								FROM #tmp_wo_status ws
								WHERE ws.wh_id = wh_id
								  AND ws.order_number = order_number
								  AND ws.wo_status NOT IN ('STAGED','DEBOX WIP')
							) --v2.0 Change to exclude staged and debox WIP orders from auto release
				)
	BEGIN --If the order already exists in t_pick_detail, delete it and the allocations
		IF EXISTS (SELECT '1'
					FROM #tmp_al_host_order_master alorm--v2.1
					INNER JOIN t_pick_detail pkd WITH (NOLOCK)
						ON alorm.wh_id = pkd.wh_id 
						and alorm.order_number = pkd.order_number
					WHERE alorm.order_type = 'Work Orders')
		BEGIN
				DELETE alo
					FROM #tmp_al_host_order_master alorm--v2.1
					INNER JOIN t_pick_detail pkd WITH (NOLOCK)
						ON alorm.wh_id = pkd.wh_id 
						and alorm.order_number = pkd.order_number
					INNER JOIN t_allocation alo
						ON alo.wh_id = pkd.wh_id 
						AND alo.pick_id = pkd.pick_id
					WHERE alorm.order_type = 'Work Orders'

				DELETE pkd
					FROM #tmp_al_host_order_master alorm--v2.1
					INNER JOIN t_pick_detail pkd
						ON alorm.wh_id = pkd.wh_id 
						and alorm.order_number = pkd.order_number
					WHERE alorm.host_group_id = @in_vchHostGroupID
					AND alorm.order_type = 'Work Orders'
		END

		EXEC usp_af_auto_release @in_vchHostGroupID, @out_vchCode out, @out_vchMsg out

		-- v1.6 Start
		DECLARE @v_vchWONumber NVARCHAR(100) ,
				@v_vchWhId NVARCHAR(30)

		SELECT TOP 1 @v_vchWhId = wh_id,
				@v_vchWONumber = order_number   
		FROM #tmp_al_host_order_master --v2.1

		IF @v_vchWhId IS NOT NULL AND @v_vchWONumber IS NOT NULL
		BEGIN
			EXEC [dbo].[usp_wo_export_status] 
				@v_vchWhId,
				@v_vchWONumber,
				'Open',
				'STATUSCHECK'
		END		
		-- v1.6 End

		UPDATE wkq
			SET work_status = 'C'
		FROM t_work_q wkq
		WHERE work_type IN ('10', '11','12')
		AND EXISTS (SELECT '1'
					FROM #tmp_al_host_order_master --v2.1
					WHERE order_number = wkq.pick_ref_number
					AND wh_id = wkq.wh_id
					AND order_type = 'Work Orders')
	END
END TRY
BEGIN CATCH
	SET @v_nSysErrorNum = ERROR_NUMBER();
	SET @v_vchCode = ERROR_NUMBER();
	SET @v_vchMsg = N'A SQL error occured while auto releasing FA work orders.';
	SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
	GOTO ERROR_MASTER;
END CATCH

/*>>>BEGIN HJPDD-13318-CH*/
BEGIN TRY
	-- Check if store_order_number exists in v_fa_garnish_item for that wh_id and isnt in aggregate tables
IF EXISTS (
			SELECT 1
			FROM #tmp_al_host_order_master alorm --v2.1
			where alorm.order_type = 'Work Orders'
	)
	BEGIN
	IF EXISTS (
			SELECT 1
			FROM #tmp_al_host_order_master alorm--v2.1
			JOIN v_fa_garnish_items vfgi
				ON alorm.wh_id = vfgi.wh_id
				AND alorm.store_order_number = vfgi.garnish_item_number
			WHERE 
			 NOT EXISTS (
				SELECT 1
				FROM t_aggregate_bom_master_hf tabmh WITH (NOLOCK)
				JOIN t_aggregate_bom_detail_hf tabdh WITH (NOLOCK)
				ON tabmh.wh_id = tabdh.wh_id
				AND tabmh.kit_id = tabdh.kit_id
				WHERE tabmh.kit_id = alorm.store_order_number
				AND tabmh.wh_id = alorm.wh_id
			)
		)
		BEGIN
			EXEC usp_missing_garnish_bom @in_vchHostGroupID, @out_vchCode out, @out_vchMsg out;
		END
	END
END TRY
BEGIN CATCH
	SET @v_nSysErrorNum = ERROR_NUMBER();
	SET @v_vchCode = ERROR_NUMBER();
	SET @v_vchMsg = N'A SQL error occured while inserting FA garnish BOM.';
	SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
	GOTO ERROR_MASTER;
END CATCH
/*<<<END HJPDD-13318-CH*/

--v2.1 start
	BEGIN TRY
		-- Check if store_order_number exists in v_fa_garnish_item for that wh_id and isnt in aggregate tables
		IF EXISTS (	SELECT 1 FROM #tmp_al_host_order_master	WHERE order_type = 'Recipe Work Orders'	)
		BEGIN 
		
			SELECT TOP 1 
				@v_vchWhId = wh_id,
				@v_vchWONumber = order_number   
			FROM #tmp_al_host_order_master
	
		
			EXEC usp_recipe_wo_export_status
				@in_wh_id		= @v_vchWhId ,
				@in_wo_number   = @v_vchWONumber,
				@in_status		= NULL,
				@in_user_id		= 'STATUSCHECK'
		
		END
	END TRY
	BEGIN CATCH
		SET @v_nSysErrorNum = ERROR_NUMBER();
		SET @v_vchCode = ERROR_NUMBER();
		SET @v_vchMsg = N'A SQL error occured while Exporting recipe wo status.';
		SET @v_vchMsg = @v_vchMsg + N' SQL Error = ' + ERROR_MESSAGE();
		GOTO ERROR_MASTER;
	END CATCH
--v2.1 end
	GOTO EXIT_LABEL;


-----------------------------------------------------------------------------------
--                            Error Handling Code
-----------------------------------------------------------------------------------
ERROR_MASTER:
--Update records with error
	BEGIN TRY
		UPDATE
			t_al_host_order_master
		SET
			import_status = N'E',
			error_msg = @v_vchMsg
		WHERE
			host_group_id = @in_vchHostGroupID
			AND ISNULL(error_msg, '') = '';
	END TRY
    --Check for errors
	BEGIN CATCH
		GOTO ERROR_HANDLER;
	END CATCH

ERROR_DETAIL:
	BEGIN TRY
		UPDATE
			t_al_host_order_detail
		SET
			import_status = N'E',
			error_msg = @v_vchMsg
		WHERE
			host_group_id = @in_vchHostGroupID
			AND ISNULL(error_msg, '') = '';
	END TRY
    --Check for errors
	BEGIN CATCH
		GOTO ERROR_HANDLER;
	END CATCH

ERROR_COMMENT:
	BEGIN TRY
		UPDATE
			t_al_host_order_comment
		SET
			import_status = N'E',
			error_msg = @v_vchMsg
		WHERE
			host_group_id = @in_vchHostGroupID
			AND ISNULL(error_msg, '') = '';
	END TRY
    --Check for errors
	BEGIN CATCH
		GOTO ERROR_HANDLER;
	END CATCH

ERROR_DTLCOMMENT:
	BEGIN TRY
		UPDATE
			t_al_host_order_detail_comment
		SET
			import_status = N'E',
			error_msg = @v_vchMsg
		WHERE
			host_group_id = @in_vchHostGroupID
			AND ISNULL(error_msg, '') = '';
	END TRY
    --Check for errors
	BEGIN CATCH
		GOTO ERROR_HANDLER;
	END CATCH

ERROR_HANDLER:

	--Clean up temp tables
	--RDS - This will improve performance by about 1600% (by using a cursor)
	--DEALLOCATE CurTMSIM;
	IF OBJECT_ID('tempdb..#tmp_working_storage') IS NOT NULL DROP TABLE #tmp_working_storage;
    IF OBJECT_ID('tempdb..#tmp_missing_order') IS NOT NULL DROP TABLE #tmp_missing_order;
	IF OBJECT_ID('tempdb..#tmp_target_update_log') IS NOT NULL DROP TABLE #tmp_target_update_log; --v2.0
    -- Raise the error with error message, severity, state
    IF @v_nSysErrorNum = 1205
        SET @v_vchMsg = N'Procedure: ' + @c_vchObjName + N': Line Number ' + CONVERT(NVARCHAR(50), ISNULL(TRY_CONVERT(INTEGER, @v_vchCode), '') + @c_nErrorLineOffSet) + N': ' + N'Deadlock error: 40001 ' + @v_vchMsg;
    ELSE
        SET @v_vchMsg = N'Procedure: ' + @c_vchObjName + N': Line Number ' + CONVERT(NVARCHAR(50), ISNULL(TRY_CONVERT(INTEGER, @v_vchCode), '') + @c_nErrorLineOffSet) + N': ' + @v_vchMsg ;

    --Should only raise error in the parent sproc
    RAISERROR(@v_vchMsg, 11, 1);

    -- Set the output message
    --SET @out_vchCode = @v_vchCode
    --SET @out_vchMsg = @v_vchMsg

    -- All work must be rolled backed if error occured.
    --ROLLBACK TRANSACTION

-----------------------------------------------------------------------------------
--                            Exit the Process
-----------------------------------------------------------------------------------
EXIT_LABEL:
    -- Always leave the stored procedure from here.
    RETURN
GO


	