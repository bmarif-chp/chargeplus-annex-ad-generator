-- UPDATED Query with corrected Serial Number field and column order
-- Based on ChargePlus backend API models (MariaDB)
-- Should return ~1,500+ rows matching Excel data pattern
-- FIXES: 1) Use manufacturer_id for Serial Number, 2) Match Excel column order

SELECT
    -- Site Name (remove "(Private) " prefix to match Excel format)
    CASE
        WHEN cs.station_name LIKE '(Private) %' THEN SUBSTRING(cs.station_name, 11)
        ELSE cs.station_name
    END AS 'Site Name',

    -- Address
    cs.address AS 'Address',

    -- Model (equipment model)
    sc.equipment_model AS 'Model',

    -- Type (determine based on connector count and type) - MOVED before Serial Number
    CASE
        WHEN sc.equipment_model LIKE '%Marvel 72%' AND connector_summary.connector_count = 1 THEN 'AC1gunMV72'
        WHEN sc.equipment_model LIKE '%Marvel 72%' AND connector_summary.connector_count = 2 THEN 'AC2gunMV72'
        WHEN connector_summary.connector_count = 1 AND connector_summary.is_dc = 1 THEN 'DC1gun'
        WHEN connector_summary.connector_count = 1 AND connector_summary.is_dc = 0 THEN 'AC1gun'
        WHEN connector_summary.connector_count = 2 AND connector_summary.is_dc = 1 THEN 'DC2gun'
        WHEN connector_summary.connector_count = 2 AND connector_summary.is_dc = 0 THEN 'AC2gun'
        ELSE CONCAT(CASE WHEN connector_summary.is_dc = 1 THEN 'DC' ELSE 'AC' END,
                   connector_summary.connector_count, 'gun')
    END AS 'Type',

    -- Serial Number (FIXED: using manufacturer_id instead of equipment_id)
    sc.manufacturer_id AS 'Serial Number',

    -- QR1 (first connector physical reference)
    connector_summary.qr1 AS 'QR1',

    -- QR2 (second connector physical reference, if exists)
    connector_summary.qr2 AS 'QR2',

    -- Approval ID (regulatory license reference)
    sc.regulatory_licenses_ref AS 'Approval ID',

    -- Installation date (using station commencement date)
    DATE_FORMAT(cs.commencement_date, '%d/%m/%Y') AS 'Installed'

FROM t_dxp_station cs
INNER JOIN t_dxp_equipment sc ON cs.station_id = sc.station_id
INNER JOIN (
    -- Subquery to aggregate connector information per equipment
    SELECT
        cc.equipment_id,
        COUNT(*) as connector_count,
        MAX(CASE WHEN cc.connector_type = 4 THEN 1 ELSE 0 END) as is_dc,

        -- Get QR codes using row numbering
        MAX(CASE WHEN rn = 1 THEN cc.physical_reference END) as qr1,
        MAX(CASE WHEN rn = 2 THEN cc.physical_reference END) as qr2

    FROM (
        SELECT
            cc.*,
            ROW_NUMBER() OVER (PARTITION BY cc.equipment_id ORDER BY cc.connector_id) as rn
        FROM t_dxp_connector cc
        WHERE cc.status = 0  -- Active connectors only
    ) cc
    GROUP BY cc.equipment_id
) connector_summary ON sc.equipment_id = connector_summary.equipment_id

WHERE
    cs.status = 0  -- Active stations only
    AND sc.status = 0  -- Active equipment only
    AND cs.country_code = 'SG'  -- Singapore only
    AND cs.operation_mode IN (1, 2)  -- CaaS (1) and PaaS (2) operations only
    AND cs.station_status = 50  -- Operational stations only
    -- REMOVED: AND cs.company_id IS NOT NULL  -- This was too restrictive!
    AND sc.regulatory_licenses_ref IS NOT NULL  -- Has approval ID
    AND sc.equipment_model IS NOT NULL  -- Has equipment model
    AND sc.manufacturer_id IS NOT NULL  -- Has valid serial number
    AND sc.manufacturer_id NOT IN ('313744932', 'Charge001', '321194627', 'ABB000001', 'Amppal---', 'Autel0001', 'Delta0001', 'Exicom000', 'Phihong01')  -- Exclude placeholder/duplicate serial numbers

ORDER BY cs.station_name ASC, sc.manufacturer_id ASC;

-- Key changes:
-- 1) FIXED: Use manufacturer_id instead of equipment_id for Serial Number
-- 2) FIXED: Column order now matches Excel (Type before Serial Number)
-- 3) FIXED: Remove "(Private) " prefix from site names to match Excel format
-- 4) ADDED: Filter to exclude placeholder/duplicate serial numbers
-- 5) ADDED: manufacturer_id NOT NULL filter for data quality
-- This should return ~1,400+ rows with proper serial numbers and site names matching Excel data