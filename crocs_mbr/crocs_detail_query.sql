WITH o AS (
  SELECT
    om.order_id, om.tracking_id, om.shipper_id, om.delivery_type, om.rts_flag,
    h.name AS dest_station, om.granular_status,
    DATE(COALESCE(om.pickup_datetime, om.inbound_datetime)) AS pickup_date,
    DATE(om.inbound_datetime) AS inbound_date,
    om.inbound_datetime,
    DATE(COALESCE(om.delivery_success_datetime,
         CASE WHEN om.last_valid_rts_attempt_status = 'Success' THEN om.last_valid_rts_attempt_datetime END)) AS delivery_success_date,
    om.delivery_attempts,
    DATE(om.first_valid_delivery_attempt_datetime)  AS a1_date, om.first_valid_delivery_attempt_status  AS a1_status, om.first_valid_delivery_failure_reason_id  AS a1_fr,
    DATE(om.second_valid_delivery_attempt_datetime) AS a2_date, om.second_valid_delivery_attempt_status AS a2_status, om.second_valid_delivery_failure_reason_id AS a2_fr,
    DATE(om.third_valid_delivery_attempt_datetime)  AS a3_date, om.third_valid_delivery_attempt_status  AS a3_status, om.third_valid_delivery_failure_reason_id  AS a3_fr
  FROM sg_views.order_milestones om
  LEFT JOIN sg_views.hubs_enriched h ON h.id = om.dest_hub_id
  WHERE om.shipper_id = {{SHIPPER_ID}}
    AND om.created_month >= '{{CREATED_FROM}}'
),
m AS (
  SELECT * FROM o
  WHERE pickup_date BETWEEN DATE '{{START}}' AND DATE '{{END}}'
),
p AS (
  SELECT order_id, type, sub_type, outcome, resolution_datetime,
         ROW_NUMBER() OVER (PARTITION BY order_id ORDER BY creation_datetime DESC, id DESC) AS rn
  FROM sg_views.pets_tickets_enriched
  WHERE shipper_id = {{SHIPPER_ID}}
    AND created_month >= '{{CREATED_FROM}}'
)
SELECT
  m.tracking_id,
  m.shipper_id,
  m.delivery_type,
  m.rts_flag,
  m.dest_station,
  m.granular_status,
  CAST(m.pickup_date AS VARCHAR) AS pickup_date,
  CAST(m.inbound_date AS VARCHAR) AS inbound_date,
  DATE_FORMAT(m.inbound_datetime, '%Y-%m-%d %H:%i:%s') AS inbound_datetime,
  CAST(m.delivery_success_date AS VARCHAR) AS delivery_success_date,
  -- working days (Mon-Sat) from pickup date to first valid attempt / to delivery success
  CASE WHEN m.a1_date IS NULL THEN NULL WHEN m.a1_date <= m.pickup_date THEN 0
       ELSE CARDINALITY(FILTER(SEQUENCE(DATE_ADD('day', 1, m.pickup_date), m.a1_date), x -> DAY_OF_WEEK(x) <> 7)) END
    AS days_to_first_valid_delivery_attempt,
  CASE WHEN m.delivery_success_date IS NULL THEN NULL WHEN m.delivery_success_date <= m.pickup_date THEN 0
       ELSE CARDINALITY(FILTER(SEQUENCE(DATE_ADD('day', 1, m.pickup_date), m.delivery_success_date), x -> DAY_OF_WEEK(x) <> 7)) END
    AS days_to_delivery_success,
  m.delivery_attempts,
  CASE WHEN m.a1_date IS NOT NULL THEN 1 END AS delivery_attempt_1,
  m.a1_status AS delivery_attempt_1_status,
  CAST(m.a1_date AS VARCHAR) AS delivery_attempt_1_date,
  f1.description AS delivery_attempt_1_failure_reason,
  CASE WHEN m.a2_date IS NOT NULL THEN 2 END AS delivery_attempt_2,
  m.a2_status AS delivery_attempt_2_status,
  CAST(m.a2_date AS VARCHAR) AS delivery_attempt_2_date,
  f2.description AS delivery_attempt_2_failure_reason,
  CASE WHEN m.a3_date IS NOT NULL THEN 3 END AS delivery_attempt_3,
  m.a3_status AS delivery_attempt_3_status,
  CAST(m.a3_date AS VARCHAR) AS delivery_attempt_3_date,
  f3.description AS delivery_attempt_3_failure_reason,
  p.type AS last_pets_type,
  p.sub_type AS last_pets_subtype,
  CAST(DATE(p.resolution_datetime) AS VARCHAR) AS last_pets_resolution_date,
  p.outcome AS last_pets_outcome
FROM m
LEFT JOIN p ON p.order_id = m.order_id AND p.rn = 1
LEFT JOIN datalake_driver_prod_gl.failure_reasons f1 ON f1.id = m.a1_fr
LEFT JOIN datalake_driver_prod_gl.failure_reasons f2 ON f2.id = m.a2_fr
LEFT JOIN datalake_driver_prod_gl.failure_reasons f3 ON f3.id = m.a3_fr
ORDER BY m.pickup_date, m.tracking_id
