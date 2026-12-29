-- Migration: 2026-12-29_property_number_normalized
-- The tenant directory, unit inspections, turns, and vacancies carry the NUMERIC
-- AppFolio property id (e.g. '6349'), while appfolio_properties.id is the UUID.
-- The numeric id lives in raw_json->>'Link'
-- ('https://flraz.appfolio.com/properties/6349' -> '6349').
-- Materialize it into an indexed column so scoped joins probe an index instead of
-- scanning raw_json with a regex per row (the source of grid/turn timeouts).
-- Safe to re-run (IF NOT EXISTS / guarded UPDATE).

ALTER TABLE appfolio_properties ADD COLUMN IF NOT EXISTS property_number TEXT;

CREATE INDEX IF NOT EXISTS appfolio_properties_property_number_idx
  ON appfolio_properties(property_number);

UPDATE appfolio_properties
SET property_number = COALESCE(
  (regexp_match(coalesce(raw_json->>'Link', ''), '/properties/([0-9]+)'))[1],
  CASE WHEN coalesce(raw_json->>'PropertyId', '') ~ '^[0-9]+$' THEN raw_json->>'PropertyId' END,
  CASE WHEN coalesce(raw_json->>'property_id', '') ~ '^[0-9]+$' THEN raw_json->>'property_id' END
)
WHERE coalesce(property_number, '') = '';
