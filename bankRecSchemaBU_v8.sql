-- ================================================================
-- Bank Reconciliation Application
-- PostgreSQL Schema  v8.3
-- Target: Azure Database for PostgreSQL – Flexible Server
--
-- Authentication & Session Management : Azure Entra ID
-- Audit Logging & SOX Compliance      : Azure Monitor / Defender
-- File Storage (raw uploads)          : Azure Blob Storage (app layer)
-- ML Model Artifacts                  : Azure Blob Storage (app layer)
--
-- Data Retention Policy
--
--   Tier A — Transactional data  (hard 365-day minimum)
--     bank_staging / gl_staging         : 365 days from batch upload_ts
--     match_results / mismatch_results  : 365 days from batch upload_ts
--     ml_training_samples               : 365 days from extraction date
--     import_batches                    : lifecycle parent (retained until all
--                                         child tiers reach 'purged' status)
--
--   Tier B — ML artifact data  (configurable, default 90 days)
--     ml_model_versions                 : 90 days from trained_at  (inactive only;
--                                         active version never purged automatically)
--     ml_training_runs                  : 90 days from completed_at (runs linked to
--                                         the active model version are exempt)
--
--   Permanent (never purged)
--     system_config                     : configuration table, no expiry
--     login_activity                    : SOX audit log, INSERT-only, no expiry
--
--   Enforcement
--     Tier A: sp_execute_purge enforces a 365-day hard floor at execution time.
--             sp_register_batch uses GREATEST(COALESCE(config_value, 365), 365)
--             so misconfigured values below 365 never reach the schedule.
--     Tier B: sp_run_purge_cycle deletes expired inactive ML artifacts.
--             Called by a scheduled job on a quarterly (90-day) basis.
--             The active model version and its originating training run are
--             always exempt from automatic deletion.
--
-- Match Classification
--   complete  : dollar difference = $0.00 AND date within complete-match window
--   fuzzy     : within dollar tolerance AND date within fuzzy window AND score >= 85
--   no match  : all else — stored in mismatch_results
--
-- Scoring Weights
--   Amount : 52.5%
--   Date   : 42.5%
--   Text   :  5.0%  (description, document reference, document number combined)
--
-- Tables  (11)
--   1.  import_batches
--   2.  bank_staging
--   3.  gl_staging
--   4.  match_results
--   5.  mismatch_results
--   6.  ml_training_samples
--   7.  ml_training_runs
--   8.  ml_model_versions
--   9.  purge_schedule
--   10. system_config
--   11. login_activity
--
-- Stored Procedures (4)
--   sp_register_batch
--   sp_execute_purge
--   sp_activate_model_version
--   sp_run_purge_cycle
-- ================================================================


-- ----------------------------------------------------------------
-- Extensions
-- ----------------------------------------------------------------
CREATE EXTENSION IF NOT EXISTS "pgcrypto";   -- gen_random_uuid()


-- ================================================================
-- SHARED UTILITY
-- ================================================================

-- Automatically refreshes updated_at on any table that uses it.
CREATE OR REPLACE FUNCTION fn_update_timestamp()
RETURNS TRIGGER AS $$
BEGIN
    NEW.updated_at = NOW();
    RETURN NEW;
END;
$$ LANGUAGE plpgsql;


-- ================================================================
-- TABLE 1: import_batches
-- One record per reconciliation run initiated by an accountant.
-- This is the root parent that all other tables hang off of.
-- Lifecycle: 365 days from upload_ts.
-- ================================================================
CREATE TABLE import_batches (

    batch_id                UUID            PRIMARY KEY DEFAULT gen_random_uuid(),

    -- Azure Entra ID Object ID of the user who uploaded the files.
    -- Sourced from the Azure JWT token in the app layer.
    -- Allows per-user batch queries without a users table.
    created_by_azure_oid    VARCHAR(100)    NOT NULL,

    -- Original filenames as uploaded (display / audit reference)
    bank_filename           VARCHAR(255)    NOT NULL,
    gl_filename             VARCHAR(255)    NOT NULL,

    -- Timestamps
    upload_ts               TIMESTAMPTZ     NOT NULL DEFAULT NOW(),
    processing_start_ts     TIMESTAMPTZ,
    processing_end_ts       TIMESTAMPTZ,

    -- Overall batch state
    lifecycle_status        VARCHAR(20)     NOT NULL DEFAULT 'uploaded'
                                CHECK (lifecycle_status IN (
                                    'uploaded',     -- files received, not yet processed
                                    'processing',   -- Python engine is running
                                    'completed',    -- engine finished, outputs available
                                    'failed',       -- engine encountered a fatal error
                                    'purging',      -- scheduled purge in progress
                                    'purged'        -- all child data deleted
                                )),

    -- Tracks whether ML feature extraction has run after processing
    ml_extraction_status    VARCHAR(20)     NOT NULL DEFAULT 'pending'
                                CHECK (ml_extraction_status IN (
                                    'pending',      -- not yet started
                                    'running',      -- extraction in progress
                                    'completed',    -- ml_training_samples populated
                                    'failed',       -- extraction error
                                    'skipped'       -- deliberately bypassed (unblocks purge)
                                )),

    -- Summary statistics written by the Python engine on completion
    total_bank_rows         INT,
    total_gl_rows           INT,
    total_complete_matches  INT,
    total_fuzzy_matches     INT,
    total_mismatches        INT,
    reconciliation_rate     NUMERIC(5,2)    CHECK (reconciliation_rate BETWEEN 0.00 AND 100.00),

    notes                   TEXT,

    created_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW(),
    updated_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW()

);

CREATE INDEX idx_import_batches_azure_oid   ON import_batches (created_by_azure_oid);
CREATE INDEX idx_import_batches_status      ON import_batches (lifecycle_status);
CREATE INDEX idx_import_batches_upload_ts   ON import_batches (upload_ts DESC);

CREATE TRIGGER trg_import_batches_updated_at
    BEFORE UPDATE ON import_batches
    FOR EACH ROW EXECUTE FUNCTION fn_update_timestamp();


-- ================================================================
-- TABLE 2: bank_staging
-- Raw rows loaded from the accountant's bank statement CSV.
-- Retention: 365 days from batch upload_ts (hard constraint).
--
-- Expected source columns (mapped on load):
--   Amount, CCY, Account Name, Account Number, Credit or Debit,
--   Date, Transaction Description, Transaction Reference,
--   Transaction Detail, Bank Reference
--
-- NOTE: Bank statement dates arrive in non-standard formats
-- (e.g. MDDYYYY with no leading zero). The Python loader
-- normalises all dates to ISO DATE before storing.
-- ================================================================
CREATE TABLE bank_staging (

    id                      BIGSERIAL       PRIMARY KEY,
    batch_id                UUID            NOT NULL
                                REFERENCES import_batches (batch_id),

    -- Row position in the original file (1-based)
    row_number              INT             NOT NULL,

    -- Parsed and normalised transaction fields
    transaction_date        DATE,
    amount                  NUMERIC(15,2),
    currency                CHAR(3)         NOT NULL DEFAULT 'USD',
    account_name            VARCHAR(255),
    account_number          VARCHAR(50),
    debit_credit            CHAR(1)         CHECK (debit_credit IN ('D', 'C')),
    description             TEXT,
    transaction_reference   VARCHAR(255),
    transaction_detail      TEXT,
    bank_reference          VARCHAR(255),

    -- Original row preserved as JSON for full traceability and ML use
    raw_data                JSONB,

    -- Row-level validation outcome set by the Python loader
    validation_status       VARCHAR(10)     NOT NULL DEFAULT 'valid'
                                CHECK (validation_status IN ('valid', 'invalid', 'skipped')),
    validation_notes        TEXT,

    created_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW(),

    UNIQUE (batch_id, row_number)

);

CREATE INDEX idx_bank_staging_batch_id      ON bank_staging (batch_id);
CREATE INDEX idx_bank_staging_date          ON bank_staging (transaction_date);
CREATE INDEX idx_bank_staging_amount        ON bank_staging (amount);


-- ================================================================
-- TABLE 3: gl_staging
-- Raw rows loaded from the accountant's GL extract CSV.
-- Retention: 365 days from batch upload_ts (hard constraint).
--
-- Expected source columns (mapped on load):
--   Date, Tran Type, Document Number, Document Reference,
--   Description, Account, Amount, Debit or Credit, Sub-Account
--
-- NOTE: tran_type values are institution-specific codes.
-- They are stored as-is and used only as a text matching field.
-- No matching pass logic is driven by tran_type values.
-- ================================================================
CREATE TABLE gl_staging (

    id                      BIGSERIAL       PRIMARY KEY,
    batch_id                UUID            NOT NULL
                                REFERENCES import_batches (batch_id),

    row_number              INT             NOT NULL,

    -- Parsed transaction fields
    transaction_date        DATE,
    tran_type               VARCHAR(20),
    document_number         VARCHAR(100),
    document_reference      VARCHAR(255),
    description             TEXT,
    account                 VARCHAR(50),
    sub_account             VARCHAR(50),
    amount                  NUMERIC(15,2),
    debit_credit            CHAR(1)         CHECK (debit_credit IN ('D', 'C')),

    -- Original row preserved as JSON
    raw_data                JSONB,

    validation_status       VARCHAR(10)     NOT NULL DEFAULT 'valid'
                                CHECK (validation_status IN ('valid', 'invalid', 'skipped')),
    validation_notes        TEXT,

    created_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW(),

    UNIQUE (batch_id, row_number)

);

CREATE INDEX idx_gl_staging_batch_id        ON gl_staging (batch_id);
CREATE INDEX idx_gl_staging_date            ON gl_staging (transaction_date);
CREATE INDEX idx_gl_staging_amount          ON gl_staging (amount);


-- ================================================================
-- TABLE 4: match_results
-- One row per successfully matched bank-GL pair (or batch group).
--
-- match_category
--   complete : dollar difference = $0.00 AND date within complete-match window
--   fuzzy    : within dollar tolerance AND composite score >= FUZZY_MIN_SCORE
--
-- is_batch_match
--   TRUE when multiple GL rows were combined to match one bank row.
--   In that case, batch_gl_staging_ids holds the array of gl_staging ids
--   involved, and gl_staging_id holds the "primary" GL row for display.
--
-- IMPORTANT: All transaction data is stored directly here.
-- There are NO foreign keys to bank_staging / gl_staging because
-- staging and results share the same 365-day retention window but
-- purge order is not guaranteed — soft references avoid FK violations
-- if staging rows are removed before results rows.
-- bank_staging_id / gl_staging_id are soft references only.
--
-- Retention: 365 days from batch upload_ts.
-- ================================================================
CREATE TABLE match_results (

    match_id                BIGSERIAL       PRIMARY KEY,
    batch_id                UUID            NOT NULL
                                REFERENCES import_batches (batch_id),

    -- Soft references to staging rows (no FK — staging purges first)
    bank_staging_id         BIGINT,
    gl_staging_id           BIGINT,

    -- Batch match support: GL rows that were aggregated to match one bank row
    is_batch_match          BOOLEAN         NOT NULL DEFAULT FALSE,
    batch_gl_staging_ids    BIGINT[],       -- populated only when is_batch_match = TRUE
    batch_gl_row_count      INT,            -- number of GL rows in the batch

    -- Which matching pass produced this pair (1-5)
    match_pass              SMALLINT        NOT NULL
                                CHECK (match_pass BETWEEN 1 AND 5),

    -- Match classification
    match_category          VARCHAR(10)     NOT NULL
                                CHECK (match_category IN ('complete', 'fuzzy')),

    -- Composite and component scores (0–100 scale)
    composite_score         NUMERIC(5,2)    NOT NULL
                                CHECK (composite_score BETWEEN 0.00 AND 100.00),
    amount_score            NUMERIC(5,2)    CHECK (amount_score  BETWEEN 0.00 AND 100.00),
    date_score              NUMERIC(5,2)    CHECK (date_score    BETWEEN 0.00 AND 100.00),
    text_score              NUMERIC(5,2)    CHECK (text_score    BETWEEN 0.00 AND 100.00),

    -- Amount comparison
    bank_amount             NUMERIC(15,2),
    gl_amount               NUMERIC(15,2),
    amount_diff             NUMERIC(15,2),          -- abs(bank - gl)

    -- Amount variance flag
    -- none    : exact match ($0.00 difference)
    -- rounding: difference < AMOUNT_ROUNDING_THRESHOLD (default $1.00)
    -- soft    : difference >= rounding threshold and < AMOUNT_SOFT_FLAG_THRESHOLD
    -- hard    : difference >= AMOUNT_SOFT_FLAG_THRESHOLD
    amount_flag             VARCHAR(10)     NOT NULL DEFAULT 'none'
                                CHECK (amount_flag IN ('none', 'rounding', 'soft', 'hard')),

    -- Date comparison
    bank_date               DATE,
    gl_date                 DATE,
    days_diff               INT,            -- signed: negative = GL before bank (normal)

    -- Date variance flag
    -- none : within complete-match window (GL 0-5 days before bank)
    -- soft : within fuzzy window but outside complete window
    -- hard : approaching outer fuzzy boundary (11-14 days)
    date_flag               VARCHAR(10)     NOT NULL DEFAULT 'none'
                                CHECK (date_flag IN ('none', 'soft', 'hard')),

    -- Text fields stored for ML feature use after staging purge
    bank_description        TEXT,
    gl_description          TEXT,
    bank_reference          VARCHAR(255),
    gl_reference            VARCHAR(255),
    gl_document_number      VARCHAR(100),
    gl_tran_type            VARCHAR(20),

    -- Plain-English investigation directive generated by the Python engine
    -- (_investigation_note).  NULL for complete matches; populated for fuzzy
    -- matches so the web UI can display notes without recomputing them.
    investigation_note      TEXT,

    created_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW()

);

CREATE INDEX idx_match_results_batch_id     ON match_results (batch_id);
CREATE INDEX idx_match_results_category     ON match_results (match_category);
CREATE INDEX idx_match_results_pass         ON match_results (match_pass);
CREATE INDEX idx_match_results_score        ON match_results (composite_score DESC);
CREATE INDEX idx_match_results_batch_match  ON match_results (is_batch_match)
    WHERE is_batch_match = TRUE;


-- ================================================================
-- TABLE 5: mismatch_results
-- One row per transaction that could not be matched.
-- source = 'bank' : transaction exists in bank, no GL counterpart found
-- source = 'gl'   : transaction exists in GL, no bank counterpart found
--
-- closest_candidate_detail provides the accountant with context
-- about why the best available candidate did not qualify.
--
-- Transaction data stored directly (no FK to staging).
-- Retention: 365 days from batch upload_ts.
-- ================================================================
CREATE TABLE mismatch_results (

    mismatch_id             BIGSERIAL       PRIMARY KEY,
    batch_id                UUID            NOT NULL
                                REFERENCES import_batches (batch_id),

    -- Which file the unmatched transaction came from
    source                  VARCHAR(4)      NOT NULL
                                CHECK (source IN ('bank', 'gl')),

    -- Soft reference to the originating staging row
    staging_id              BIGINT,

    -- Transaction data
    transaction_date        DATE,
    amount                  NUMERIC(15,2),
    description             TEXT,
    reference               VARCHAR(255),
    document_number         VARCHAR(100),
    tran_type               VARCHAR(20),

    -- Human-readable reason for the mismatch
    reason                  TEXT,

    -- Detail on the closest candidate that did not qualify
    -- e.g. "Closest GL candidate: $10,310 on 2025-07-20 — $310 over tolerance"
    closest_candidate_detail TEXT,

    created_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW()

);

CREATE INDEX idx_mismatch_results_batch_id  ON mismatch_results (batch_id);
CREATE INDEX idx_mismatch_results_source    ON mismatch_results (source);


-- ================================================================
-- TABLE 6: ml_training_runs
-- Log of every model training job executed by the system.
-- Created BEFORE ml_training_samples so the FK in that table resolves.
-- ================================================================
CREATE TABLE ml_training_runs (

    training_run_id         BIGSERIAL       PRIMARY KEY,

    triggered_by            VARCHAR(20)     NOT NULL
                                CHECK (triggered_by IN (
                                    'scheduled',
                                    'manual',
                                    'threshold'
                                )),

    status                  VARCHAR(20)     NOT NULL DEFAULT 'running'
                                CHECK (status IN (
                                    'running', 'completed', 'failed', 'cancelled'
                                )),

    samples_used            INT,
    -- model_version_id FK added via ALTER TABLE below (circular ref with ml_model_versions)
    model_version_id        BIGINT,

    started_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW(),
    completed_at            TIMESTAMPTZ,
    error_message           TEXT,
    notes                   TEXT,

    -- Expiry timestamp for Tier B retention.
    -- Set by the application at run creation: NOW() + ML_TRAINING_RUN_RETENTION_DAYS.
    -- sp_run_purge_cycle deletes rows where expires_at <= NOW() AND the run is not
    -- linked to the currently active model version.
    expires_at              TIMESTAMPTZ

);

CREATE INDEX idx_ml_training_runs_status    ON ml_training_runs (status);
CREATE INDEX idx_ml_training_runs_started   ON ml_training_runs (started_at DESC);
CREATE INDEX idx_ml_training_runs_expires   ON ml_training_runs (expires_at)
    WHERE expires_at IS NOT NULL;


-- ================================================================
-- TABLE 7: ml_model_versions
-- Records each trained model checkpoint with performance metrics
-- and a path to the serialized artifact in Azure Blob Storage.
-- Only one model version is active at a time (enforced by partial
-- unique index on is_active).
-- ================================================================
CREATE TABLE ml_model_versions (

    model_version_id        BIGSERIAL       PRIMARY KEY,
    version_tag             VARCHAR(50)     NOT NULL UNIQUE,

    training_run_id         BIGINT
                                REFERENCES ml_training_runs (training_run_id)
                                ON DELETE SET NULL,

    sample_count            INT,

    training_accuracy       NUMERIC(6,4),
    validation_accuracy     NUMERIC(6,4),
    precision_score         NUMERIC(6,4),
    recall_score            NUMERIC(6,4),
    f1_score                NUMERIC(6,4),

    -- Azure Blob Storage path to the serialized model file
    model_artifact_path     TEXT,

    is_active               BOOLEAN         NOT NULL DEFAULT FALSE,

    notes                   TEXT,
    trained_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW(),
    expires_at              TIMESTAMPTZ     NOT NULL

);

CREATE UNIQUE INDEX idx_ml_model_one_active
    ON ml_model_versions (is_active)
    WHERE is_active = TRUE;

CREATE INDEX idx_ml_model_trained_at        ON ml_model_versions (trained_at DESC);

-- Resolve circular FK between ml_training_runs and ml_model_versions.
-- ON DELETE SET NULL on both sides means:
--   • Deleting a model version NULLs the training run's model_version_id reference.
--   • Deleting a training run NULLs the model version's training_run_id reference.
-- This allows sp_run_purge_cycle to delete either artifact type independently
-- without FK violations, regardless of which expires first.
ALTER TABLE ml_training_runs
    ADD CONSTRAINT fk_training_runs_model_version
    FOREIGN KEY (model_version_id)
    REFERENCES ml_model_versions (model_version_id)
    ON DELETE SET NULL
    DEFERRABLE INITIALLY DEFERRED;


-- ================================================================
-- TABLE 8: ml_training_samples
-- Extracted feature vectors + outcome labels for ML model training.
-- Populated by the Python ML extraction step after each batch
-- completes. These records are the training dataset that allows
-- the pattern matching model to improve over time.
--
-- sample_type = 'match'    : sourced from match_results
-- sample_type = 'mismatch' : sourced from mismatch_results
--
-- outcome_label values:
--   'complete'       : perfect dollar match within date window
--   'fuzzy'          : within tolerance, score >= FUZZY_MIN_SCORE
--   'mismatch_bank'  : unmatched transaction from bank file
--   'mismatch_gl'    : unmatched transaction from GL file
--
-- Retention: 365 days from extracted_at (expires_at column).
-- NOTE: Created after ml_training_runs so the FK on training_run_id resolves.
-- ================================================================
CREATE TABLE ml_training_samples (

    sample_id               BIGSERIAL       PRIMARY KEY,
    batch_id                UUID            NOT NULL
                                REFERENCES import_batches (batch_id),

    -- Soft references to source records (no FK — records may be purged)
    match_id                BIGINT,         -- populated when sample_type = 'match'
    mismatch_id             BIGINT,         -- populated when sample_type = 'mismatch'

    sample_type             VARCHAR(10)     NOT NULL
                                CHECK (sample_type IN ('match', 'mismatch')),

    -- ---- Feature Columns ----------------------------------------
    bank_amount             NUMERIC(15,2),
    gl_amount               NUMERIC(15,2),
    amount_diff             NUMERIC(15,2),

    -- Signed days difference (negative = GL before bank, which is normal)
    days_diff               INT,

    -- Component scores
    amount_score            NUMERIC(5,2),
    date_score              NUMERIC(5,2),
    text_score              NUMERIC(5,2),
    composite_score         NUMERIC(5,2),

    -- Flags
    amount_flag             VARCHAR(10),
    date_flag               VARCHAR(10),
    is_batch_match          BOOLEAN,
    match_pass              SMALLINT,

    -- ---- Outcome Label ------------------------------------------
    outcome_label           VARCHAR(15)     NOT NULL,
    -- 'complete' | 'fuzzy' | 'mismatch_bank' | 'mismatch_gl'

    -- ---- ML Tracking --------------------------------------------
    -- ml_training_runs must be created before this table (see Table 6 above)
    training_run_id         BIGINT
                                REFERENCES ml_training_runs (training_run_id)
                                DEFERRABLE INITIALLY DEFERRED,

    extracted_at            TIMESTAMPTZ     NOT NULL DEFAULT NOW(),
    expires_at              TIMESTAMPTZ     NOT NULL

);

CREATE INDEX idx_ml_samples_batch_id        ON ml_training_samples (batch_id);
CREATE INDEX idx_ml_samples_outcome         ON ml_training_samples (outcome_label);
CREATE INDEX idx_ml_samples_expires         ON ml_training_samples (expires_at DESC);
CREATE INDEX idx_ml_samples_training_run    ON ml_training_samples (training_run_id)
    WHERE training_run_id IS NOT NULL;
CREATE INDEX idx_ml_samples_untrained       ON ml_training_samples (extracted_at)
    WHERE training_run_id IS NULL;


-- ================================================================
-- TABLE 9: purge_schedule
-- One row per (batch_id, target_table) pair.
-- Created automatically by sp_register_batch when a new batch
-- is uploaded. Drives the data lifecycle for every data tier.
-- ================================================================
CREATE TABLE purge_schedule (

    purge_id                BIGSERIAL       PRIMARY KEY,
    batch_id                UUID            NOT NULL
                                REFERENCES import_batches (batch_id),

    target_table            VARCHAR(30)     NOT NULL
                                CHECK (target_table IN (
                                    'bank_staging',
                                    'gl_staging',
                                    'match_results',
                                    'mismatch_results',
                                    'ml_training_samples'
                                )),

    retention_days          INT             NOT NULL CHECK (retention_days > 0),
    scheduled_purge_ts      TIMESTAMPTZ     NOT NULL,

    purge_status            VARCHAR(20)     NOT NULL DEFAULT 'pending'
                                CHECK (purge_status IN (
                                    'pending', 'in_progress', 'completed', 'failed'
                                )),

    rows_purged             INT,
    purge_executed_ts       TIMESTAMPTZ,
    error_message           TEXT,
    created_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW(),

    UNIQUE (batch_id, target_table)

);

CREATE INDEX idx_purge_schedule_due
    ON purge_schedule (scheduled_purge_ts)
    WHERE purge_status = 'pending';


-- ================================================================
-- TABLE 10: system_config
-- Runtime-configurable key-value parameters for the matching engine
-- and data lifecycle. All values are read at the start of each
-- batch run. Changes take effect on the next run with no
-- code deployment required.
-- ================================================================
CREATE TABLE system_config (

    config_key              VARCHAR(100)    PRIMARY KEY,
    config_value            TEXT            NOT NULL,

    data_type               VARCHAR(10)     NOT NULL DEFAULT 'string'
                                CHECK (data_type IN ('string', 'float', 'int', 'boolean')),

    description             TEXT,
    updated_at              TIMESTAMPTZ     NOT NULL DEFAULT NOW()

);


-- ================================================================
-- STORED PROCEDURE 1: sp_register_batch
-- ================================================================
CREATE OR REPLACE PROCEDURE sp_register_batch(
    p_batch_id          UUID,
    p_azure_oid         VARCHAR(100),
    p_bank_filename     VARCHAR(255),
    p_gl_filename       VARCHAR(255)
)
LANGUAGE plpgsql AS $$
DECLARE
    v_staging_days  INT;
    v_match_days    INT;
    v_ml_days       INT;
BEGIN
    SELECT config_value::INT INTO v_staging_days
        FROM system_config WHERE config_key = 'STAGING_RETENTION_DAYS';
    SELECT config_value::INT INTO v_match_days
        FROM system_config WHERE config_key = 'MATCH_RETENTION_DAYS';
    SELECT config_value::INT INTO v_ml_days
        FROM system_config WHERE config_key = 'ML_RETENTION_DAYS';

    -- GREATEST ensures the 365-day floor is enforced at schedule time, not just
    -- at execution time.  Without GREATEST, a misconfigured value below 365 would
    -- cause sp_execute_purge to raise an exception, leaving purge stuck at 'pending'.
    v_staging_days := GREATEST(COALESCE(v_staging_days, 365), 365);
    v_match_days   := GREATEST(COALESCE(v_match_days,   365), 365);
    v_ml_days      := GREATEST(COALESCE(v_ml_days,      365), 365);

    INSERT INTO import_batches (
        batch_id, created_by_azure_oid, bank_filename, gl_filename
    ) VALUES (
        p_batch_id, p_azure_oid, p_bank_filename, p_gl_filename
    );

    INSERT INTO purge_schedule (
        batch_id, target_table, retention_days, scheduled_purge_ts
    ) VALUES
        (p_batch_id, 'bank_staging',
            v_staging_days, NOW() + (v_staging_days || ' days')::INTERVAL),
        (p_batch_id, 'gl_staging',
            v_staging_days, NOW() + (v_staging_days || ' days')::INTERVAL),
        (p_batch_id, 'match_results',
            v_match_days,   NOW() + (v_match_days   || ' days')::INTERVAL),
        (p_batch_id, 'mismatch_results',
            v_match_days,   NOW() + (v_match_days   || ' days')::INTERVAL),
        (p_batch_id, 'ml_training_samples',
            v_ml_days,      NOW() + (v_ml_days      || ' days')::INTERVAL)
    ON CONFLICT (batch_id, target_table) DO NOTHING;

END;
$$;


-- ================================================================
-- STORED PROCEDURE 2: sp_execute_purge
-- ================================================================
CREATE OR REPLACE PROCEDURE sp_execute_purge(
    p_batch_id      UUID,
    p_target_table  VARCHAR(30)
)
LANGUAGE plpgsql AS $$
DECLARE
    v_purge_id          BIGINT;
    v_scheduled_ts      TIMESTAMPTZ;
    v_ml_status         VARCHAR(20);
    v_rows_purged       INT := 0;
    v_remaining         INT;
    v_upload_ts         TIMESTAMPTZ;
    v_hard_floor        TIMESTAMPTZ;
BEGIN
    SELECT purge_id, scheduled_purge_ts
      INTO v_purge_id, v_scheduled_ts
      FROM purge_schedule
     WHERE batch_id     = p_batch_id
       AND target_table = p_target_table
       AND purge_status = 'pending';

    IF NOT FOUND THEN
        RAISE EXCEPTION
            'sp_execute_purge: no pending purge for batch=% table=%',
            p_batch_id, p_target_table;
    END IF;

    IF NOW() < v_scheduled_ts THEN
        RAISE EXCEPTION
            'sp_execute_purge: purge for batch=% table=% not yet due (scheduled: %)',
            p_batch_id, p_target_table, v_scheduled_ts;
    END IF;

    -- Hard 365-day minimum retention constraint.
    -- Regardless of system_config values, no data may be purged before
    -- 365 days have elapsed from the batch upload timestamp.
    SELECT upload_ts INTO v_upload_ts
      FROM import_batches WHERE batch_id = p_batch_id;
    v_hard_floor := v_upload_ts + INTERVAL '365 days';
    IF NOW() < v_hard_floor THEN
        RAISE EXCEPTION
            'sp_execute_purge: hard 365-day retention minimum not yet elapsed '
            'for batch=% table=%. Earliest allowed purge: %',
            p_batch_id, p_target_table, v_hard_floor;
    END IF;

    IF p_target_table IN ('match_results', 'mismatch_results') THEN
        SELECT ml_extraction_status
          INTO v_ml_status
          FROM import_batches
         WHERE batch_id = p_batch_id;

        IF v_ml_status NOT IN ('completed', 'skipped') THEN
            RAISE EXCEPTION
                'sp_execute_purge: cannot purge % for batch=% — '
                'ml_extraction_status is "%". Must be "completed" or "skipped".',
                p_target_table, p_batch_id, v_ml_status;
        END IF;
    END IF;

    UPDATE purge_schedule
       SET purge_status = 'in_progress'
     WHERE purge_id = v_purge_id;

    IF    p_target_table = 'bank_staging' THEN
        DELETE FROM bank_staging        WHERE batch_id = p_batch_id;
    ELSIF p_target_table = 'gl_staging' THEN
        DELETE FROM gl_staging          WHERE batch_id = p_batch_id;
    ELSIF p_target_table = 'match_results' THEN
        DELETE FROM match_results       WHERE batch_id = p_batch_id;
    ELSIF p_target_table = 'mismatch_results' THEN
        DELETE FROM mismatch_results    WHERE batch_id = p_batch_id;
    ELSIF p_target_table = 'ml_training_samples' THEN
        DELETE FROM ml_training_samples WHERE batch_id = p_batch_id;
    ELSE
        RAISE EXCEPTION 'sp_execute_purge: unknown target_table "%"', p_target_table;
    END IF;

    GET DIAGNOSTICS v_rows_purged = ROW_COUNT;

    UPDATE purge_schedule
       SET purge_status      = 'completed',
           rows_purged       = v_rows_purged,
           purge_executed_ts = NOW()
     WHERE purge_id = v_purge_id;

    SELECT COUNT(*)
      INTO v_remaining
      FROM purge_schedule
     WHERE batch_id     = p_batch_id
       AND purge_status <> 'completed';

    IF v_remaining = 0 THEN
        UPDATE import_batches
           SET lifecycle_status = 'purged',
               updated_at       = NOW()
         WHERE batch_id = p_batch_id;
    END IF;

END;
$$;


-- ================================================================
-- STORED PROCEDURE 3: sp_activate_model_version
-- ================================================================
CREATE OR REPLACE PROCEDURE sp_activate_model_version(
    p_model_version_id  BIGINT
)
LANGUAGE plpgsql AS $$
BEGIN
    UPDATE ml_model_versions SET is_active = FALSE WHERE is_active = TRUE;

    UPDATE ml_model_versions
       SET is_active = TRUE
     WHERE model_version_id = p_model_version_id;

    IF NOT FOUND THEN
        RAISE EXCEPTION
            'sp_activate_model_version: model_version_id % not found',
            p_model_version_id;
    END IF;
END;
$$;


-- ================================================================
-- STORED PROCEDURE 4: sp_run_purge_cycle
--
-- Bulk purge worker called by the Azure Scheduler on a quarterly
-- (90-day) basis.  Processes all eligible purge work in a single
-- invocation across both data tiers:
--
--   Phase 1 — Tier A batch purges
--     Iterates every pending purge_schedule entry whose
--     scheduled_purge_ts has elapsed AND whose parent batch has
--     passed the 365-day hard floor.  Calls sp_execute_purge for
--     each.  Individual failures are caught, written back to
--     purge_schedule as 'failed', and do not abort the rest of
--     the cycle.
--
--   Phase 2 — Tier B ML training run purge
--     Deletes ml_training_runs rows where expires_at <= NOW(),
--     UNLESS the run is linked to the currently active model version.
--     ON DELETE SET NULL on ml_model_versions.training_run_id means
--     deleting a run automatically NULLs the model's back-reference.
--
--   Phase 3 — Tier B ML model version purge
--     Deletes inactive (is_active = FALSE) ml_model_versions rows
--     where expires_at <= NOW().  The active model is never deleted.
--     ON DELETE SET NULL on ml_training_runs.model_version_id means
--     any remaining training run references are NULLed automatically.
--
-- Note: No hard 365-day floor applies to Tier B.  expires_at is the
-- sole expiry signal for ml_model_versions and ml_training_runs.
-- ================================================================
CREATE OR REPLACE PROCEDURE sp_run_purge_cycle()
LANGUAGE plpgsql AS $$
DECLARE
    v_rec               RECORD;
    v_purge_count       INT := 0;
    v_error_count       INT := 0;
    v_rows              INT := 0;
BEGIN

    -- ----------------------------------------------------------------
    -- Phase 1: Tier A — process all due batch-level purge_schedule entries
    -- ----------------------------------------------------------------
    FOR v_rec IN
        SELECT ps.batch_id,
               ps.target_table
        FROM   purge_schedule   ps
        JOIN   import_batches   ib ON ib.batch_id = ps.batch_id
        WHERE  ps.purge_status       = 'pending'
          AND  ps.scheduled_purge_ts <= NOW()
          AND  ib.upload_ts + INTERVAL '365 days' <= NOW()
        ORDER BY ps.scheduled_purge_ts
    LOOP
        -- Each call runs in its own implicit savepoint (PL/pgSQL EXCEPTION block).
        -- A failure on one entry is recorded and the loop continues.
        BEGIN
            CALL sp_execute_purge(v_rec.batch_id, v_rec.target_table);
            v_purge_count := v_purge_count + 1;
        EXCEPTION WHEN OTHERS THEN
            UPDATE purge_schedule
               SET purge_status  = 'failed',
                   error_message = SQLERRM
             WHERE batch_id      = v_rec.batch_id
               AND target_table  = v_rec.target_table
               AND purge_status  = 'pending';
            v_error_count := v_error_count + 1;
        END;
    END LOOP;

    -- ----------------------------------------------------------------
    -- Phase 2: Tier B — delete expired ML training runs.
    -- Exempt: runs linked to the currently active model version.
    -- ON DELETE SET NULL on ml_model_versions.training_run_id handles
    -- any back-references automatically.
    -- ----------------------------------------------------------------
    DELETE FROM ml_training_runs
     WHERE expires_at IS NOT NULL
       AND expires_at <= NOW()
       AND (model_version_id IS NULL
            OR model_version_id NOT IN (
                SELECT model_version_id
                FROM   ml_model_versions
                WHERE  is_active = TRUE
            ));

    GET DIAGNOSTICS v_rows = ROW_COUNT;

    -- ----------------------------------------------------------------
    -- Phase 3: Tier B — delete expired inactive ML model versions.
    -- The active model (is_active = TRUE) is never deleted here.
    -- ON DELETE SET NULL on ml_training_runs.model_version_id handles
    -- any residual training-run back-references automatically.
    -- ----------------------------------------------------------------
    DELETE FROM ml_model_versions
     WHERE is_active  = FALSE
       AND expires_at <= NOW();

END;
$$;


-- ================================================================
-- SEED DATA: system_config
--
-- All matching thresholds, scoring weights, retention windows,
-- and ML parameters are stored here. No transaction-type codes
-- or institution-specific terminology is included — this schema
-- is designed to support any client without modification.
--
-- To adjust behaviour for a specific deployment, UPDATE the
-- relevant rows below. Changes take effect on the next batch run.
-- ================================================================
INSERT INTO system_config (config_key, config_value, data_type, description) VALUES

-- ---- Scoring weights (must sum to 1.0) -------------------------
('AMOUNT_WEIGHT',               '0.525',    'float',
    'Weight of the amount component in the composite score (52.5%).'),
('DATE_WEIGHT',                 '0.425',    'float',
    'Weight of the date component in the composite score (42.5%).'),
('TEXT_WEIGHT',                 '0.05',     'float',
    'Weight of the text component in the composite score (5%). '
    'Text covers description, document reference, and document number combined. '
    'When a field is missing, a neutral score of 75 is used instead of 0 '
    'so absent references do not unfairly penalise otherwise strong matches.'),

-- ---- Amount scoring thresholds ---------------------------------
('AMOUNT_ROUNDING_THRESHOLD',   '1.00',     'float',
    'Absolute dollar difference below which a discrepancy is treated as a '
    'rounding artifact. Receives amount_flag = "rounding". Default: $1.00.'),
('AMOUNT_SOFT_FLAG_THRESHOLD',  '100.00',   'float',
    'Absolute dollar difference at or above this value triggers amount_flag = "soft". '
    'Below AMOUNT_HARD_FLAG_THRESHOLD. Default: $100.00.'),
('AMOUNT_HARD_FLAG_THRESHOLD',  '1000.00',  'float',
    'Absolute dollar difference at or above this value triggers amount_flag = "hard". '
    'Pairs with a hard flag are unlikely to be correct matches. Default: $1,000.00.'),

-- ---- Date scoring thresholds -----------------------------------
('COMPLETE_MATCH_MAX_DAYS',     '5',        'int',
    'Maximum calendar days between GL date (before bank date) for a match to be '
    'classified as "complete". GL must be before or equal to bank date. Default: 5.'),
('FUZZY_MATCH_MAX_DAYS',        '14',       'int',
    'Maximum calendar days difference for a match to qualify as "fuzzy". '
    'Pairs beyond this threshold are treated as no-match. Default: 14.'),
('GL_AFTER_BANK_MAX_DAYS',      '5',        'int',
    'Maximum BUSINESS days GL date may fall AFTER the bank date before the soft-flag '
    'zone ends and the hard-flag zone begins. Scored in business days (weekends excluded) '
    'so that Fri→Mon (1 business day) is treated as within the normal posting window. '
    'Default: 5.'),
('DATE_SOFT_FLAG_DAYS',         '5',        'int',
    'Calendar days beyond COMPLETE_MATCH_MAX_DAYS at which date_flag = "soft" applies. '
    'Range: COMPLETE_MATCH_MAX_DAYS < days <= DATE_SOFT_FLAG_DAYS + COMPLETE_MATCH_MAX_DAYS.'),
('DATE_HARD_FLAG_DAYS',         '10',       'int',
    'Calendar days threshold at which date_flag escalates to "hard". '
    'Range: beyond DATE_SOFT_FLAG_DAYS boundary up to FUZZY_MATCH_MAX_DAYS.'),

-- ---- Amount-based date window extension (tiered) ---------------
-- When enabled, larger transactions receive a wider complete-match date window
-- to account for longer settlement times on high-value transfers.
-- Set ENABLE_TIERED_DATE_WINDOW = 'false' to use flat COMPLETE_MATCH_MAX_DAYS for all.
('ENABLE_TIERED_DATE_WINDOW',   'false',    'boolean',
    'If true, larger transactions receive a wider complete-match date window. '
    'If false, COMPLETE_MATCH_MAX_DAYS applies to all transaction sizes.'),
('DATE_TIER1_AMOUNT',           '10000.00', 'float',
    'Transactions above this amount use DATE_TIER1_MAX_DAYS as the complete-match window.'),
('DATE_TIER2_AMOUNT',           '100000.00','float',
    'Transactions above this amount use DATE_TIER2_MAX_DAYS as the complete-match window.'),
('DATE_TIER1_MAX_DAYS',         '7',        'int',
    'Complete-match date window for transactions between DATE_TIER1_AMOUNT and DATE_TIER2_AMOUNT.'),
('DATE_TIER2_MAX_DAYS',         '10',       'int',
    'Complete-match date window for transactions above DATE_TIER2_AMOUNT.'),

-- ---- Match classification thresholds ---------------------------
('FUZZY_MIN_SCORE',             '85.0',     'float',
    'Minimum composite score (0–100) for a pair to be classified as a fuzzy match. '
    'Below this threshold the pair is treated as no-match. Default: 85.0.'),

-- ---- Batch / aggregation matching ------------------------------
('BATCH_MAX_GL_ENTRIES',        '10',       'int',
    'Maximum number of GL rows the engine will attempt to combine when searching '
    'for a batch total that matches a single bank entry. Higher values increase '
    'accuracy but also computation time. Default: 10.'),
('BATCH_MAX_DATE_SPAN_DAYS',   '7',        'int',
    'Maximum calendar-day spread permitted across the GL entries within a single '
    'batch combination (Pass 3 Strategy 2).  Combinations whose earliest and '
    'latest GL dates are more than this many days apart are rejected, preventing '
    'coincidental dollar-sum matches across unrelated transactions from being '
    'accepted as a legitimate batch.  Default: 7.'),

-- ---- Data retention windows (days) ----------------------------
-- All tiers are locked at 365 days (1 year) — hard constraint.
-- sp_execute_purge enforces a 365-day minimum at execution time
-- regardless of what these values are set to.
('STAGING_RETENTION_DAYS',      '365',      'int',
    'Days to retain bank_staging and gl_staging rows after batch upload. '
    'Hard minimum: 365 days. Must not be set below 365.'),
('MATCH_RETENTION_DAYS',        '365',      'int',
    'Days to retain match_results and mismatch_results after batch upload. '
    'Hard minimum: 365 days. Must not be set below 365.'),
('ML_RETENTION_DAYS',           '365',      'int',
    'Days to retain ml_training_samples after extraction. '
    'Hard minimum: 365 days. Must not be set below 365.'),

-- ---- ML pipeline -----------------------------------------------
('ML_TRAINING_THRESHOLD',       '500',      'int',
    'Minimum number of untrained ml_training_samples before an automatic '
    'training run is triggered.'),

-- ---- ML artifact retention (Tier B — 90-day default) -----------
-- These govern how long ML artifacts (model checkpoints, training run logs)
-- are kept after creation.  Unlike Tier A transactional data, these have no
-- 365-day hard floor.  The active model version and the training run that
-- produced it are always exempt from automatic deletion regardless of these values.
('ML_MODEL_RETENTION_DAYS',     '90',       'int',
    'Days to retain inactive ml_model_versions rows after trained_at. '
    'The currently active model version is never automatically purged. '
    'Enforced by sp_run_purge_cycle. Default: 90 (one quarter).'),
('ML_TRAINING_RUN_RETENTION_DAYS', '90',    'int',
    'Days to retain ml_training_runs rows after completed_at. '
    'Training runs linked to the currently active model version are exempt. '
    'Set by the application as NOW() + ML_TRAINING_RUN_RETENTION_DAYS in the '
    'expires_at column at run creation. Enforced by sp_run_purge_cycle. Default: 90.'),

-- ---- Holiday / live calendar -----------------------------------
('HOLIDAY_COUNTRY',              'US',       'string',
    'ISO 3166-1 alpha-2 country code used for public-holiday lookups when '
    'the Python `holidays` library is installed (pip install holidays). '
    'Business-day calculations exclude both weekends and public holidays for '
    'the specified country.  Set to empty string to disable holiday exclusion. '
    'Examples: US, GB, CA, AU, DE.'),
('HOLIDAY_SUBDIVISION',          '',         'string',
    'Optional state / province / subdivision code for country-specific '
    'regional holidays.  Leave blank to use national holidays only. '
    'Examples: NY (New York), CA (California), ON (Ontario, Canada). '
    'Only active when HOLIDAY_COUNTRY is set and the holidays library is installed.');


-- ================================================================
-- TABLE 11: login_activity
-- SOX Compliance — immutable audit log of every authentication
-- event for every user.  Records are NEVER deleted or updated;
-- the table grows indefinitely to support audit trails.
--
-- event_type values:
--   login_success  : user authenticated successfully via Azure Entra ID
--   login_failure  : authentication attempt rejected (wrong credentials,
--                    token expired, MFA failure, etc.)
--   logout         : user explicitly ended their session
--   token_refresh  : silent token renewal (background event)
--   session_expired: server-side session timed out without explicit logout
--
-- SOX relevance:
--   Sarbanes-Oxley Section 404 requires that access to financial data
--   is logged, traceable, and tamper-evident.  This table provides the
--   authoritative record of who accessed the reconciliation system and when.
--   All rows are INSERT-only — no UPDATE or DELETE is permitted on this
--   table under normal operation (enforce via row-level security or
--   application-layer policy).
-- ================================================================
CREATE TABLE login_activity (

    activity_id             BIGSERIAL       PRIMARY KEY,

    -- Azure Entra ID Object ID — stable identifier across name/email changes
    azure_oid               VARCHAR(100)    NOT NULL,

    -- Human-readable identifiers captured at time of event (may change over time)
    user_email              VARCHAR(255),
    user_display_name       VARCHAR(255),

    -- Type of authentication event
    event_type              VARCHAR(20)     NOT NULL
                                CHECK (event_type IN (
                                    'login_success',
                                    'login_failure',
                                    'logout',
                                    'token_refresh',
                                    'session_expired'
                                )),

    -- ISO 639-1 client locale, if available (e.g. en-US)
    client_locale           VARCHAR(10),

    -- Network context (collected from the HTTP request at the app layer)
    ip_address              INET,
    user_agent              TEXT,

    -- Azure / OIDC token metadata (aids forensic investigation)
    -- jti  = JWT ID claim — unique token identifier
    -- iat  = issued-at Unix timestamp from the token
    -- exp  = expiry Unix timestamp from the token
    jwt_jti                 VARCHAR(255),
    jwt_iat                 TIMESTAMPTZ,
    jwt_exp                 TIMESTAMPTZ,

    -- For login_failure events: machine-readable reason code
    -- e.g. 'invalid_token', 'token_expired', 'mfa_required', 'account_disabled'
    failure_reason          VARCHAR(100),

    -- Wall-clock timestamp of the event (always UTC)
    event_ts                TIMESTAMPTZ     NOT NULL DEFAULT NOW(),

    -- Batch being accessed at the time of the event (optional — may be NULL
    -- for events that occur outside a reconciliation run, e.g. dashboard login)
    batch_id                UUID
                                REFERENCES import_batches (batch_id)
                                ON DELETE SET NULL

);

-- Optimise per-user lookups (audit queries, access reviews)
CREATE INDEX idx_login_activity_azure_oid   ON login_activity (azure_oid);

-- Optimise time-range queries (compliance reports, forensic investigations)
CREATE INDEX idx_login_activity_event_ts    ON login_activity (event_ts DESC);

-- Optimise event-type filtering (e.g. "show all failures in the last 30 days")
CREATE INDEX idx_login_activity_event_type  ON login_activity (event_type);

-- Optimise JWT token lookups (detect token replay attacks)
CREATE INDEX idx_login_activity_jwt_jti     ON login_activity (jwt_jti)
    WHERE jwt_jti IS NOT NULL;

-- NOTE: No trigger for updated_at — this table is INSERT-only.
-- No sp_execute_purge entry — login_activity is retained indefinitely for SOX.
COMMENT ON TABLE login_activity IS
    'SOX compliance audit log. INSERT-only. Never purged. '
    'Records every authentication event for every Azure Entra ID user.';
