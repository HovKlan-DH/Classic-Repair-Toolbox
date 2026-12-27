-- ############################################################################################
-- THE COLLECTIONS' LIMITS WITH NO ACCOUNT (code reviews, 2026-11-28; server 18.0.0) - what 17.0.0's 0031 left out, as eight
-- review rounds found it:
--
--   ix_collections_created             everybody's day of new collections (CollectionFlows.MaximumNewCollectionsPerDayFromEverybody).
--
--   collection_uploads.first_uploaded_utc
--                                      when the key FIRST sent the picture - uploaded_utc moves to every send again (the
--                                      sweep's day), so the day's limits count by this one, never a picture twice. Set from
--                                      uploaded_utc for the rows kept.
--   ix_collection_uploads_connection   made again on (connection, first_uploaded_utc) - the connection's day.
--   ix_collection_uploads_first        everybody's day of new pictures (CollectionFlows.MaximumUploadBytesPerDayFromEverybody).
--
--   collections.connection,            set to NULL by the hourly sweep a day on (CollectionFlows.ConnectionKept): nothing needs
--   collection_uploads.connection      them longer. A connection is an IPv4 address or, since 18.0.0, an IPv6 /56 (a household -
--                                      CollectionFlows.ConnectionOf); the /64s 17.0.0 stored are forgotten by the sweep a day on.
--
-- *** A LOCKED ACCOUNT'S COLLECTIONS STAY OFFLINE. *** Until 17.0.0 a collection whose account was locked, or gone, was shown
-- to nobody but the administrator - and 17.0.0 asks no account any more, so they came back online. Each of those still live has
-- its sharing stopped here, as its owner's "Stop sharing" would: the administrator sees it, everybody else that it is not
-- shared at the moment, and it goes at its date.
--
-- READ 0001_initial.sql's header before editing this. Once applied, this file is history.
-- ############################################################################################

ALTER TABLE collections
    ADD KEY ix_collections_created (created_utc);

ALTER TABLE collection_uploads
    ADD COLUMN first_uploaded_utc DATETIME(3) NULL AFTER uploaded_utc;

UPDATE collection_uploads SET first_uploaded_utc = uploaded_utc;

ALTER TABLE collection_uploads
    MODIFY COLUMN first_uploaded_utc DATETIME(3) NOT NULL,
    DROP KEY ix_collection_uploads_connection,
    ADD KEY ix_collection_uploads_connection (connection, first_uploaded_utc),
    ADD KEY ix_collection_uploads_first (first_uploaded_utc);

UPDATE collections
SET unshared_utc = UTC_TIMESTAMP(3)
WHERE deleted_utc IS NULL
  AND unshared_utc IS NULL
  AND account_id IS NOT NULL
  AND account_id NOT IN (SELECT id FROM accounts WHERE is_locked = 0);
