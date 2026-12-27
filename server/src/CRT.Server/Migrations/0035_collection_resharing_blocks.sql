-- ############################################################################################
-- A COLLECTION THE ADMINISTRATOR TAKES DOWN FOR GOOD (owner request, 2026-11-30: "when I as admin delete a collection, then I
-- would like an option of NOT allowing the user to reshare this again, as it might then have violated something, since I am
-- deleting it"; server 20.0.0 - CollectionFlows.DeleteFromWebAsync):
--
--   collections.resharing_blocked_utc  set as the administrator deletes it with "Do not allow it to be shared again" - its key
--                                      may make no collection again (CollectionFlows.CreateAsync), and its page answers the
--                                      CRT that shared it that it may not be shared again (CollectionRules.TakenDownForGood).
--                                      NULL for every other collection, deleted or not.
--
--   collection_blocked_captures        each capture such a collection showed, by checksum: no collection, under any key, may
--                                      show it again - "Share" with one of them is refused, naming it. A capture's pinout
--                                      drawing is NEVER listed: it is CRT's own drawing of a chip, the same for everybody
--                                      capturing that chip. Kept for good, through the data reset too - it is the
--                                      administrator's decision on what was shown, not anybody's contribution.
--
-- READ 0001_initial.sql's header before editing this. Once applied, this file is history.
-- ############################################################################################

ALTER TABLE collections
    ADD COLUMN resharing_blocked_utc DATETIME(3) NULL AFTER view_count;

CREATE TABLE collection_blocked_captures (
    sha256         CHAR(64)     NOT NULL,
    collection_id  CHAR(12)     NOT NULL,
    blocked_utc    DATETIME(3)  NOT NULL,

    PRIMARY KEY (sha256)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
