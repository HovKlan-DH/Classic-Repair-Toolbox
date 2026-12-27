-- ############################################################################################
-- A LINK TO A DEEP CAPTURE AS IT IS REPLAYED (owner request, 2026-12-08: ""Copy link" on an opened deep scan should link directly
-- to the view (zoom level, time, selection etc.) ... save that as a short-link for the collection, so the URL does not get
-- cramped"; server 23.1.0; CollectionViewLinks):
--
--   collection_view_links.code              the link's own part, "<site>/collections/<id>/v/<code>" - 8 letters and digits
--                                           (CollectionViewLinks.NewCode), unique over every collection.
--   collection_view_links.collection_id     the collection it is of - its links go when it is deleted, swept or reset.
--   collection_view_links.recording_sha256  the deep capture, by its recording's checksum (collection_images.recording_sha256):
--                                           the capture's anchor is worked out from it as the link is opened, so a capture
--                                           moved on the page keeps its links.
--   collection_view_links.view_text         CRT.Data's RecordingView as text, written anew by the server, and the part of its
--                                           time selected ("selectFrom; selectTo") - never what was sent as it was sent.
--   collection_view_links.view_hash         the SHA-256 of view_text: one view of a capture, one link.
--   collection_view_links.created_utc       when it was made.
--
-- At most CollectionViewLinks.MaximumPerCollection a collection - anybody reading its page may make one.
--
-- READ 0001_initial.sql's header before editing this. Once applied, this file is history.
-- ############################################################################################

CREATE TABLE collection_view_links (
    code              CHAR(8)       NOT NULL,
    collection_id     CHAR(12)      NOT NULL,
    recording_sha256  CHAR(64)      NOT NULL,
    view_text         VARCHAR(400)  NOT NULL,
    view_hash         CHAR(64)      NOT NULL,
    created_utc       DATETIME(3)   NOT NULL,

    PRIMARY KEY (code),
    UNIQUE KEY ux_collection_view_links_view (collection_id, recording_sha256, view_hash)
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;
