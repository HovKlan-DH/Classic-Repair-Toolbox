-- ############################################################################################
-- A DEEP CAPTURE IN A COLLECTION (owner request, 2026-12-03: "extend this also to the "oscilloscope collections", so please give
-- the user a possibility to do an image capture or a "deep capture""; server 21.1.0):
--
--   collection_images.recording_sha256  the deep capture's recording (CRT.Data's OscilloscopeRecording), by checksum - uploaded
--                                       as a capture is (collection_uploads, its width and height 0) and kept beside the
--                                       pictures as "<ab>/<sha256>.crtrec" (CollectionFiles). The page replays it. NULL for an
--                                       image capture.
--
--   collection_images.recording_view    the view the capture's picture is drawn by and the replay begins with
--                                       (CRT.Data's RecordingView as text). NULL as captured.
--
-- A collection the administrator deletes for good has its recordings listed among collection_blocked_captures too (0035): the
-- picture of a recording is drawn anew by each view chosen for it.
--
-- READ 0001_initial.sql's header before editing this. Once applied, this file is history.
-- ############################################################################################

ALTER TABLE collection_images
    ADD COLUMN recording_sha256 CHAR(64) NULL AFTER headline,
    ADD COLUMN recording_view VARCHAR(400) NULL AFTER recording_sha256;
