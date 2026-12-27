-- ############################################################################################
-- A CAPTURE'S OWN HEADLINE, AND A PAGE KEPT TO THE END OF ITS LAST DAY (owner requests, 2026-11-29; server 18.1.0):
--
--   collection_images.headline         one line typed on the capture in CRT's collection window ("For each image, then do
--                                      have an editable headline"), shown over it on its page. NULL for none - the page then
--                                      heads it by its component. As long as a collection's title may be (CollectionRules
--                                      .MaximumHeadlineLength), in a column as wide as title's.
--
--   collections.delete_at_utc          "if the deletion date says 2026-Nov-20, then it should be deleted at earliest at
--                                      2026-Nov-21": every date is the midnight after the day it names since 18.1.0
--                                      (CollectionRules.DeleteAt, AtTheEndOfItsDay). The collections still live whose date
--                                      is some moment of a day are moved to the midnight after it here - the date their page
--                                      says stays the same, and they go once that day has ended.
--
-- READ 0001_initial.sql's header before editing this. Once applied, this file is history.
-- ############################################################################################

ALTER TABLE collection_images
    ADD COLUMN headline VARCHAR(200) NULL AFTER pinout_sha256;

UPDATE collections
SET delete_at_utc = CAST(DATE(delete_at_utc) + INTERVAL 1 DAY AS DATETIME(3))
WHERE deleted_utc IS NULL
  AND delete_at_utc <> CAST(DATE(delete_at_utc) AS DATETIME(3));
