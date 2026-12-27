-- ############################################################################################
-- HOW OFTEN A COLLECTION'S PAGE WAS OPENED (owner request, 2026-11-29: "View times - how many times have its collection
-- index page been loaded", a column of "All collections"; server 18.2.0):
--
--   collections.view_count             counted up by one each time the collection's own page is shown to anybody but the
--                                      administrator (CollectionFlows.CountViewAsync) - never its pictures, its ZIP, the
--                                      page saying it is not shared at the moment, or a deleted one's. Kept on a deleted
--                                      collection's row, so the views of every collection ever shared can be added up. 0 for
--                                      every collection shared before 18.2.0, as nothing was counted until then.
--
-- READ 0001_initial.sql's header before editing this. Once applied, this file is history.
-- ############################################################################################

ALTER TABLE collections
    ADD COLUMN view_count INT UNSIGNED NOT NULL DEFAULT 0 AFTER oscilloscopes_json;
