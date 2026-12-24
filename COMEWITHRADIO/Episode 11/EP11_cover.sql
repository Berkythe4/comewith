-- Ep 11 (SHOW 15): holiday cover (lime Merry Christmas, red COME WITH! logo), Keith 2026-12-24.
begin;
update sc_playlists set cover_url = 'https://yaytdosxfhcqatmhctzk.supabase.co/storage/v1/object/public/radio-mixes/covers/357963b9-ab91-4e15-8d70-369ddb5d32ae_1798146686598.jpg'
where station_no = 15 and cover_url is null
returning station_no, cover_url;
commit;
