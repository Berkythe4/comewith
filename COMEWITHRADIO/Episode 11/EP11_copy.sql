-- Ep 11 (SHOW 15) copy, Keith 2026-12-24: Option 1 (KRNeY's notes) + Merry Christmas. Station stays 'planned'.
begin;
update sc_playlists set
  name = 'Come With NYC Radio Ep11',
  desc_public = $c$Come With NYC Radio Ep11, mixed by KRNeY. Merry Christmas from all of us at Come With!

KRNeY's picks:
Top track: Timmy Trumpet - In My Head. "I really love a nice chill liquid DnB track with beautiful piano chords and a meaningful lyric anyone can connect with."
New discovery: Objekt - Bad Apples. "Incredible production, crisp snares and a nice deep, heavy-hitting bass line come together in this darker, high-energy track."
Top tier vibes: Polo & Pan - Ani Kuni, "a really feel-good, uplifting tropical tune with a simple, catchy, anthemic vocal," and Ian Asher - All Good Things (Come To An End), "a beautifully sad-happy tune that just hits you in the feels, reminding you of how great and temporary things in life can be."

Catch them live: Timmy Trumpet at Marquee tonight (12/24), Objekt at Nowadays on New Year's Eve, Polo & Pan at Knockdown Center 1/1, and Ian Asher at Terminal 5 1/2.

Merry Christmas, PlugIN and COMEWITH!$c$,
  desc_sc = $c$Come With NYC Radio Ep11, mixed by KRNeY. Merry Christmas from all of us at Come With!

KRNeY's picks:
Top track: Timmy Trumpet - In My Head. "I really love a nice chill liquid DnB track with beautiful piano chords and a meaningful lyric anyone can connect with."
New discovery: Objekt - Bad Apples. "Incredible production, crisp snares and a nice deep, heavy-hitting bass line come together in this darker, high-energy track."
Top tier vibes: Polo & Pan - Ani Kuni, "a really feel-good, uplifting tropical tune with a simple, catchy, anthemic vocal," and Ian Asher - All Good Things (Come To An End), "a beautifully sad-happy tune that just hits you in the feels, reminding you of how great and temporary things in life can be."

Catch them live: Timmy Trumpet at Marquee tonight (12/24), Objekt at Nowadays on New Year's Eve, Polo & Pan at Knockdown Center 1/1, and Ian Asher at Terminal 5 1/2.

www.comewith.org/radio

100% tracks from artists with NYC shows coming up, with a track list that includes show date, venue, and cost.

Create a Come With account and you can save the tracks you like.

Next episode: Thursday 1/7, mixed by Berky.

Merry Christmas, PlugIN and COMEWITH!

CWR EP.11 Tracklist
0:00 Imogen Heap, HEYZ - Hide And Seek (HEYZ Flip)
1:18 Ian Asher - Runaway (U & I)
3:02 SAN PACHO - Bootay
6:02 Y2K - Wawawa
8:44 Natte Visstick, Vieze Asbak, Mr. Polska - Polska Jumpstyle (Yellow Claw Trap Remix)
9:53 Yellow Claw, REXY=DEXY - KAMIKAZE
11:20 Timmy Trumpet - Drinking To Forget You (feat. CERES)
13:14 Ian Asher - Way Too Self Aware
15:31 Timmy Trumpet - In My Head
17:38 Objekt - Bad Apples
20:08 Tony Touch - The Piece Maker (feat. Gang Starr)
22:46 Tony Touch - What's That? [Que Eso?] (feat. De La Soul & Mos Def)
25:02 Hanumankind, Kumarion - Big Dawgs Want It (HEYZ Shift)
26:13 Kyson, Urulu - I've Got You (Urulu Reinterpretation)
28:57 Polo & Pan - Jiminy
30:32 &ME - L.I.F.E
32:46 Macchiatto, Galcher Lustwerk - Let's Go
35:32 Donato Dozzy - Aquatica
37:18 The Knocks - No Requests (Extended Mix)
39:45 Danny Tenaglia - Move That Body
42:20 Deborah Cox - Nobody's Supposed To Be Here (Hex Hector Dance Mix)
44:28 SOSA - Bugbeat (Extended Mix)
45:45 Nicole Moudaber - Body and Soul
46:58 Nicole Moudaber - Slap Back
49:02 Patrick Topping - All the DJs
50:30 Anti Up - Right Now (San Pacho Remix)
52:29 Polo & Pan - Ani Kuni
54:23 Rinzen - Come Back 2 Me
55:23 Ian Asher - All Good Things (Come To An End)
57:50 Justin Timberlake - Rock Your Body (Twin Diplomacy Remix)

#ComeWithNYC #ComeWithRadio #NYCRadio #DJMix #KRNeY #MerryChristmas #NYCNightlife #BrooklynNightlife #NYE #TimmyTrumpet #Objekt #PoloAndPan #IanAsher #DnB #HouseMusic$c$
where station_no = 15 and status = 'planned'
returning station_no, name, length(desc_public) pub_len, length(desc_sc) sc_len;
commit;
