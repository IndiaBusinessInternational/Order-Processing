# Order-Processing v15.31

v15.31 (31 Dec 2026): BlueOwl added as a platform, picked by hand. Its Order ID is required and the courier is chosen from the label (BlueOwl arranges it). Typing "| SKU: <seller SKU>" after the product name finds the saved stock link. Label reading waits for the first real BlueOwl label.

v15.30 (29 Dec 2026): several products in one order fill in by themselves. A joined order title is split and each product is looked up by its own saved link, so each comes off its own shelf; if the pieces do not add up to Qty Sold nothing is deducted.

v15.29 (27 Dec 2026): a round QR label for every parcel. New field "Number of Parcels"; after Save the labels wait under "Package Labels" and print 80 to an A4 sticker sheet (2 per parcel: OUTSIDE on the box, INSIDE on the product cover; ibi-label.js). The QR holds only a short code (serial number, parcel number, 5 check letters), nothing about the buyer. IBI Returns Logger scans it and, signed in, reads the order from the backend. A serial number is never given out twice.

v15.28 (22 Dec 2026): a renamed listing keeps its stock shelf. The backend also finds the link by ASIN or seller SKU (_StockMap keys starting id:), and ignores the Free Size ending Meesho adds. The exact title still wins; a wrong pack or an unknown item still asks.

v15.27 (21 Dec 2026): Scan button for the IBI-00001 labels (ibi-scan.js: phone camera, hand scanner or typing). It fills the product or checks it against the order. A wrong product gives a red alert with sound and the order cannot be saved until the right one is scanned or the Owner PIN accepts it; stock then comes off the item sent, for that order only.

v15.26 (14 Dec 2026): Bazaar.in orders pre-select Delhivery (first order 13 Dec; Bazaar.in pays the courier). Staff can still change it.

v15.24 (7 Dec 2026): Stock panel "Send a different size (this order only)" for stone diyas. Staff pick the size actually packed; this order's units come off that size, the order row's Stock Updated note says "SENT INSTEAD OF ...", and the listing keeps its own stock link for the next order. Needs GAS v15.24 (ping feature "swap"); with an older script the option stays hidden.

v15.23 (6 Dec 2026): the seller SKU separates variants that share one listing title and states the pack.


v15.18 (6 Nov 2026): MyStore.in and IndiaMart added; the courier is chosen from the label, the Order ID is required.


v15.17 (6 Nov 2026): JioMart Logistics removed from the courier list. JioMart orders go by Delhivery (Founder).


v15.16 (6 Nov 2026): IBI Website orders can record ST Courier (pre-set, not locked) and need their Order ID. JioMart pre-sets Delhivery, as on its first real label; staff change it if the label names another courier.

v15.14 (27 Oct 2026): Share icon in the top bar is cyan (it was dark on the black bar).

v15.13 (27 Oct 2026): WhatsApp link preview uses a 1200x630 JPEG banner (og-banner.jpg, image/jpeg); new "Share this app" button in the top bar.

v15.12 (19 Oct 2026): courier option renamed "Bazaar.in Shipping" (never a bare "Bazaar": Amazon Bazaar and Bazaar.in are different).

v15.11 (19 Oct 2026): JioMart platform (same pattern as Bazaar.in: Order ID required, courier pre-set to JioMart Logistics).

v15.10 (19 Oct 2026): Bazaar.in platform (manual entry, Order ID required, courier pre-set to Bazaar Shipping); edge to edge on all screens.
Inputs for Order processing details uploaded and stored
