/*
================================================================================
  CHANNEL MAPPING TABLE
================================================================================
  Purpose:  Standardize raw channel/status prefixes from the property management
            system into 5 clean categories for revenue analysis.

  Source:   Raw "Status" column in the PMS uses format "CHANNEL_PREFIX-SUFFIX"
            (e.g., "SC-ABnB-CO", "HAFamOLB-BKD"). The prefix identifies the
            booking channel; the suffix identifies the booking lifecycle state.

  Categories:
    - Airbnb         : OTA bookings via Airbnb (integrated & non-integrated)
    - Booking.com    : OTA bookings via Booking.com
    - VRBO           : OTA bookings via VRBO/Expedia
    - Direct Booking : Bookings made directly (HostAway portal, phone, email)
    - Others         : Smaller OTAs, wholesalers, and miscellaneous channels

  Excluded from mapping (intentionally unmapped):
    - OWN / OWN-SC   : Owner personal stays — not rental revenue
    - MaintenanceBlock: Property downtime — not a real booking
================================================================================
*/

CREATE TABLE IF NOT EXISTS channel_mapping (
    raw_channel_value    VARCHAR(50)  PRIMARY KEY,
    standardized_channel VARCHAR(20)  NOT NULL,
    notes                VARCHAR(200)
);

INSERT INTO channel_mapping (raw_channel_value, standardized_channel, notes) VALUES

-- Airbnb channels
('SC-ABnB',      'Airbnb',         'Airbnb via channel manager (HostAway sync)'),
('Airbnb-NI',    'Airbnb',         'Airbnb non-integrated / direct API'),

-- Booking.com channels
('SC-Booking.com', 'Booking.com',  'Booking.com via channel manager'),
('Booking - NI',   'Booking.com',  'Booking.com non-integrated'),
('Booking.com NI', 'Booking.com',  'Booking.com non-integrated (alt format)'),

-- VRBO
('VRBO - NI',    'VRBO',           'VRBO non-integrated'),

-- Direct bookings
('HAFamOLB',     'Direct Booking', 'HostAway direct online booking portal'),
('HAFamL',       'Direct Booking', 'HostAway direct (legacy format)'),
('STA',          'Direct Booking', 'Short-term accommodation direct booking'),

-- Others: smaller OTAs, wholesalers, partnerships
('VACASA.COM',   'Others',         'Vacasa distribution partner'),
('Vacasa/',      'Others',         'Vacasa alternate format'),
('Vacasa NI',    'Others',         'Vacasa non-integrated'),
('NPG',          'Others',         'Non-paying guest / courtesy booking'),
('CASAGO',       'Others',         'CasaGo distribution partner'),
('CASAGO.COM',   'Others',         'CasaGo alternate format'),
('HAPPYSTAYS',   'Others',         'HappyStays distribution'),
('OFF',          'Others',         'Offline / miscellaneous booking'),
('PGO',          'Others',         'Partner guest override'),
('PDWTA',        'Others',         'Partner direct with travel agent'),
('BOOST (PDWTA)','Others',         'Boosted partner booking'),
('WHL',          'Others',         'Wholesale channel'),
('Wander WHL',   'Others',         'Wander wholesale'),
('WhimstayWHL',  'Others',         'Whimstay wholesale'),
('HVN-NI',       'Others',         'HVN non-integrated'),
('Marriott - NI','Others',         'Marriott distribution (non-integrated)'),
('Wyndham - NI', 'Others',         'Wyndham distribution (non-integrated)');

-- NOTE: The following raw channels are intentionally NOT mapped.
-- They will appear as "Unmapped" in the diagnostic column and be
-- excluded during the cleaning step, because they do not represent
-- guest rental revenue:
--
--   OWN              Owner personal stays
--   OWN-SC           Owner stays (sub-channel variant)
--   MaintenanceBlock Property maintenance / downtime blocks
