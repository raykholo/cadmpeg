ALTER TABLE registrations ADD COLUMN public INTEGER NOT NULL DEFAULT 0;
ALTER TABLE registrations ADD COLUMN public_title TEXT;
ALTER TABLE registrations ADD COLUMN show_name INTEGER NOT NULL DEFAULT 0;
ALTER TABLE registrations ADD COLUMN public_name TEXT;
ALTER TABLE registrations ADD COLUMN public_since TEXT;
