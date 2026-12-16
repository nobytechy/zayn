-- Zayn — database schema (PostgreSQL), FOR REFERENCE ONLY.
--
-- DO NOT run this by hand on Supabase. The Zayn backend creates every table
-- automatically the first time it starts, and keeps them up to date after that.
-- Creating tables manually would clash with that and stop the backend starting.
-- This file just shows you what the backend builds.

CREATE TABLE devices (
	id VARCHAR(40) NOT NULL, 
	token_hash VARCHAR(64) NOT NULL, 
	journal_key VARCHAR(100) NOT NULL, 
	name VARCHAR(100) NOT NULL, 
	branch VARCHAR(100) NOT NULL, 
	machine VARCHAR(100) NOT NULL, 
	"user" VARCHAR(100) NOT NULL, 
	version VARCHAR(30) NOT NULL, 
	active BOOLEAN NOT NULL, 
	paired_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	last_seen TIMESTAMP WITH TIME ZONE, 
	epoch VARCHAR(64) NOT NULL, 
	head_seq INTEGER NOT NULL, 
	head_hash VARCHAR(64) NOT NULL, 
	health JSON, 
	updated_to VARCHAR(30) NOT NULL, 
	PRIMARY KEY (id), 
	UNIQUE (token_hash)
);

CREATE TABLE outbox (
	id SERIAL NOT NULL, 
	created_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	channel VARCHAR(20) NOT NULL, 
	"to" VARCHAR(300) NOT NULL, 
	subject VARCHAR(300) NOT NULL, 
	html TEXT NOT NULL, 
	text TEXT NOT NULL, 
	status VARCHAR(10) NOT NULL, 
	attempts INTEGER NOT NULL, 
	next_try TIMESTAMP WITH TIME ZONE NOT NULL, 
	last_error VARCHAR(500) NOT NULL, 
	sent_at TIMESTAMP WITH TIME ZONE, 
	event_id INTEGER, 
	PRIMARY KEY (id)
);
CREATE INDEX ix_outbox_status ON outbox (status);

CREATE TABLE pairing_codes (
	code VARCHAR(16) NOT NULL, 
	created_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	expires_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	branch VARCHAR(100) NOT NULL, 
	used_by VARCHAR(40), 
	PRIMARY KEY (code)
);

CREATE TABLE policy_signoffs (
	id SERIAL NOT NULL, 
	"user" VARCHAR(120) NOT NULL, 
	signed_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	recorded_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	PRIMARY KEY (id), 
	UNIQUE ("user")
);

CREATE TABLE releases (
	id SERIAL NOT NULL, 
	version VARCHAR(30) NOT NULL, 
	sha256 VARCHAR(64) NOT NULL, 
	size INTEGER NOT NULL, 
	notes TEXT NOT NULL, 
	filename VARCHAR(120) NOT NULL, 
	data BYTEA NOT NULL, 
	uploaded_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	PRIMARY KEY (id), 
	UNIQUE (version)
);

CREATE TABLE rules (
	id SERIAL NOT NULL, 
	kind VARCHAR(10) NOT NULL, 
	"column" VARCHAR(120) NOT NULL, 
	workbook VARCHAR(200) NOT NULL, 
	percent INTEGER NOT NULL, 
	from_hour INTEGER NOT NULL, 
	to_hour INTEGER NOT NULL, 
	days_off JSON NOT NULL, 
	level VARCHAR(10) NOT NULL, 
	active BOOLEAN NOT NULL, 
	created_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	PRIMARY KEY (id)
);

CREATE TABLE settings (
	key VARCHAR(60) NOT NULL, 
	value JSON NOT NULL, 
	PRIMARY KEY (key)
);

CREATE TABLE staff_notices (
	id SERIAL NOT NULL, 
	device_id VARCHAR(40) NOT NULL, 
	"user" VARCHAR(120) NOT NULL, 
	version INTEGER NOT NULL, 
	acknowledged_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	PRIMARY KEY (id), 
	UNIQUE (device_id, "user", version)
);
CREATE INDEX ix_staff_notices_device_id ON staff_notices (device_id);

CREATE TABLE events (
	id SERIAL NOT NULL, 
	device_id VARCHAR(40) NOT NULL, 
	at TIMESTAMP WITH TIME ZONE NOT NULL, 
	level VARCHAR(10) NOT NULL, 
	kind VARCHAR(30) NOT NULL, 
	title VARCHAR(300) NOT NULL, 
	detail TEXT NOT NULL, 
	session_id VARCHAR(40), 
	seen BOOLEAN NOT NULL, 
	data JSON NOT NULL, 
	PRIMARY KEY (id), 
	FOREIGN KEY(device_id) REFERENCES devices (id)
);
CREATE INDEX ix_events_device_id ON events (device_id);
CREATE INDEX ix_events_at ON events (at);

CREATE TABLE journal_entries (
	id SERIAL NOT NULL, 
	device_id VARCHAR(40) NOT NULL, 
	epoch VARCHAR(64) NOT NULL, 
	seq INTEGER NOT NULL, 
	at TIMESTAMP WITH TIME ZONE NOT NULL, 
	type VARCHAR(40) NOT NULL, 
	session VARCHAR(40), 
	line TEXT NOT NULL, 
	hash VARCHAR(64) NOT NULL, 
	received_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	PRIMARY KEY (id), 
	UNIQUE (device_id, epoch, seq), 
	FOREIGN KEY(device_id) REFERENCES devices (id)
);
CREATE INDEX ix_journal_entries_device_id ON journal_entries (device_id);
CREATE INDEX ix_journal_entries_session ON journal_entries (session);

CREATE TABLE work_sessions (
	id VARCHAR(40) NOT NULL, 
	device_id VARCHAR(40) NOT NULL, 
	workbook VARCHAR(260) NOT NULL, 
	workbook_id VARCHAR(40) NOT NULL, 
	path VARCHAR(500) NOT NULL, 
	"user" VARCHAR(100) NOT NULL, 
	machine VARCHAR(100) NOT NULL, 
	opened_at TIMESTAMP WITH TIME ZONE NOT NULL, 
	closed_at TIMESTAMP WITH TIME ZONE, 
	level VARCHAR(10), 
	findings INTEGER NOT NULL, 
	new_entries INTEGER NOT NULL, 
	save_status VARCHAR(80) NOT NULL, 
	recovered BOOLEAN NOT NULL, 
	viewed_only BOOLEAN NOT NULL, 
	report TEXT NOT NULL, 
	rule_hits JSON, 
	PRIMARY KEY (id), 
	FOREIGN KEY(device_id) REFERENCES devices (id)
);
CREATE INDEX ix_work_sessions_workbook_id ON work_sessions (workbook_id);
CREATE INDEX ix_work_sessions_device_id ON work_sessions (device_id);

CREATE TABLE event_notes (
	id SERIAL NOT NULL, 
	event_id INTEGER NOT NULL, 
	at TIMESTAMP WITH TIME ZONE NOT NULL, 
	outcome VARCHAR(20) NOT NULL, 
	note TEXT NOT NULL, 
	PRIMARY KEY (id), 
	FOREIGN KEY(event_id) REFERENCES events (id)
);
CREATE INDEX ix_event_notes_event_id ON event_notes (event_id);
