# Matty's Toilet Diary

Offline phone app for SIL support workers to record toilet trips, following the Super Kids Toilet Training Plan (2026).
Entries are saved on the phone and sent to the team Google Sheet when online.

This repository holds only the app's code. No personal information or data is stored here.

## Version 2 (30/12/2026)
- Every wee and poo is recorded as Prompted, Self-initiated (asked) or Accident.
- Accidents record wee / poo / both, size, and what got wet or soiled.
- Every poo records the Bristol stool type (1–7), size and notes.
- Every entry records where, what was worn (underwear, pull-up, nappy/pad) and who was supporting.
- `sheet/Code.gs` is the matching Google Sheet script (adds the new columns and a Summary tab).
