# Intake / Routing Tracker

A Google Apps Script that takes incoming items in a Sheet, applies routing
rules to tag and assign each one, flags anything ageing past its SLA, and can
optionally use an AI step to classify free-text requests.

A clean, generic demo of a workflow-routing pattern with a graceful AI
fallback. No company data or proprietary logic; a reusable technique written
from scratch.

## What it shows

- A small, readable **rule engine** for routing and tagging work
- An **SLA / ageing flag** for items left open too long
- An **optional AI classification step** that only runs if a key is configured,
  and falls straight back to the rules if the key is missing or the call fails
- The API key read from **Script Properties — never hardcoded**

## Setup

1. Create a Sheet with one tab, `Intake`.
2. In **Project Settings → Script Properties**, add:
   - `SHEET_ID` — the Sheet's ID
   - `AI_API_KEY` — *(optional)* your model API key, only if you want the AI step
3. Run `setup()` once to add headers.
4. Run `demoSeed()` to add sample rows and route them.

## How routing works

Keyword rules run first (first match wins). If nothing matches **and** an AI
key is set, the free text is sent to a model to classify into one of the known
categories. If there's no key, or the call fails, it falls back to the default
queue — so the tracker always keeps working, with or without AI.

## Why it exists

Intake queues clog when routing is manual and nothing flags what's ageing.
This shows the minimal shape of fixing that: rules for the obvious cases, AI
for the ambiguous ones, and a flag so nothing rots in the queue.

## Notes

Demo only. The AI request is a **placeholder shape** — swap the endpoint,
headers and payload for your actual provider's API, per their docs. The key
always comes from Script Properties.
