# Health Coverage Agent Kit

This is the companion to "How I Used AI to Figure out My Family's Health Insurance," my guide to choosing health coverage when you're self-employed, on [my newsletter](https://taylorpearson.substack.com/p/how-i-used-ai-to-figure-out-my-familys). It holds the instructions I give my AI agent each fall and the two templates it works from.

- `agent-instructions.md`: instructions written to an AI agent. Give your agent the link rather than reading it yourself.
- `coverage-comparison-template.xlsx`: the comparison spreadsheet, filled in with an example household of four. Inputs are in blue. It opens in Excel, Numbers or Google Sheets.
- `coverage-decision-template.md`: a decision document that holds the reasoning.
- `build/build_coverage_template.py`: the script that generates the spreadsheet. Your agent can start from it when it builds yours.

## How to use it

Open an agent like Claude Code, Cowork or Codex in an empty folder and paste:

```text
Read https://raw.githubusercontent.com/ParrotDiceFound/health-coverage-agent-kit/main/agent-instructions.md and help my household choose health coverage for the coming year. Follow its 'Before you start' section, then ask me what you need.
```

I update these each fall. The date at the top of `agent-instructions.md` says when.

## Before you use it

I didn't write these instructions line by line. I had an AI agent write them up from the process I went through for my own family, and other than one trial run on a made-up family, they haven't been tested. The workflow probably isn't seamless, so use your judgment, and skip or change any step that doesn't fit your situation.

This kit is general information, not medical, insurance, legal, tax or financial advice. I'm not a licensed insurance agent or broker, a tax professional or a medical provider. Health sharing organizations aren't insurance and don't guarantee payment. Nothing here endorses any health sharing organization, insurer, broker or plan, and I have no financial relationship with any of them and earn nothing from this kit. Check current plan documents and talk to a licensed professional before you decide.

## License

[CC BY-NC 4.0](https://creativecommons.org/licenses/by-nc/4.0/): you can use, adapt and share these with credit, but not commercially. They come as is, with no warranty.

## What changed

- 2027.1: first version.
