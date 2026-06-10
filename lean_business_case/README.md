# UCL LBC autofiller

This code was written by Qwen 3.6 in Claude code. It may work. It may set your computer on fire. It seems to work in a sandboxed VM.

## Steps:

1. Configure endpoint in `config.ini`
2. Put the LBC in `forms/`
3. Build a virtual environment with `requirements.txt` and activate it.
4. Extract the form structure: `venv/bin/python -m autofil.survey forms/<form .docx file>`
5. `venv/bin/python -m autofil.fill form-structure.json --description "Your project description here"`

When you run the 5th step, it will also dump the plan to a file so you can re-use it (e.g. with a different LLM endpoint, or update it yourself):

`venv/bin/python -m autofil.fill form-structure.json --plan "$(cat plan.md)"`

Currently, this version still results in a somewhat mangled word form as output, but it's the best attempt to do this directly so far.
