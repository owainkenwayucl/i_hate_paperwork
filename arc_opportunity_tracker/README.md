# ARC Opportunities Tracker

This code was written by Qwen 3.6 in Claude code. It may work. It may set your computer on fire. It seems to work in a sandboxed VM.

## Steps:

1. Configure endpoint in `config.ini`
2. Extract the YAML version of the ARC Opportunities Tracker form you wish to complete and put it in `forms/form.yaml`
3. Build a virtual environment with `requirements.txt` and activate it.
4. Run `python3 fill_form.py --pi "<some PI>" --amount "<value of project>" --funding source "<funding source>" --description "<short description for the AI to riff on>" --output "<YAML file to write to>"`

## Todo:

Use Github API to create issue automatically (need to think about security). 
