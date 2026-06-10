You are tasked with building a tool that automatically fills out the opportunities tracker form for the Centre for Advanced Research Computing (ARC) in University College London (UCL).

You have a python environment in venv/ (built from requirements.txt) in this git repository with the openai and PyYAML libraries installed. You are already inside this virtual environment.

You have a copy of the form in forms/ In config.ini are details of an openai endpoint you should use for inference when filling out the form (using the openai library).

A proposed course of action is:

Write a tool which takes this YAML structure, requests a high level description of the project, funding source, ammount and PI  as command-line arguments and then uses the OpenAI endpoint to generate a much more detailed description and plan. Then use the OpenAI end point and the detailed description/plan as context to fill out each field. Serialise the resulting data structure as a YAML file. 

This directory is a git repo and you should make sure to track your changes obsessively in git. You should also avoid over-documenting the solution or creating lots of different python files. You should limit the tooling to the tool that creates the json structure file from the form, and the tool that fills out the form (and possibly a common library for serialising/deserialising the data structure that represents the form).

Plan carefully before making changes
