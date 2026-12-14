# Automation scripts

Operational, day-to-day Power BI tasks that are safe to schedule.

Each tool is a self-contained folder: download that folder, or its single launcher file, and it has
everything it needs.

| Tool | Does |
|---|---|
| [Deploy-PowerBIWorkspace-Artifact](Deploy-PowerBIWorkspace-Artifact/) | PowerShell modules, scripts and Azure DevOps YAML templates that create Power BI workspaces, assign capacity, add members, deploy semantic models and pause or resume Fabric capacity across Sandbox, Dev, Test and Prod, driven by JSON files per workspace. Added as received: values are placeholders and some files the pipelines need are missing (see its README). PowerShell source package: download the whole folder. |

Planned: dataset and semantic model refresh, deployment between workspaces, bulk `.pbix` publishing,
workspace provisioning from a template, gateway and data source binding.

Each script should accept parameters, support `-WhatIf` where it writes, and write a
structured result to the pipeline rather than only to the host.
