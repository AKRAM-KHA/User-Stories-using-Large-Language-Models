# From Mobile App Reviews to Actionable User Stories Using Large Language Models

## Overview

This repository contains the Python source code and experimental results for our research on transforming mobile application reviews into structured, validated, and actionable user stories using Large Language Models (LLMs).

The study investigates how LLMs can support Requirements Engineering (RE) by extracting and classifying software requirements from user reviews, validating the extracted requirements, and generating Functional and Non-Functional user stories.

## Research Objectives

The main objectives of this study are:

1. To extract and classify atomic Requirements Engineering statements from mobile application reviews.
2. To evaluate the reliability of LLM-based requirement classification using an independent LLM-as-a-Judge and human evaluation.
3. To transform validated requirements into structured Functional and Non-Functional user stories.
4. To evaluate the quality and correctness of generated user stories through automated and human validation.

## Dataset

The experimental study uses 2,000 Google Play reviews collected from three social networking applications:

- Truth Social
- Timeleft
- Mastodon

The dataset was processed to identify software-related requirements expressed by application users.

### Dataset Summary

| Description | Records |
|---|---:|
| Original mobile app reviews | 2,000 |
| Extracted RE statements | 2,749 |
| Requirements selected for classification validation | 1,000 |
| Validated requirements selected for user-story generation | 650 |
| Generated user stories | 650 |
| Functional user stories | 452 |
| Non-Functional user stories | 198 |

## Proposed Research Workflow

The proposed pipeline consists of five main stages:

1. **Data Preparation:** Collection and preparation of mobile application reviews.
2. **Requirement Extraction and Classification:** Extraction of atomic RE statements and classification into RE categories and Functional/Non-Functional types.
3. **Classification Validation:** Independent evaluation using Qwen3-Coder:30B as an LLM-as-a-Judge and human assessment.
4. **User-Story Generation:** Transformation of validated requirements into structured user stories using DeepSeek-R1:32B.
5. **User-Story Validation and Adjudication:** Evaluation of generated stories through LLM-based and human assessment, followed by correction of identified invalid cases.

## Models and Tools

| Component | Model / Tool |
|---|---|
| Requirement extraction and classification | DeepSeek-R1:32B |
| User-story generation | DeepSeek-R1:32B |
| LLM-as-a-Judge | Qwen3-Coder:30B |
| Local model deployment | Ollama |
| Programming language | Python |
| Development environment | Visual Studio Code |

## Repository Structure

The repository contains the following main components:

- **Python Scripts:** Scripts for requirement extraction, classification, user-story generation, and validation.
- **Classification Validation by Human:** Human evaluation results for requirement classifications.
- **User Story Validation by Human:** Human evaluation results for generated user stories.
- **Capa Between LLM and Human:** Comparison results between LLM-based and human evaluation.
- **Excel Results:** Experimental datasets, intermediate outputs, and final validated results.

## Experimental Results

The repository provides the experimental Excel files and Python scripts associated with the research pipeline, including:

- Extracted and classified requirements.
- LLM-based classification validation results.
- Human validation results.
- Final 650 validated user-story dataset.
- LLM and human agreement and disagreement records.
- User-story generation and validation results.

## Reproducibility

The Python scripts are provided to support inspection and reproduction of the experimental workflow.

To run the experiments, users should:

1. Install Python and the required Python packages.
2. Install Ollama and download the required LLMs.
3. Configure the input and output file paths in the Python scripts.
4. Execute the scripts according to the research workflow.

The scripts were developed and tested using locally deployed LLMs. Results may vary depending on model versions, configurations, and execution environments.

## Data Availability

The repository provides the research code and selected experimental results. The availability and redistribution of original review data are subject to the relevant platform terms and applicable permissions.

## Citation

If you use this repository in your research, please cite the associated research paper:

*From Mobile App Reviews to Actionable User Stories Using Large Language Models.*

Complete publication details will be added following publication.

## Contact

**Akram Khan**  
School of Software Engineering  
Beijing University of Technology (BJUT), China

Email: akramkhan@emails.bjut.edu.cn

**GitHub:** https://github.com/AKRAM-KHA/User-Stories-using-Large-Language-Models
