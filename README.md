# POS Tagging & Sentiment Analysis for Kannada

A Python script for rule-based **Part-of-Speech (POS) tagging**, **aspect extraction**, and **sentiment analysis** on Kannada product reviews (specifically laptop reviews stored in an Excel dataset).

> **Note:** The main script is currently saved as `.ipynb` (renamed from `README.md`), though its contents are plain Python code. It is designed to run smoothly in Google Colab or any local Python environment.

## Features

- **Tokenization:** Extracts Kannada words, English words, and numeric values using regular expressions.
- **POS Tagging:** Assigns tags using a custom Kannada dictionary covering `NOUN`, `ADJ`, `VERB`, `ADV`, `CONJ`, `ADP`, and `PART` (negation words), defaulting unknown tokens to `OTHER`.
- **Aspect Extraction:** Pulls out both `NOUN` and `ADJ` tagged words as product aspects.
- **Opinion Extraction:** Identifies opinion-bearing words from a predefined sentiment lexicon.
- **Sentence-Level Sentiment:** Aggregates word-level polarity scores to classify each review as `Positive`, `Negative`, `Neutral'.

## Prerequisites

Install the required Python libraries:

```bash
pip install pandas openpyxl
