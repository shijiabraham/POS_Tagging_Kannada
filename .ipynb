
import pandas as pd
import re

# --------------------------------------------------
# 1. READ THE EXCEL FILE
# --------------------------------------------------

input_file = "/content/Laptop_kannada.xlsx"
output_file = "/content/Laptop1_kannada.xlsx"

df = pd.read_excel(input_file)

TEXT_COLUMN = "Kannada_Translation"

if TEXT_COLUMN not in df.columns:
    raise ValueError(
        f"Column '{TEXT_COLUMN}' not found in Excel file"
    )


# --------------------------------------------------
# 2. KANNADA POS DICTIONARY
# --------------------------------------------------
# Each word is assigned a POS tag.
# Add more words based on your dataset.

pos_dict = {

    # NOUN WORDS
    "ಬ್ಯಾಟರಿ": "NOUN",
    "ಕ್ಯಾಮೆರಾ": "NOUN",
    "ಸೌಂಡ್": "NOUN",
    "ಧ್ವನಿ": "NOUN",
    "ಶಬ್ದ": "NOUN",
    "ಗುಣಮಟ್ಟ": "NOUN",
    "ಬೆಲೆ": "NOUN",
    "ಪರದೆ": "NOUN",
    "ಚಾರ್ಜಿಂಗ್": "NOUN",
    "ಬ್ಲೂಟೂತ್": "NOUN",
    "ಇಯರ್‌ಫೋನ್": "NOUN",
    "ಉತ್ಪನ್ನ": "NOUN",
    "ವಿನ್ಯಾಸ": "NOUN",
    "ವೇಗ": "NOUN",
    "ಸಮಸ್ಯೆ": "NOUN",
    "ತೂಕ": "NOUN",
    "ಕರೆ": "NOUN",
    "ಮೈಕ್": "NOUN",
    "ಲ್ಯಾಪ್‌ಟಾಪ್": "NOUN",
    "ಬ್ಯಾಕ್‌ಅಪ್": "NOUN",
    "ಗ್ರಾಫಿಕ್ಸ್": "NOUN",
    "ಗೇಮಿಂಗ್": "NOUN",
    "ಕಾರ್ಯಕ್ಷಮತೆ": "NOUN",
    "ಪ್ರೊಸೆಸರ್": "NOUN",
    "ಡಿಸ್‌ಪ್ಲೇ": "NOUN",
    "ಮೌಲ್ಯ": "NOUN",
    "ಚಾರ್ಜರ್": "NOUN",
    "ಕೀಬೋರ್ಡ್": "NOUN",
    "ಟಚ್‌ಪ್ಯಾಡ್": "NOUN",
    "ಸ್ಪೀಕರ್": "NOUN",
    "ರಾಮ್": "NOUN",
    "ಮೆಮೊರಿ": "NOUN",
    "ಸ್ಟೋರೇಜ್": "NOUN",
    "ಎಸ್‌ಎಸ್‌ಡಿ": "NOUN",
    "ಪೋರ್ಟ್": "NOUN",
    "ವಾರಂಟಿ": "NOUN",
    "ಸರ್ವಿಸ್": "NOUN",
    "ತಾಪ": "NOUN",
    "ಬಾಳಿಕೆ": "NOUN",
    "ಪ್ರದರ್ಶನ": "NOUN",

    # ADJECTIVE WORDS
    "ಉತ್ತಮ": "ADJ",
    "ಉತ್ತಮವಾಗಿದೆ": "ADJ",
    "ಉತ್ತಮವಾದ": "ADJ",
    "ಚೆನ್ನಾಗಿದೆ": "ADJ",
    "ಅದ್ಭುತ": "ADJ",
    "ಅದ್ಭುತವಾಗಿದೆ": "ADJ",
    "ಅತ್ಯುತ್ತಮ": "ADJ",
    "ಸುಂದರ": "ADJ",
    "ವೇಗವಾಗಿದೆ": "ADJ",
    "ನಿಧಾನ": "ADJ",
    "ಕೆಟ್ಟ": "ADJ",
    "ಕೆಟ್ಟದು": "ADJ",
    "ಕೆಟ್ಟಿದೆ": "ADJ",
    "ಕಳಪೆ": "ADJ",
    "ಸ್ಪಷ್ಟ": "ADJ",
    "ಸುಲಭ": "ADJ",
    "ಕಷ್ಟ": "ADJ",
    "ತೃಪ್ತಿಕರ": "ADJ",
    "ನಿರಾಶಾದಾಯಕ": "ADJ",
    "ಚೆನ್ನಾದ": "ADJ",
    "ದುಬಾರಿ": "ADJ",
    "ಹಗುರ": "ADJ",
    "ಭಾರವಾದ": "ADJ",
    "ಬಲವಾದ": "ADJ",
    "ಕಡಿಮೆ": "ADJ",
    "ಹೆಚ್ಚು": "ADJ",
    "ದೊಡ್ಡ": "ADJ",
    "ಚಿಕ್ಕ": "ADJ",

    # VERB WORDS
    "ಬಳಸಬಹುದು": "VERB",
    "ನೀಡುತ್ತದೆ": "VERB",
    "ಕೆಲಸಮಾಡುತ್ತದೆ": "VERB",
    "ಕಾರ್ಯನಿರ್ವಹಿಸುತ್ತದೆ": "VERB",
    "ಗೋಚರಿಸುವುದಿಲ್ಲ": "VERB",
    "ಇಷ್ಟವಾಯಿತು": "VERB",
    "ಬಂದಿದೆ": "VERB",

    # ADVERB WORDS
    "ತುಂಬಾ": "ADV",
    "ಬಹಳ": "ADV",
    "ವೇಗವಾಗಿ": "ADV",
    "ಸುಲಭವಾಗಿ": "ADV",
    "ನಿಧಾನವಾಗಿ": "ADV",

    # CONJUNCTION WORDS
    "ಆದರೆ": "CONJ",
    "ಮತ್ತು": "CONJ",
    "ಅಥವಾ": "CONJ",

    # ADPOSITION WORDS
    "ಮೇಲೆ": "ADP",
    "ಕೆಳಗೆ": "ADP",
    "ಒಳಗೆ": "ADP",
    "ಹೊರಗೆ": "ADP",

    # NEGATION WORDS
    "ಅಲ್ಲ": "PART",
    "ಇಲ್ಲ": "PART",
    "ಆಗಿಲ್ಲ": "PART"
}


# --------------------------------------------------
# 3. OPINION WORDS AND POLARITY
# --------------------------------------------------

opinion_polarity = {

    # Positive words
    "ಚೆನ್ನಾಗಿದೆ": 1,
    "ಉತ್ತಮವಾಗಿದೆ": 1,
    "ಉತ್ತಮ": 1,
    "ಅದ್ಭುತ": 1,
    "ಅದ್ಭುತವಾಗಿದೆ": 1,
    "ಅತ್ಯುತ್ತಮ": 1,
    "ಸುಂದರ": 1,
    "ವೇಗವಾಗಿದೆ": 1,
    "ತೃಪ್ತಿಕರ": 1,
    "ಸ್ಪಷ್ಟ": 1,
    "ಸುಲಭ": 1,
    "ಪ್ರೀತಿಸಿ": 1,

    # Negative words
    "ಕೆಟ್ಟಿದೆ": -1,
    "ಕೆಟ್ಟದು": -1,
    "ಕೆಟ್ಟ": -1,
    "ಕಳಪೆ": -1,
    "ನಿಧಾನ": -1,
    "ನಿರಾಶಾದಾಯಕ": -1,
    "ಸಮಸ್ಯೆ": -1,
    "ಕಷ್ಟ": -1,
    "ಚೆನ್ನಾಗಿಲ್ಲ": -1
}


# --------------------------------------------------
# 4. TOKENIZATION
# --------------------------------------------------

def tokenize(text):

    if pd.isna(text):
        return []

    text = str(text).lower()

    tokens = re.findall(
        r'[\u0C80-\u0CFF]+|[a-z]+(?:[\'’-][a-z]+)*|\d+(?:\.\d+)?',
        text
    )

    return tokens


# --------------------------------------------------
# 5. POS TAGGING
# --------------------------------------------------

def pos_tag(tokens):

    tagged_words = []

    for word in tokens:

        tag = pos_dict.get(word, "OTHER")

        tagged_words.append(f"{word}/{tag}")

    return tagged_words


# --------------------------------------------------
# 6. ASPECT EXTRACTION FROM POS TAGS
# --------------------------------------------------
# Both NOUN and ADJ are considered aspects.

def extract_aspects_from_pos(pos_tags):

    aspects = []

    for item in pos_tags:

        word, tag = item.rsplit("/", 1)

        if tag in ["NOUN", "ADJ"]:

            aspects.append(word)

    return aspects


# --------------------------------------------------
# 7. OPINION EXTRACTION FROM POS TAGS
# --------------------------------------------------

def extract_opinions_from_pos(pos_tags):

    opinions = []

    for item in pos_tags:

        word, tag = item.rsplit("/", 1)

        if word in opinion_polarity:

            opinions.append(word)

    return opinions


# --------------------------------------------------
# 8. WORD-LEVEL POLARITY
# --------------------------------------------------

def extract_word_polarity(pos_tags):

    results = []

    words = [
        item.rsplit("/", 1)[0]
        for item in pos_tags
    ]

    negation_words = {
        "ಅಲ್ಲ", "ಇಲ್ಲ", "ಇಲ್ಲದ", "ಆಗಿಲ್ಲ"
    }

    for i, word in enumerate(words):

        if word not in opinion_polarity:
            continue

        polarity = opinion_polarity[word]

        # Check the previous three words for negation
        previous_words = words[max(0, i - 3):i]

        if any(w in negation_words for w in previous_words):
            polarity = -polarity

        if polarity == 1:
            label = "Positive"

        else:
            label = "Negative"

        results.append(f"{word}: {label}")

    return results


# --------------------------------------------------
# 9. SENTENCE-LEVEL SENTIMENT
# --------------------------------------------------

def sentence_polarity(pos_tags):

    word_results = extract_word_polarity(pos_tags)

    scores = []

    for result in word_results:

        label = result.rsplit(": ", 1)[-1]

        if label == "Positive":
            scores.append(1)

        elif label == "Negative":
            scores.append(-1)

    if len(scores) == 0:
        return "Not Detected"

    total = sum(scores)

    if total > 0:
        return "Positive"

    elif total < 0:
        return "Negative"

    else:
        return "Neutral"


# --------------------------------------------------
# 10. APPLY THE COMPLETE PIPELINE
# --------------------------------------------------

# Step 1: Tokenization
df["Tokens"] = df[TEXT_COLUMN].apply(tokenize)

# Step 2: POS tagging
df["POS_Tags"] = df["Tokens"].apply(pos_tag)

# Step 3: Extract aspects using POS tags
df["Aspect_Words"] = df["POS_Tags"].apply(
    extract_aspects_from_pos
)

# Step 4: Extract opinions using POS tags
df["Opinion_Words"] = df["POS_Tags"].apply(
    extract_opinions_from_pos
)

# Step 5: Extract word-level polarity
df["Word_Polarity"] = df["POS_Tags"].apply(
    extract_word_polarity
)

# Step 6: Identify overall sentiment
df["Extracted_Sentiment"] = df["POS_Tags"].apply(
    sentence_polarity
)


# --------------------------------------------------
# 11. CONVERT LISTS INTO EXCEL-FRIENDLY TEXT
# --------------------------------------------------

output_columns = [
    "Tokens",
    "POS_Tags",
    "Aspect_Words",
    "Opinion_Words",
    "Word_Polarity"
]

for column in output_columns:

    df[column] = df[column].apply(
        lambda values: " | ".join(map(str, values))
    )


# --------------------------------------------------
# 12. SAVE OUTPUT
# --------------------------------------------------

df.to_excel(output_file, index=False)

print("POS tagging and aspect extraction completed!")
print("Output file:", output_file)

print("\nFirst 10 records:")

print(
    df[
        [
            TEXT_COLUMN,
            "Tokens",
            "POS_Tags",
            "Aspect_Words",
            "Opinion_Words",
            "Word_Polarity",
            "Extracted_Sentiment"
        ]
    ].head(10).to_string(index=False)
)
