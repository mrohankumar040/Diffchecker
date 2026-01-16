import streamlit as st
import pandas as pd
import difflib
import io

# ---------------------------
# CONFIGURATION
# ---------------------------
THRESHOLD = 6   # change if needed

# Preamble fragments to remove from claim text and raw tokens
PREAMBLE_FRAGMENTS = [
    "memory",
    "at least one processor",
    "and at least one processor coupled to the memory and configured to",
    "means for",
    "and a processor, coupled to the memory, configured to execute the instructions retained in the memory",
    "apparatus",
    "processor",
    "computer-readable",
    "wireless",
    "instructions",
    "interface",
    "coupled",
    "a memory; and at least one processor coupled to the memory and configured to:",
    "and at least one processor coupled to the memory, the memory and the at least one processor being configured to",
    " a processor; and a memory comprising processor executable code that, when executed by the processor, configures the apparatus to:" 
]

# ---------------------------
# DIFF TOKEN GENERATOR
# ---------------------------
def get_diff_tokens(source, target):
    source_words = source.split()
    target_words = target.split()
    matcher = difflib.SequenceMatcher(None, source_words, target_words)

    src_tokens = []
    tgt_tokens = []

    for tag, i1, i2, j1, j2 in matcher.get_opcodes():
        if tag == 'equal':
            src_tokens.extend([(w, 'normal') for w in source_words[i1:i2]])
            tgt_tokens.extend([(w, 'normal') for w in target_words[j1:j2]])
        elif tag == 'delete':
            src_tokens.extend([(w, 'extra') for w in source_words[i1:i2]])
        elif tag == 'insert':
            tgt_tokens.extend([(w, 'extra') for w in target_words[j1:j2]])
        elif tag == 'replace':
            src_tokens.extend([(w, 'extra') for w in source_words[i1:i2]])
            tgt_tokens.extend([(w, 'extra') for w in target_words[j1:j2]])

    return src_tokens, tgt_tokens

# ---------------------------
# HELPERS: remove fragments
# ---------------------------
def remove_fragments_from_text(text, fragments):
    for frag in fragments:
        text = text.replace(frag, "")
    return text

def remove_fragments_from_tokens(tokens, fragments):
    if not fragments:
        return tokens[:]

    tokens_out = tokens[:]
    for frag in fragments:
        frag_words = frag.split()
        frag_words_lower = [w.lower() for w in frag_words]

        while True:
            words_curr = [w.lower() for w, _ in tokens_out]
            found = False
            for i in range(len(words_curr) - len(frag_words_lower) + 1):
                if words_curr[i:i+len(frag_words_lower)] == frag_words_lower:
                    del tokens_out[i:i+len(frag_words_lower)]
                    found = True
                    break
            if not found:
                break
    return tokens_out

# ---------------------------
# ACTION EXTRACTION
# ---------------------------
def extract_actions_numbered(tokens, original_text, threshold, fragments_to_remove=None):
    if original_text is None:
        original_text = ""

    # Split by the first colon if it exists to ignore preamble in text
    if ":" in original_text:
        post = original_text.split(":", 1)[1]
    else:
        post = ""

    if fragments_to_remove:
        clean_text = remove_fragments_from_text(post, fragments_to_remove)
    else:
        clean_text = post

    # Count words in the pre-colon part to adjust token indexing
    pre_word_count = 0
    if ":" in original_text:
        pre_part = original_text.split(":", 1)[0]
        pre_word_count = len(pre_part.split())

    tokens_after_colon = tokens[pre_word_count:] if pre_word_count < len(tokens) else []

    if fragments_to_remove:
        tokens_after_colon = remove_fragments_from_tokens(tokens_after_colon, fragments_to_remove)

    actions = [a.strip() for a in clean_text.split(";") if a.strip()]

    output_actions = []
    token_idx = 0

    for action in actions:
        wc = len(action.split())
        action_tokens = tokens_after_colon[token_idx: token_idx + wc]
        token_idx += wc

        extra_count = sum(1 for w, t in action_tokens if t == "extra")

        if extra_count > threshold:
            output_actions.append(action + ";")

    if not output_actions:
        return "", 0

    numbered_lines = [f"{i}. {act}" for i, act in enumerate(output_actions, 1)]
    return "\n".join(numbered_lines), len(output_actions)

# ---------------------------
# PROCESSING FUNCTION
# ---------------------------
def process_excel(df):
    output = io.BytesIO()
    
    # IMPORTANT ZIP64 FIX
    writer = pd.ExcelWriter(output, engine='xlsxwriter')
    workbook = writer.book
    workbook.use_zip64()

    worksheet = workbook.add_worksheet('Diff Output')
    writer.sheets['Diff Output'] = worksheet

    fmt_normal = workbook.add_format()
    fmt_extra = workbook.add_format({'bold': True, 'font_color': '#FF0000'})

    base_cols = list(df.columns)
    header = base_cols + [
        'Source diff', 'Target diff',
        'Source extra count', 'Target extra count',
        'Source raw tokens', 'Target raw tokens',
        f'Actions (Source) > {THRESHOLD}',
        f'Actions (Target) > {THRESHOLD}',
        'Source action count', 'Target action count'
    ]
    worksheet.write_row(0, 0, header)

    progress_bar = st.progress(0)
    total_rows = len(df)

    for i, row in df.iterrows():
        src = "" if pd.isna(row.get('Source claim#')) else str(row['Source claim#'])
        tgt = "" if pd.isna(row.get('Target claim#')) else str(row['Target claim#'])

        src_tokens, tgt_tokens = get_diff_tokens(src, tgt)

        src_raw = " ".join([f"{w}({t})" for w, t in src_tokens])
        tgt_raw = " ".join([f"{w}({t})" for w, t in tgt_tokens])

        src_tokens_clean = remove_fragments_from_tokens(src_tokens, PREAMBLE_FRAGMENTS)
        tgt_tokens_clean = remove_fragments_from_tokens(tgt_tokens, PREAMBLE_FRAGMENTS)

        src_extra_count = sum(1 for w, t in src_tokens_clean if t == 'extra')
        tgt_extra_count = sum(1 for w, t in tgt_tokens_clean if t == 'extra')

        def format_tokens_for_rich(tokens):
            parts = []
            for w, t in tokens:
                fmt = fmt_extra if t == 'extra' else fmt_normal
                parts.append(fmt)
                parts.append(w + " ")
            return parts

        # Write original columns
        for col_idx, col in enumerate(base_cols):
            val = "" if pd.isna(row[col]) else row[col]
            worksheet.write(i + 1, col_idx, val)

        # Write Source diff (Rich text)
        try:
            worksheet.write_rich_string(i + 1, len(base_cols), *format_tokens_for_rich(src_tokens))
        except:
            worksheet.write(i + 1, len(base_cols), " ".join(w for w, _ in src_tokens))

        # Write Target diff (Rich text)
        try:
            worksheet.write_rich_string(i + 1, len(base_cols) + 1, *format_tokens_for_rich(tgt_tokens))
        except:
            worksheet.write(i + 1, len(base_cols) + 1, " ".join(w for w, _ in tgt_tokens))

        worksheet.write(i + 1, len(base_cols) + 2, src_extra_count)
        worksheet.write(i + 1, len(base_cols) + 3, tgt_extra_count)

        worksheet.write(i + 1, len(base_cols) + 4, src_raw)
        worksheet.write(i + 1, len(base_cols) + 5, tgt_raw)

        src_actions_text, src_action_count = extract_actions_numbered(
            src_tokens, src, THRESHOLD, PREAMBLE_FRAGMENTS
        )
        tgt_actions_text, tgt_action_count = extract_actions_numbered(
            tgt_tokens, tgt, THRESHOLD, PREAMBLE_FRAGMENTS
        )

        worksheet.write(i + 1, len(base_cols) + 6, src_actions_text)
        worksheet.write(i + 1, len(base_cols) + 7, tgt_actions_text)

        worksheet.write(i + 1, len(base_cols) + 8, src_action_count)
        worksheet.write(i + 1, len(base_cols) + 9, tgt_action_count)
        
        # Update progress bar
        if total_rows > 0:
            progress_bar.progress((i + 1) / total_rows)

    writer.close()
    output.seek(0)
    return output

# ---------------------------
# APP UI
# ---------------------------
def main():
    st.set_page_config(page_title="Excel Claim Diff Tool", layout="wide")
    
    st.title("Excel Claim Diff Tool")
    st.markdown("""
    Upload an Excel file containing **'Source claim#'** and **'Target claim#'** columns. 
    The tool will calculate differences, extract actions, and highlight changes.
    """)

    uploaded_file = st.file_uploader("Choose an Excel file", type="xlsx")

    if uploaded_file is not None:
        try:
            df = pd.read_excel(uploaded_file)
            
            # Validation
            required_cols = ['Source claim#', 'Target claim#']
            missing_cols = [c for c in required_cols if c not in df.columns]
            
            if missing_cols:
                st.error(f"Error: Missing columns {missing_cols}. Please check your file.")
            else:
                st.success(f"File loaded successfully! {len(df)} rows found.")
                st.dataframe(df.head())

                if st.button("Process File"):
                    with st.spinner("Processing..."):
                        processed_excel = process_excel(df)
                    
                    st.success("Processing complete!")
                    
                    st.download_button(
                        label="Download Processed Excel",
                        data=processed_excel,
                        file_name=uploaded_file.name.replace(".xlsx", "_analyzed.xlsx"),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                    )

        except Exception as e:
            st.error(f"An error occurred: {e}")

if __name__ == "__main__":
    main()
