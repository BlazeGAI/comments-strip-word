import streamlit as st
import zipfile
import xml.etree.ElementTree as ET
import io
import pandas as pd

st.title("Word Comment Extractor")

uploaded_file = st.file_uploader("Upload a Word (.docx) file", type=["docx"])

def extract_comments(docx_bytes):
    # Open .docx (which is just a zip)
    with zipfile.ZipFile(io.BytesIO(docx_bytes)) as docx:
        # Check if comments.xml exists
        if "word/comments.xml" not in docx.namelist():
            return []

        # Parse comments.xml
        with docx.open("word/comments.xml") as f:
            tree = ET.parse(f)
            root = tree.getroot()

        # Word uses namespaces in XML
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        comments = []
        for c in root.findall("w:comment", ns):
            cid = c.attrib.get(f"{{{ns['w']}}}id", "N/A")
            author = c.attrib.get(f"{{{ns['w']}}}author", "Unknown")
            date = c.attrib.get(f"{{{ns['w']}}}date", "Unknown")

            # Comment text is inside w:t tags
            texts = [t.text for t in c.findall(".//w:t", ns) if t.text]
            text = " ".join(texts)

            comments.append({
                "Comment ID": cid,
                "Author": author,
                "Date": date,
                "Text": text
            })
        return comments

if uploaded_file:
    comments = extract_comments(uploaded_file.read())
    if comments:
        df = pd.DataFrame(comments)
        st.success(f"Extracted {len(comments)} comments.")
        st.dataframe(df)
        # Option to download as CSV
        csv = df.to_csv(index=False).encode("utf-8")
        st.download_button("Download Comments as CSV", csv, "comments.csv", "text/csv")
    else:
        st.warning("No comments found in this document.")
