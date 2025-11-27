"""
This addon creates n-gram graphs
of word frequency in documents over time.
It can accept a query or a list of documents.

Uses SoftTimeOutAddOn for handling large datasets with proper
timeout management and state persistence.
"""

from documentcloud.addon import SoftTimeOutAddOn
import pandas as pd
import re
import os
import json
from zipfile import ZipFile
from dateutil import parser as date_parser


class NGram(SoftTimeOutAddOn):
    # Soft timeout limit in seconds (4 minutes to allow cleanup before 5 min hard limit)
    soft_time_limit = 240

    # class vars for convenience in helper methods.
    string_1 = ""
    string_2 = ""

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # Initialize state for tracking processed documents
        self.processed_doc_ids = set()
        self.document_dates = []
        self.string_1_counts = []
        self.string_2_counts = []
        self.doc_names = []
        self.timed_out = False

    def restore(self):
        """Restore state from previous run if it was interrupted by timeout."""
        cache_file = "cache/ngram_state.json"
        if os.path.exists(cache_file):
            with open(cache_file, "r") as f:
                state = json.load(f)
                self.processed_doc_ids = set(state.get("processed_doc_ids", []))
                self.document_dates = state.get("document_dates", [])
                self.string_1_counts = state.get("string_1_counts", [])
                self.string_2_counts = state.get("string_2_counts", [])
                self.doc_names = state.get("doc_names", [])

    def cleanup(self):
        """Save state when timeout occurs so processing can resume."""
        os.makedirs("cache", exist_ok=True)
        state = {
            "processed_doc_ids": list(self.processed_doc_ids),
            "document_dates": self.document_dates,
            "string_1_counts": self.string_1_counts,
            "string_2_counts": self.string_2_counts,
            "doc_names": self.doc_names,
        }
        with open("cache/ngram_state.json", "w") as f:
            json.dump(state, f)
        self.timed_out = True

    def get_document_date(self, document):
        """
        Extract date from document metadata, falling back to created_at.

        Checks document.data for 'date' field first, then falls back to
        document.created_at (upload date).
        """
        date_value = None

        # Try to get date from document metadata (data field)
        if hasattr(document, 'data') and document.data:
            data_obj = document.data

            # Handle different data object types
            if hasattr(data_obj, 'get'):
                # Dictionary-like access
                date_value = data_obj.get('date')
            elif hasattr(data_obj, '__dict__'):
                # Object with attributes
                date_value = getattr(data_obj, 'date', None)

            # data values are often lists, get first element
            if isinstance(date_value, list) and date_value:
                date_value = date_value[0]

        # If we got a date from metadata, try to parse it
        if date_value:
            try:
                # Try to parse the date string
                parsed_date = date_parser.parse(str(date_value))
                return str(parsed_date)
            except (ValueError, TypeError):
                # If parsing fails, fall back to created_at
                pass

        # Fall back to upload date (created_at)
        return str(document.created_at)

    def get_str_count(self, word, text):
        """returns count of word/text in doc text"""
        my_regex = r"\b" + re.escape(word) + r"\b"
        return len(re.findall(my_regex, text))

    def make_df(self, dates, s1_counts, s2_counts, names):
        """makes a pandas dataframe with the given lists"""
        df = pd.DataFrame(
            list(zip(dates, names, s1_counts, s2_counts)),
            columns=["datetime", "Document Title", self.string_1, self.string_2],
        )
        df["datetime"] = pd.to_datetime(df["datetime"]).dt.tz_localize(None)
        df["date"] = df["datetime"].dt.date
        df = df.drop(columns=["datetime"])
        df = df.sort_values(by="date")
        return df

    def make_graphs(self, df):
        """Uses pandas inbuilt plotting functionality to create frequency plots"""
        lines_1 = df.plot(
            y=self.string_1,
            kind="line",
            x="date",
            title='"' + self.string_1 + '" ' + ": Frequency Over Time",
            figsize=(12, 8),
        )
        fig_1 = lines_1.get_figure()
        fig_1.savefig("n-gram-graph-1.png")

        lines_2 = df.plot(
            y=self.string_2,
            kind="line",
            x="date",
            title='"' + self.string_2 + '" ' + ": Frequency Over Time",
            figsize=(12, 8),
        )
        fig_2 = lines_2.get_figure()
        fig_2.savefig("n-gram-graph-2.png")

        lines_3 = df.plot(
            kind="line",
            x="date",
            title=self.string_1 + " and " + self.string_2 + ": Frequency Over Time",
            figsize=(12, 8),
        )
        fig_3 = lines_3.get_figure()
        fig_3.savefig("n-gram-graph-3.png")
        return

    def main(self):
        """The main add-on functionality goes here."""
        # fetch your add-on specific data
        string_1 = self.data.get("string1", "")
        string_2 = self.data.get("string2", "")

        self.string_1 = string_1.lower()
        self.string_2 = string_2.lower()

        def process_doc(document):
            """Helper method to retrieve all relevant data from a document."""
            doc_id = str(document.id)

            # Skip if already processed (from previous run)
            if doc_id in self.processed_doc_ids:
                return

            # Use date metadata if available, otherwise fall back to created_at
            self.document_dates.append(self.get_document_date(document))

            doc_text = document.full_text or ""
            doc_text = doc_text.lower()
            self.string_1_counts.append(self.get_str_count(self.string_1, doc_text))
            self.string_2_counts.append(self.get_str_count(self.string_2, doc_text))
            self.doc_names.append(document.title)

            # Mark as processed
            self.processed_doc_ids.add(doc_id)

        # Process each document in a query or list of documents
        if self.documents:
            for document in self.client.documents.list(id__in=self.documents):
                process_doc(document)

        elif self.query:
            documents = self.client.documents.search(self.query)
            for document in documents:
                process_doc(document)

        # Check if we have any data to process
        if not self.document_dates:
            self.set_message("No documents found to process.")
            return

        # Create the pandas dataframe and sort by date.
        df = self.make_df(
            self.document_dates,
            self.string_1_counts,
            self.string_2_counts,
            self.doc_names
        )

        # Create 3 different graphs.
        self.make_graphs(df)

        # Save a csv.
        df.to_csv("n-gram-data.csv")

        # Create the zipfile.
        zip_obj = ZipFile("n-gram-graphs.zip", "w")
        # Add multiple files to the zip
        zip_obj.write("n-gram-graph-1.png")
        zip_obj.write("n-gram-graph-2.png")
        zip_obj.write("n-gram-graph-3.png")
        zip_obj.write("n-gram-data.csv")

        if zip_obj.testzip() is not None:
            raise IOError("Something was wrong with the zipfile!")

        zip_obj.close()

        with open("n-gram-graphs.zip", "rb") as file_:
            # Upload our zipfile.
            self.upload_file(file_)

        # Clean up cache after successful completion
        cache_file = "cache/ngram_state.json"
        if os.path.exists(cache_file):
            os.remove(cache_file)

        self.set_message("N-gram Graphs complete!")


if __name__ == "__main__":
    NGram().main()
