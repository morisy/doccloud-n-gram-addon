"""
This addon creates n-gram graphs
of word frequency in documents over time.
It can accept a query or a list of documents.

Features:
- Multiple search terms (comma-separated)
- Phrase matching option
- Time aggregation (day, week, month, year)
- Document links with page references in CSV
- Interactive HTML charts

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
import plotly.express as px
import plotly.graph_objects as go


class NGram(SoftTimeOutAddOn):
    # Soft timeout limit in seconds (4 minutes to allow cleanup before 5 min hard limit)
    soft_time_limit = 240

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # Initialize state for tracking processed documents
        self.processed_doc_ids = set()
        self.document_data = []  # List of dicts with all document info
        self.search_terms = []
        self.timed_out = False

    def restore(self):
        """Restore state from previous run if it was interrupted by timeout."""
        cache_file = "cache/ngram_state.json"
        if os.path.exists(cache_file):
            with open(cache_file, "r") as f:
                state = json.load(f)
                self.processed_doc_ids = set(state.get("processed_doc_ids", []))
                self.document_data = state.get("document_data", [])

    def cleanup(self):
        """Save state when timeout occurs so processing can resume."""
        os.makedirs("cache", exist_ok=True)
        state = {
            "processed_doc_ids": list(self.processed_doc_ids),
            "document_data": self.document_data,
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

    def get_term_count(self, term, text, exact_phrase=False):
        """
        Returns count of term in text.

        Args:
            term: The search term
            text: The text to search in
            exact_phrase: If True, match exact phrase. If False, use word boundaries.
        """
        if exact_phrase:
            # Simple substring matching for phrases
            return text.count(term)
        else:
            # Word boundary matching for individual words
            my_regex = r"\b" + re.escape(term) + r"\b"
            return len(re.findall(my_regex, text))

    def find_pages_with_term(self, document, term, exact_phrase=False):
        """
        Find which pages contain the search term.

        Returns a list of page numbers (1-indexed) where the term appears.
        """
        pages_with_term = []
        term_lower = term.lower()

        try:
            # Get page count
            page_count = getattr(document, 'page_count', 0) or 0

            for page_num in range(1, page_count + 1):
                try:
                    page_text = document.get_page_text(page_num)
                    if page_text:
                        page_text_lower = page_text.lower()
                        if self.get_term_count(term_lower, page_text_lower, exact_phrase) > 0:
                            pages_with_term.append(page_num)
                except Exception:
                    # Skip pages that can't be retrieved
                    continue
        except Exception:
            # If we can't get pages, return empty list
            pass

        return pages_with_term

    def get_document_url(self, document, page=None):
        """
        Generate DocumentCloud URL for a document, optionally to a specific page.
        """
        doc_id = document.id
        slug = getattr(document, 'slug', '') or ''

        if slug:
            base_url = f"https://www.documentcloud.org/documents/{doc_id}-{slug}"
        else:
            base_url = f"https://www.documentcloud.org/documents/{doc_id}"

        if page:
            return f"{base_url}#document/p{page}"
        return base_url

    def make_df(self, aggregation="day"):
        """
        Makes a pandas dataframe from collected document data.

        Args:
            aggregation: Time aggregation level (day, week, month, year)
        """
        if not self.document_data:
            return pd.DataFrame()

        # Create base dataframe
        df = pd.DataFrame(self.document_data)

        # Parse datetime
        df["datetime"] = pd.to_datetime(df["date"]).dt.tz_localize(None)

        # Create aggregation column based on user choice
        if aggregation == "year":
            df["period"] = df["datetime"].dt.to_period("Y").astype(str)
        elif aggregation == "month":
            df["period"] = df["datetime"].dt.to_period("M").astype(str)
        elif aggregation == "week":
            df["period"] = df["datetime"].dt.to_period("W").astype(str)
        else:  # day (default)
            df["period"] = df["datetime"].dt.date.astype(str)

        df = df.sort_values(by="datetime")

        return df

    def make_aggregated_df(self, df):
        """
        Create an aggregated dataframe for charting.
        Groups by period and sums term counts.
        """
        if df.empty:
            return df

        # Get term columns (all columns that are search terms)
        term_columns = [col for col in self.search_terms if col in df.columns]

        if not term_columns:
            return df

        # Aggregate by period
        agg_dict = {term: "sum" for term in term_columns}
        agg_df = df.groupby("period").agg(agg_dict).reset_index()

        return agg_df

    def make_static_graphs(self, agg_df):
        """Creates static PNG graphs using matplotlib/pandas."""
        import matplotlib.pyplot as plt

        term_columns = [col for col in self.search_terms if col in agg_df.columns]

        if not term_columns:
            return

        # Create individual graphs for each term
        for i, term in enumerate(term_columns[:10], 1):  # Limit to 10 graphs
            fig, ax = plt.subplots(figsize=(12, 8))
            agg_df.plot(
                y=term,
                kind="line",
                x="period",
                title=f'"{term}": Frequency Over Time',
                ax=ax,
                legend=True
            )
            plt.xticks(rotation=45, ha='right')
            plt.tight_layout()
            fig.savefig(f"n-gram-graph-{i}.png")
            plt.close(fig)

        # Create combined graph with all terms
        if len(term_columns) > 1:
            fig, ax = plt.subplots(figsize=(14, 8))
            for term in term_columns:
                ax.plot(agg_df["period"], agg_df[term], label=term, marker='o', markersize=3)
            ax.set_title("All Terms: Frequency Over Time")
            ax.set_xlabel("Period")
            ax.set_ylabel("Count")
            ax.legend(loc='best')
            plt.xticks(rotation=45, ha='right')
            plt.tight_layout()
            fig.savefig("n-gram-graph-combined.png")
            plt.close(fig)

    def make_interactive_chart(self, agg_df):
        """Creates an interactive HTML chart using Plotly."""
        term_columns = [col for col in self.search_terms if col in agg_df.columns]

        if not term_columns:
            return

        # Create interactive line chart with all terms
        fig = go.Figure()

        for term in term_columns:
            fig.add_trace(go.Scatter(
                x=agg_df["period"],
                y=agg_df[term],
                mode='lines+markers',
                name=term,
                hovertemplate=f'{term}: %{{y}}<br>Period: %{{x}}<extra></extra>'
            ))

        fig.update_layout(
            title="N-Gram Frequency Analysis",
            xaxis_title="Time Period",
            yaxis_title="Frequency Count",
            hovermode='x unified',
            legend=dict(
                orientation="h",
                yanchor="bottom",
                y=1.02,
                xanchor="right",
                x=1
            ),
            template="plotly_white"
        )

        # Add range slider for zooming
        fig.update_xaxes(rangeslider_visible=True)

        # Save as interactive HTML
        fig.write_html("n-gram-interactive.html", include_plotlyjs=True, full_html=True)

    def main(self):
        """The main add-on functionality goes here."""
        # Fetch add-on specific data
        search_terms_raw = self.data.get("search_terms", "")
        exact_phrase = self.data.get("exact_phrase", False)
        aggregation = self.data.get("aggregation", "day")
        include_page_links = self.data.get("include_page_links", False)

        # Parse search terms (comma-separated)
        self.search_terms = [
            term.strip().lower()
            for term in search_terms_raw.split(",")
            if term.strip()
        ]

        if not self.search_terms:
            self.set_message("Please provide at least one search term.")
            return

        # Limit to reasonable number of terms
        if len(self.search_terms) > 20:
            self.search_terms = self.search_terms[:20]
            self.set_message("Limited to first 20 search terms.")

        def process_doc(document):
            """Helper method to retrieve all relevant data from a document."""
            doc_id = str(document.id)

            # Skip if already processed (from previous run)
            if doc_id in self.processed_doc_ids:
                return

            # Get document text
            doc_text = document.full_text or ""
            doc_text_lower = doc_text.lower()

            # Build document record
            doc_record = {
                "date": self.get_document_date(document),
                "title": document.title,
                "doc_id": doc_id,
                "url": self.get_document_url(document),
            }

            # Count each search term
            for term in self.search_terms:
                count = self.get_term_count(term, doc_text_lower, exact_phrase)
                doc_record[term] = count

                # Find pages with term if requested and term is found
                if include_page_links and count > 0:
                    pages = self.find_pages_with_term(document, term, exact_phrase)
                    if pages:
                        # Create link to first page with match
                        doc_record[f"{term}_first_page"] = pages[0]
                        doc_record[f"{term}_page_link"] = self.get_document_url(document, pages[0])
                        doc_record[f"{term}_all_pages"] = ", ".join(map(str, pages[:10]))  # Limit to first 10
                    else:
                        doc_record[f"{term}_first_page"] = ""
                        doc_record[f"{term}_page_link"] = ""
                        doc_record[f"{term}_all_pages"] = ""

            self.document_data.append(doc_record)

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
        if not self.document_data:
            self.set_message("No documents found to process.")
            return

        # Create the pandas dataframe
        df = self.make_df(aggregation)

        # Create aggregated dataframe for charts
        agg_df = self.make_aggregated_df(df)

        # Create static PNG graphs
        self.make_static_graphs(agg_df)

        # Create interactive HTML chart
        self.make_interactive_chart(agg_df)

        # Save detailed CSV with document links
        csv_columns = ["date", "title", "doc_id", "url"]
        for term in self.search_terms:
            csv_columns.append(term)
            if include_page_links:
                csv_columns.extend([
                    f"{term}_first_page",
                    f"{term}_page_link",
                    f"{term}_all_pages"
                ])

        # Filter to only columns that exist
        csv_columns = [col for col in csv_columns if col in df.columns]
        df[csv_columns].to_csv("n-gram-data.csv", index=False)

        # Save aggregated data too
        agg_df.to_csv("n-gram-aggregated.csv", index=False)

        # Create the zipfile
        zip_obj = ZipFile("n-gram-graphs.zip", "w")

        # Add PNG files
        for i in range(1, min(len(self.search_terms) + 1, 11)):
            png_file = f"n-gram-graph-{i}.png"
            if os.path.exists(png_file):
                zip_obj.write(png_file)

        if os.path.exists("n-gram-graph-combined.png"):
            zip_obj.write("n-gram-graph-combined.png")

        # Add interactive HTML
        if os.path.exists("n-gram-interactive.html"):
            zip_obj.write("n-gram-interactive.html")

        # Add CSV files
        zip_obj.write("n-gram-data.csv")
        zip_obj.write("n-gram-aggregated.csv")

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

        term_count = len(self.search_terms)
        doc_count = len(self.document_data)
        self.set_message(
            f"N-gram analysis complete! Analyzed {term_count} term(s) "
            f"across {doc_count} document(s). Includes interactive HTML chart."
        )


if __name__ == "__main__":
    NGram().main()
