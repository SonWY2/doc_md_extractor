"""
YouTube extractor — fetches video metadata and transcript, outputs Markdown.

Metadata is retrieved via yt-dlp (no browser needed); transcript is fetched
via youtube-transcript-api which pulls from YouTube's subtitle API.
"""
import json
import logging
import re
import time
import warnings
from pathlib import Path
from typing import Optional, List
from urllib.parse import parse_qs, urlparse

from ..utils.markdown_utils import clean_text, heading, sanitize_filename

logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Optional dependency: youtube_transcript_api
# ---------------------------------------------------------------------------
try:
    with warnings.catch_warnings():
        warnings.filterwarnings("ignore", category=SyntaxWarning)
        from youtube_transcript_api import YouTubeTranscriptApi
    _TRANSCRIPT_API_AVAILABLE = True
except ImportError:
    _TRANSCRIPT_API_AVAILABLE = False
    logger.warning(
        "youtube-transcript-api is not installed. Transcripts will not be extracted. "
        "Install with: pip install youtube-transcript-api"
    )

# ---------------------------------------------------------------------------
# Optional dependency: yt-dlp for metadata
# ---------------------------------------------------------------------------
try:
    import yt_dlp  # noqa: F401
    _YTDLP_AVAILABLE = True
except ImportError:
    _YTDLP_AVAILABLE = False
    logger.warning(
        "yt-dlp is not installed. Video metadata will be limited. "
        "Install with: pip install yt-dlp"
    )

# Patterns that we recognise as YouTube URLs
YOUTUBE_URL_PATTERNS = [
    re.compile(r"(?:https?://)?(?:www\.)?youtube\.com/watch\?.*v=([a-zA-Z0-9_-]{11})"),
    re.compile(r"(?:https?://)?(?:www\.)?youtu\.be/([a-zA-Z0-9_-]{11})"),
    re.compile(r"(?:https?://)?(?:m\.)?youtube\.com/watch\?.*v=([a-zA-Z0-9_-]{11})"),
]


def parse_video_id(url: str) -> Optional[str]:
    """Extract YouTube video ID from a URL string."""
    for pattern in YOUTUBE_URL_PATTERNS:
        m = pattern.search(url)
        if m:
            return m.group(1)
    # Fallback: parse query string
    parsed = urlparse(url)
    params = parse_qs(parsed.query)
    if "v" in params and params["v"]:
        return params["v"][0]
    return None


def is_youtube_url(url: str) -> bool:
    """Return True if the string looks like a YouTube video URL."""
    return parse_video_id(url) is not None


class YouTubeExtractor:
    """
    Extracts YouTube video information and transcript, outputs Markdown.

    Usage:
        extractor = YouTubeExtractor(languages=["ko", "en"])
        md = extractor.extract("https://www.youtube.com/watch?v=...")
        output_path = extractor.extract_to_file("https://...", output_dir)
    """

    def __init__(
        self,
        languages: Optional[List[str]] = None,
        retries: int = 3,
        retry_delay: float = 2.0,
        include_timestamps: bool = False,
    ):
        """
        Args:
            languages: Preferred transcript languages (e.g. ["ko", "en"]).
                       Will try in order; falls back to auto-generated captions.
            retries: Number of retries when fetching the transcript.
            retry_delay: Seconds to wait between retries.
            include_timestamps: If True, include timestamp info in the transcript.
        """
        self.languages = languages or ["ko", "en"]
        self.retries = retries
        self.retry_delay = retry_delay
        self.include_timestamps = include_timestamps

    # ------------------------------------------------------------------
    # Public API
    # ------------------------------------------------------------------

    def accepts(self, url: str) -> bool:
        """Return True if this extractor can handle the given URL."""
        return is_youtube_url(url)

    def extract(self, url: str) -> str:
        """
        Fetch YouTube video info and transcript, return as Markdown.

        Args:
            url: YouTube video URL.

        Returns:
            Markdown string with title, metadata, description, and transcript.
        """
        video_id = parse_video_id(url)
        if not video_id:
            raise ValueError(f"Cannot parse YouTube video ID from URL: {url}")

        logger.info("Extracting YouTube video: %s (id=%s)", url, video_id)

        metadata = self._fetch_metadata(url, video_id)
        transcript_text = self._fetch_transcript(video_id)

        return self._build_markdown(metadata, transcript_text)

    def extract_to_file(self, url: str, output_dir: Path) -> Path:
        """
        Extract YouTube content and save to a .md file.

        Args:
            url: YouTube video URL.
            output_dir: Directory where the .md file will be saved.

        Returns:
            Path to the created .md file.
        """
        output_dir = Path(output_dir)
        output_dir.mkdir(parents=True, exist_ok=True)

        md_content = self.extract(url)

        video_id = parse_video_id(url) or "youtube"
        # Try to use the video title as the filename
        title = self._extract_title_from_md(md_content)
        if title:
            base_name = sanitize_filename(title[:80]) or video_id
        else:
            base_name = video_id

        output_path = output_dir / f"{base_name}.md"
        output_path.write_text(md_content, encoding="utf-8")
        logger.info("Saved: %s", output_path)
        return output_path

    # ------------------------------------------------------------------
    # Metadata
    # ------------------------------------------------------------------

    def _fetch_metadata(self, url: str, video_id: str) -> dict:
        """Fetch video metadata using yt-dlp."""
        if not _YTDLP_AVAILABLE:
            return {"id": video_id, "url": url}

        ydl_opts = {
            "quiet": True,
            "no_warnings": True,
            "skip_download": True,
            "extract_flat": False,
        }
        try:
            with yt_dlp.YoutubeDL(ydl_opts) as ydl:
                info = ydl.extract_info(url, download=False)
                return info or {"id": video_id, "url": url}
        except Exception as e:
            logger.warning("yt-dlp metadata fetch failed: %s", e)
            return {"id": video_id, "url": url}

    # ------------------------------------------------------------------
    # Transcript
    # ------------------------------------------------------------------

    def _fetch_transcript(self, video_id: str) -> str:
        """Fetch the transcript text for a YouTube video."""
        if not _TRANSCRIPT_API_AVAILABLE:
            return ""

        ytt_api = YouTubeTranscriptApi()

        for attempt in range(self.retries):
            try:
                # List available transcripts
                transcript_list = ytt_api.list(video_id)

                # Build priority language list
                available_langs = [t.language_code for t in transcript_list]
                priority_langs = self.languages + [
                    lang for lang in available_langs if lang not in self.languages
                ]

                # Try to fetch in priority order
                transcript = None
                try:
                    transcript = ytt_api.fetch(video_id, languages=priority_langs)
                except Exception:
                    # Try translation fallback
                    try:
                        first_transcript = transcript_list.find_transcript(available_langs)
                        transcript = first_transcript.translate(self.languages[0]).fetch()
                    except Exception:
                        pass

                if transcript:
                    if self.include_timestamps:
                        return self._format_transcript_with_timestamps(transcript)
                    else:
                        return " ".join(part.text for part in transcript)

            except Exception as e:
                logger.warning(
                    "Transcript fetch attempt %d/%d failed: %s",
                    attempt + 1, self.retries, e
                )
                if attempt < self.retries - 1:
                    time.sleep(self.retry_delay)

        logger.info("No transcript available for video %s", video_id)
        return ""

    def _format_transcript_with_timestamps(self, transcript) -> str:
        """Format transcript entries with timestamps."""
        lines = []
        for part in transcript:
            start = part.start
            mins = int(start // 60)
            secs = int(start % 60)
            lines.append(f"[{mins:02d}:{secs:02d}] {part.text}")
        return "\n".join(lines)

    # ------------------------------------------------------------------
    # Markdown builder
    # ------------------------------------------------------------------

    def _build_markdown(self, metadata: dict, transcript_text: str) -> str:
        """Build the final Markdown output from metadata and transcript."""
        parts = []

        # Title
        title = (
            metadata.get("title")
            or metadata.get("fulltitle")
            or f"YouTube Video ({metadata.get('id', 'unknown')})"
        )
        parts.append(heading(title, 1))

        # Video metadata table
        meta_rows = []
        field_map = [
            ("url", "URL"),
            ("channel", "Channel"),
            ("channel_url", "Channel URL"),
            ("upload_date", "Upload Date"),
            ("duration_string", "Duration"),
            ("view_count", "Views"),
            ("like_count", "Likes"),
            ("tags", "Tags"),
        ]
        url = metadata.get("webpage_url") or metadata.get("url") or ""
        if url:
            meta_rows.append(["URL", url])

        for key, label in field_map[1:]:
            value = metadata.get(key)
            if value is not None and str(value).strip():
                if isinstance(value, list):
                    value = ", ".join(str(v) for v in value[:10])
                meta_rows.append([label, str(value)])

        if meta_rows:
            parts.append(heading("Video Metadata", 2))
            parts.append("| Field | Value |")
            parts.append("| ----- | ----- |")
            for row in meta_rows:
                parts.append(f"| {row[0]} | {row[1]} |")
            parts.append("")

        # Description
        description = (
            metadata.get("description")
            or metadata.get("og:description")
            or ""
        )
        if description and description.strip():
            parts.append(heading("Description", 2))
            parts.append(clean_text(description))
            parts.append("")

        # Chapters
        chapters = metadata.get("chapters") or []
        if chapters:
            parts.append(heading("Chapters", 2))
            for ch in chapters:
                start = ch.get("start_time", 0)
                mins = int(start // 60)
                secs = int(start % 60)
                ch_title = ch.get("title", "")
                parts.append(f"- [{mins:02d}:{secs:02d}] {ch_title}")
            parts.append("")

        # Transcript
        if transcript_text:
            parts.append(heading("Transcript", 2))
            parts.append(transcript_text)
            parts.append("")

        return "\n".join(parts)

    def _extract_title_from_md(self, md: str) -> str:
        """Extract the H1 title from a generated Markdown string."""
        for line in md.splitlines():
            if line.startswith("# "):
                return line[2:].strip()
        return ""
