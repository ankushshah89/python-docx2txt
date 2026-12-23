from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from zipfile import ZipFile

from docx2txt import process


class ImageExtractionTest(TestCase):
    def test_extract_emf_alongside_png(self):
        document = BytesIO()
        images = {"a.emf": b"first", "b.EMF": b"second", "c.png": b"third"}
        with ZipFile(document, "w") as archive:
            archive.writestr(
                "word/document.xml",
                '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                '<w:body><w:p><w:r><w:t>Caption</w:t></w:r></w:p></w:body></w:document>',
            )
            for name, data in images.items():
                archive.writestr("word/media/" + name, data)

        with TemporaryDirectory() as directory:
            self.assertEqual(process(document, directory), "Caption")
            extracted = {p.name: p.read_bytes() for p in Path(directory).iterdir()}
            self.assertEqual(extracted, images)
