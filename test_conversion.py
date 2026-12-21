import mailbox
import runpy
import tempfile
import unittest
from email.message import EmailMessage
from email.parser import BytesParser
from email.policy import default
from pathlib import Path

converter = runpy.run_path(str(Path(__file__).with_name("MBOX to EML Converter.py")))


class ConversionTest(unittest.TestCase):
    def test_long_subject_only_truncates_filename(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "in.mbox"
            output = Path(tmp) / "out"
            subject = "受信メール" * 28
            msg = EmailMessage()
            msg["Subject"] = subject
            msg.set_content("Hello")
            box = mailbox.mbox(str(source))
            try:
                box.add(msg)
            finally:
                box.close()

            converter["convert_mbox_to_eml"](str(source), str(output))
            files = list(output.glob("*.eml"))
            self.assertEqual(len(files), 1)
            self.assertLessEqual(len(files[0].name.encode("utf-8")), 255)
            self.assertEqual(files[0].stem, "00000_" + subject[:81])
            exported = BytesParser(policy=default).parsebytes(files[0].read_bytes())
            self.assertEqual(exported["Subject"].strip(), subject)
