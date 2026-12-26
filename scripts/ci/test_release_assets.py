import struct
import tempfile
import unittest
from pathlib import Path

from release_assets import UNIX, check_mach, formula, verify


class ReleaseTests(unittest.TestCase):
    def test_macos_deployment_and_arch(self):
        image = struct.pack("<14I", 0xfeedfacf, 0x100000c, 0, 6, 1, 24, 0, 0,
                            0x32, 24, 1, 15 << 16, 0, 0)
        check_mach(image, True)
        with self.assertRaises(ValueError):
            check_mach(image, True, (11, 0))
        with self.assertRaises(ValueError):
            check_mach(image, False)
        with self.assertRaises(ValueError):
            check_mach(image[:-1], True)

    def test_incomplete_release_never_gets_a_manifest(self):
        with tempfile.TemporaryDirectory() as tmp:
            directory = Path(tmp)
            with self.assertRaises(ValueError):
                verify(directory, "0.9.0", True)
            self.assertFalse((directory / "SHA256SUMS").exists())

    def test_formula_checks_exact_url_mapping(self):
        hashes = {f"zlsx-0.9.0-{t}.tar.gz": str(i)*64 for i, t in enumerate(UNIX)}
        template = Path("packaging/homebrew/zlsx.rb").read_text()
        reversed_urls = template.replace(UNIX[0], "tmp").replace(UNIX[1], UNIX[0]).replace("tmp", UNIX[1])
        out = formula(reversed_urls, "0.9.0", hashes)
        for i, triple in enumerate(UNIX):
            self.assertIn(triple+'.tar.gz"\n      sha256 "'+str(i)*64+'"', out)
        with self.assertRaises(ValueError):
            formula(template.replace(UNIX[0], UNIX[1]), "0.9.0", hashes)


if __name__ == "__main__":
    unittest.main()
