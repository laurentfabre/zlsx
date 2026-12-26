import unittest

from check_fuzz import ROOTS, verify


class FuzzChecks(unittest.TestCase):
    def test_require_every_root_and_no_masked_worker_failure(self):
        log = "".join(f'Fuzz test: "{root}.test.fuzz: probe" (abc)\nRuns: 2 -> 4\n' for root in ROOTS)
        self.assertEqual(verify(log), 2 * len(ROOTS))
        for bad in [log + "thread 1 panic: corpus busy\n", log.replace("2 -> 4", "2 -> 2", 1), ""]:
            with self.assertRaises(ValueError):
                verify(bad)


if __name__ == "__main__":
    unittest.main()
