import unittest
from uuid import uuid4

from excel_bot.single_instance import acquire_single_instance


class SingleInstanceTests(unittest.TestCase):
    def test_named_mutex_rejects_a_second_instance(self):
        name = rf"Local\CyfixTest_{uuid4().hex}"
        self.assertTrue(acquire_single_instance(name))
        self.assertFalse(acquire_single_instance(name))


if __name__ == "__main__":
    unittest.main()
