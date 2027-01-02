"""The first program of a sandbox pod refuses to run where it should not."""
import os
import socket
import subprocess
import sys
import unittest

POD_INIT = os.path.join(os.path.dirname(__file__), '..', 'sandbox', 'pod-init')


class PodInit(unittest.TestCase):
    def run_it(self):
        return subprocess.run([sys.executable, '-I', POD_INIT, '64'], input=b'\x01', capture_output=True, timeout=30)

    @unittest.skipUnless([name for _, name in socket.if_nameindex() if name != 'lo'], 'this machine has no network device')
    def test_it_runs_nothing_where_there_is_a_network_device(self):
        out = self.run_it()
        self.assertNotEqual(out.returncode, 0)
        self.assertIn(b'this pod has a network device', out.stderr)
        # Nothing was said to the runner: no greeting, so no run.
        self.assertEqual(out.stdout, b'')


if __name__ == '__main__':
    unittest.main()
