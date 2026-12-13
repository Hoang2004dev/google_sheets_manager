import atexit
import os
import tempfile

_test_data = tempfile.TemporaryDirectory(prefix='esm-test-')
os.environ['XDG_DATA_HOME'] = _test_data.name
os.environ['LOCALAPPDATA'] = _test_data.name
atexit.register(_test_data.cleanup)
