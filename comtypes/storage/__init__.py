from comtypes.storage._istorage import (  # noqa
    IEnumSTATSTG,
    IStorage,
    tagRemSNB,
    tagSTATSTG,
)
from comtypes.storage import flags  # noqa
from comtypes.storage.functions import (  # noqa
    CreateStreamOnHGlobal,
    SHCreateStreamOnFileEx,
    StgCreateDocfile,
)


# fmt: off
__known_symbols__ = [
    'IEnumSTATSTG', 'IStorage', 'tagRemSNB',
]
# fmt: on
