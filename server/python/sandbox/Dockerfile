# The root file system of a Python sandbox: CPython, the pinned libraries, the Python side, and the guest's first
# program. It is never run as a container. build-rootfs.sh exports it into a disk image that microVMs mount read-only.
FROM python:3.13-slim
COPY requirements-test.txt /tmp/requirements.txt
RUN python -m pip install --no-cache-dir --no-compile -r /tmp/requirements.txt && rm /tmp/requirements.txt
COPY ovpy /ovpy/ovpy
COPY sandbox/init /ovpy/init
# Build matplotlib's font cache once, into the image.
RUN chmod 0755 /ovpy/init && MPLCONFIGDIR=/ovpy/mpl MPLBACKEND=Agg python -I -c "import matplotlib.pyplot" && chmod -R a+rX /ovpy
