# The root file system of a Python sandbox: CPython, the pinned libraries, the Python side, and the sandbox's first
# program. For Firecracker, build-rootfs.sh exports it into a disk image that microVMs mount read-only, and /ovpy/init
# starts as the guest's process 1. On Kubernetes it is the image of a sandbox pod, which starts /ovpy/pod-init under a
# sandboxed RuntimeClass. It is never run as an ordinary container.
FROM python:3.13-slim
COPY requirements-test.txt /tmp/requirements.txt
RUN python -m pip install --no-cache-dir --no-compile -r /tmp/requirements.txt && rm /tmp/requirements.txt
COPY ovpy /ovpy/ovpy
COPY sandbox/init /ovpy/init
COPY sandbox/pod-init /ovpy/pod-init
# Build matplotlib's font cache once, into the image.
RUN chmod 0755 /ovpy/init /ovpy/pod-init && MPLCONFIGDIR=/ovpy/mpl MPLBACKEND=Agg python -I -c "import matplotlib.pyplot" && chmod -R a+rX /ovpy
