#!/usr/bin/env bash
# Makes a small Kubernetes cluster on this machine whose sandbox node runs gVisor, with everything the runner's
# Kubernetes backend asks of a cluster, and prints how to reach it as the runner. It is what the `python sandbox
# (Kubernetes)` job in CI runs the escape tests against, and a way to try the backend on one machine.
#   kind-gvisor.sh <work-directory>
# Needs Docker, kind and kubectl. It is not a way to run a real deployment: see server/README.md.
set -euo pipefail
work=${1:?usage: kind-gvisor.sh <work-directory>}
here=$(cd "$(dirname "$0")" && pwd)
deploy="$here/../../deploy/kubernetes"
cluster=ovpy
node=$cluster-worker
# gVisor is pinned by date and checksum. Not older than GVISOR_MINIMUM in server/src/python/runner.ts.
GVISOR_RELEASE=${GVISOR_RELEASE:-20261231}
GVISOR_SHA512=${GVISOR_SHA512:-ea2c99d0312d741d870e62ce0d4fdaf2de23b473a32056da5d4e40023ce3bc29abbb4295eafd3e1142f5c6ca83e98724870e890998160ec33ea0274fec526eb2}

mkdir -p "$work" && cd "$work"

echo "== cluster: one control plane, one node kept for sandboxes"
# The node also carries a registry on its own localhost, reachable from this machine on 127.0.0.1:5001, so that the
# sandbox image can be named by digest, as the runner requires.
kind create cluster --name "$cluster" --wait 180s --config - <<'YAML'
kind: Cluster
apiVersion: kind.x-k8s.io/v1alpha4
nodes:
  - role: control-plane
  - role: worker
    labels:
      officeview.dev/sandbox: python
    extraPortMappings:
      - containerPort: 5000
        hostPort: 5001
        listenAddress: 127.0.0.1
YAML
kubectl version
docker run --detach --restart=always --name "$cluster-registry" --network "container:$node" registry:2 >/dev/null

echo "== gVisor $GVISOR_RELEASE on the sandbox node"
url="https://storage.googleapis.com/gvisor/releases/release/$GVISOR_RELEASE/$(uname -m)"
curl -fsSL -o gvisor.tar.zstd "$url/gvisor.tar.zstd"
echo "$GVISOR_SHA512  gvisor.tar.zstd" | sha512sum -c
mkdir -p gvisor && tar --zstd -xf gvisor.tar.zstd -C gvisor
# runsc looks for gvisor-bin beside itself, so the three go in together.
docker cp gvisor/. "$node:/usr/local/bin/"
docker exec "$node" chmod -R a+rx /usr/local/bin/runsc /usr/local/bin/containerd-shim-runsc-v1 /usr/local/bin/gvisor-bin
gvisor_version=$(docker exec "$node" runsc --version | sed -n 's/^runsc version \(release-[0-9.]*\).*/\1/p')
echo "runsc is $gvisor_version"
test -n "$gvisor_version"
# The name of the CRI plugin's section changed with containerd 2 (configuration version 3).
if docker exec "$node" grep -q '^version = 3' /etc/containerd/config.toml; then section='io.containerd.cri.v1.runtime'; else section='io.containerd.grpc.v1.cri'; fi
# A sandbox gets no network device at all: the pod's first program refuses to run in a pod that has one.
docker exec "$node" sh -c "printf '[runsc_config]\n  network = \"none\"\n' > /etc/containerd/runsc.toml"
docker exec "$node" sh -c "printf '\n[plugins.\"$section\".containerd.runtimes.runsc]\n  runtime_type = \"io.containerd.runsc.v1\"\n[plugins.\"$section\".containerd.runtimes.runsc.options]\n  TypeUrl = \"io.containerd.runsc.v1.options\"\n  ConfigPath = \"/etc/containerd/runsc.toml\"\n' >> /etc/containerd/config.toml"
docker exec "$node" systemctl restart containerd
kubectl wait --for=condition=Ready "node/$node" --timeout=180s
kubectl taint node "$node" officeview.dev/sandbox=python:NoSchedule

echo "== the sandbox image, pinned by digest"
docker build --quiet --tag localhost:5001/ovpy-sandbox:ci --file "$here/Dockerfile" "$here/.."
for i in $(seq 1 30); do curl -fsS http://127.0.0.1:5001/v2/ >/dev/null && break; sleep 1; done
docker push --quiet localhost:5001/ovpy-sandbox:ci
digest=$(docker inspect --format '{{range .RepoDigests}}{{println .}}{{end}}' localhost:5001/ovpy-sandbox:ci | sed -n 's/^localhost:5001\/ovpy-sandbox@//p' | head -n 1)
test -n "$digest"
image="localhost:5000/ovpy-sandbox@$digest"
# Pulled ahead of the first run, as a real deployment does, so that no run waits for a download.
docker exec "$node" crictl pull "$image"

echo "== the namespace, the runner's rights, the network policy and the admission policy"
kubectl apply -f "$deploy/runtimeclass-gvisor.yaml" -f "$deploy/python-sandbox.yaml"
kubectl -n officeview-sandboxes get networkpolicy,resourcequota

echo "== how the runner reaches it: its own service account, not an administrator"
kubectl -n officeview create token ov-pyrunner --duration=2h > runner.token
kubectl config view --raw -o jsonpath="{.clusters[?(@.name=='kind-$cluster')].cluster.certificate-authority-data}" | base64 -d > ca.crt
server=$(kubectl config view -o jsonpath="{.clusters[?(@.name=='kind-$cluster')].cluster.server}")
cat > cluster.json <<JSON
{"server":"$server","tokenFile":"$work/runner.token","caFile":"$work/ca.crt","hostKernel":"$(uname -r)",
 "env":{"OV_PYRUNNER_NAMESPACE":"officeview-sandboxes","OV_PYRUNNER_RUNTIME_CLASS":"gvisor","OV_PYRUNNER_POD_IMAGE":"$image","OV_PYRUNNER_NODE_POOL":"officeview.dev/sandbox=python","OV_PYRUNNER_GVISOR_VERSION":"$gvisor_version","HOSTNAME":"ci-runner"}}
JSON
cat cluster.json
