// Linux x86-64 only. No package resolver, pip, hub client or remote code.
// Hashes cover complete archives including embedded license notices.
export const artifacts = [
  ["ding.deb","https://archive.ubuntu.com/ubuntu/pool/universe/d/ding/trans-de-en_1.9-7_all.deb",
    "cb2d3117148304c83c43d3af8e2ebb6d9a053ef78b3acacf709c962040292196",7],
  ["python.tar.gz",
    "https://github.com/astral-sh/python-build-standalone/releases/download/20261215/cpython-3.12.16%2B20261215-x86_64-unknown-linux-gnu-install_only_stripped.tar.gz",
    "482ab7e324d42b0701f9ae88a8a86e9591b84a9a89d69e91d760796474609aad", 32],
  ["numpy.whl",
    "https://files.pythonhosted.org/packages/99/61/522b973ba38987b22a4a71beaed2ea6ac9fd4f687baaa2bc9a45100625e0/numpy-2.5.5-cp312-cp312-manylinux_2_27_x86_64.manylinux_2_28_x86_64.whl",
    "704d819265e5d1064d932968e9ee85fff2103ccc78c05b878c06943ba27b8507", 16],
  ["tokenizers.whl",
    "https://files.pythonhosted.org/packages/3a/40/6706b82693715581457c6d5423eaa7faae576bb0526c5738a57085eb4449/tokenizers-0.23.3-cp310-abi3-manylinux_2_17_x86_64.manylinux2014_x86_64.whl",
    "376851d22bcf9d650a5c3090bb83e6cf9e895fbf0595369fa4cd43c1f69b5f87", 4],
  ["tokenizer-LICENSE",
    "https://raw.githubusercontent.com/huggingface/tokenizers/v0.23.3/LICENSE",
    "c71d239df91726fc519c6eb72d318ec65820627232b2f796219e87dcf35d0ab4", 1],
  ["static.json","https://huggingface.co/sentence-transformers/static-similarity-mrl-multilingual-v1/resolve/b68f4122911bcffcd6e1f695f2d99cd6788972d8/0_StaticEmbedding/tokenizer.json","11aaf894a4ccf3d95e8830e27c0f8152791fbbff2b988e29a265580b86edd216",10],
  ["model_int8.onnx","https://huggingface.co/sentence-transformers/static-similarity-mrl-multilingual-v1/resolve/b68f4122911bcffcd6e1f695f2d99cd6788972d8/onnx/model_int8.onnx","9eaf678438a0c2669e7388e90fd8ef25c3138dd3155cb0d62fd8114760405a3a",120],
] as const;
