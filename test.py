from sentence_transformers import SentenceTransformer

# 加载您微调后的模型
model = SentenceTransformer('D:/test/my-finetuned-model')

# 使用模型进行编码
sentences = ['这是第一个句子']
embeddings = model.encode(sentences)
print(embeddings)