from sentence_transformers import SentenceTransformer
from sklearn.neighbors import NearestNeighbors
import numpy as np

knowledge_entries = [
    "Passengers are allowed 1 carry-on (up to 7kg) and 2 checked bags (up to 23kg each) for free.",
    "Tickets can be rescheduled up to 24 hours before departure for a $50 fee.",
    "If a flight is canceled by the airline, customers can rebook for free or receive a full refund.",
    "Our airline offers a loyalty program with Silver, Gold, Platinum tiers.",
    "If baggage is missing, file a Property Irregularity Report (PIR) at the airport."
]

embed_model = SentenceTransformer('all-MiniLM-L6-v2')
entry_embeddings = embed_model.encode(knowledge_entries)
nn = NearestNeighbors(n_neighbors=1, metric='cosine').fit(entry_embeddings)

def get_recommendation(query):
    query_vec = embed_model.encode([query])
    distances, indices = nn.kneighbors(query_vec)
    top_idx = indices[0][0]
    context = knowledge_entries[top_idx]
    return f"Relevant Info: {context}"
