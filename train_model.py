import csv
import joblib
from sklearn.model_selection import train_test_split
from sklearn.pipeline import Pipeline
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import accuracy_score, classification_report

with open("queries.csv", newline="", encoding="utf-8-sig") as file:
    rows = list(csv.DictReader(file))
rows = [row for row in rows if row.get("query") and row.get("intent")]
X = [row["query"] for row in rows]
y = [row["intent"] for row in rows]
print("Dataset rows:", len(rows))
model = Pipeline([
    ("tfidf", TfidfVectorizer(lowercase=True, ngram_range=(1, 2), max_features=5000, sublinear_tf=True)),
    ("classifier", LogisticRegression(max_iter=1000, class_weight="balanced")),
])
X_train, X_test, y_train, y_test = train_test_split(X, y, test_size=0.20, random_state=42, stratify=y)
model.fit(X_train, y_train)
predictions = model.predict(X_test)
print(f"Accuracy: {accuracy_score(y_test, predictions) * 100:.2f}%")
print(classification_report(y_test, predictions))
joblib.dump(model, "campus_intent_model.pkl")
print("Saved campus_intent_model.pkl")
