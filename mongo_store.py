from flask import abort, g, has_app_context
from mongoengine import Document, IntField, QuerySet, connect, disconnect, get_db
from mongoengine.errors import DoesNotExist, MultipleObjectsReturned
from mongoengine.queryset import QuerySetManager
from pymongo import ReturnDocument


class HRMSQuerySet(QuerySet):
    def filter_by(self, **kwargs):
        return self.filter(**kwargs)

    def join(self, *_args, **_kwargs):
        return self

    def all(self):
        return list(self)

    def order_by(self, *keys):
        normalized = []
        for key in keys:
            if isinstance(key, str):
                normalized.append(key)
            else:
                field_name = getattr(key, "name", None)
                if field_name is None:
                    raise TypeError(f"Unsupported MongoDB sort field: {key!r}")
                normalized.append(field_name)
        return super().order_by(*normalized)

    def one(self):
        rows = list(self.limit(2))
        if not rows:
            raise DoesNotExist(f"No {self._document.__name__} matches this query.")
        if len(rows) > 1:
            raise MultipleObjectsReturned(
                f"More than one {self._document.__name__} matches this query."
            )
        return rows[0]


class QueryDescriptor:
    def __get__(self, _instance, owner):
        return owner.objects


class BaseDocument(Document):
    id = IntField(primary_key=True)
    objects = QuerySetManager()
    query = QueryDescriptor()

    meta = {"abstract": True, "queryset_class": HRMSQuerySet}
    _relation_fields = {}

    def __init__(self, *args, **kwargs):
        pending_relations = {}
        for relation, field_name in self._relation_fields.items():
            if relation in kwargs:
                related = kwargs.pop(relation)
                related_id = getattr(related, "id", related)
                if related is not None and related_id is None:
                    pending_relations[field_name] = related
                else:
                    kwargs[field_name] = related_id
        super().__init__(*args, **kwargs)
        self._pending_relation_documents = pending_relations


class MongoSession:
    def __init__(self, store):
        self.store = store

    def _registry(self):
        if not has_app_context():
            return {}
        if not hasattr(g, "_mongo_documents"):
            g._mongo_documents = {}
        return g._mongo_documents

    def _pending(self):
        if not has_app_context():
            return []
        if not hasattr(g, "_mongo_pending"):
            g._mongo_pending = []
        return g._mongo_pending

    def track(self, document):
        self._registry()[id(document)] = document

    def add(self, document):
        self._pending().append(document)
        self.track(document)

    def add_all(self, documents):
        for document in documents:
            self.add(document)

    def get(self, model, document_id):
        if document_id is None:
            return None
        try:
            return model.objects(pk=int(document_id)).first()
        except (TypeError, ValueError):
            return None

    def flush(self):
        pending = self._pending()
        for document in pending:
            if document.id is None:
                document.id = self.store.allocate_id(type(document))
        for document in pending:
            for field_name, related in document._pending_relation_documents.items():
                setattr(document, field_name, related.id)
            document._pending_relation_documents.clear()

    def commit(self):
        self.flush()
        documents = self._registry()
        pending_documents = list(documents.values())
        documents.clear()
        self._pending().clear()
        if not pending_documents:
            return
        if self.store.app.config.get("MONGODB_MOCK"):
            for current in pending_documents:
                current.save()
        else:
            client = get_db().client
            with client.start_session() as transaction_session:
                with transaction_session.start_transaction():
                    for current in pending_documents:
                        current.validate(clean=True)
                        collection = current._get_collection()
                        document = current.to_mongo()
                        if current._created:
                            collection.insert_one(
                                document,
                                session=transaction_session,
                            )
                        else:
                            collection.replace_one(
                                {"_id": current.pk},
                                document,
                                upsert=True,
                                session=transaction_session,
                            )
            for current in pending_documents:
                current._created = False
                current._clear_changed_fields()
        documents.clear()

    def rollback(self):
        self._registry().clear()
        self._pending().clear()

    def remove(self):
        self.rollback()


class MongoStore:
    def __init__(self):
        self.session = MongoSession(self)
        self.models = []
        self.app = None

    def init_app(self, app):
        uri = app.config.get("MONGODB_URI", "").strip()
        if not uri:
            raise RuntimeError("Set MONGODB_URI to your MongoDB Atlas connection string.")
        if "<" in uri or ">" in uri:
            raise RuntimeError("Replace the placeholder values in MONGODB_URI with Atlas credentials.")
        if not app.config.get("MONGODB_MOCK") and not uri.startswith("mongodb+srv://"):
            raise RuntimeError("MONGODB_URI must be a MongoDB Atlas mongodb+srv connection string.")

        disconnect(alias="default")
        options = {"alias": "default", "host": uri}
        database = app.config.get("MONGODB_DATABASE")
        if database:
            options["db"] = database
        if app.config.get("MONGODB_MOCK"):
            import mongomock

            options["mongo_client_class"] = mongomock.MongoClient
        else:
            options["serverSelectionTimeoutMS"] = 5000
        connect(**options)
        self.app = app
        app.extensions["mongo_store"] = self

    def register_models(self, models):
        self.models = list(models)
        from mongoengine import signals

        for model in self.models:
            signals.post_init.connect(
                self._track_document,
                sender=model,
                weak=False,
            )

    def allocate_id(self, model):
        name = model._get_collection_name()
        counter = get_db()["hrms_counters"].find_one_and_update(
            {"_id": name},
            {"$inc": {"value": 1}},
            upsert=True,
            return_document=ReturnDocument.AFTER,
        )
        return counter["value"]

    def _track_document(self, sender, document, **_kwargs):
        self.session.track(document)

    def create_all(self):
        for model in self.models:
            model.ensure_indexes()
        get_db().command("ping")

    def drop_all(self):
        get_db().client.drop_database(get_db().name)

    def get_or_404(self, model, document_id):
        document = self.session.get(model, document_id)
        if document is None:
            abort(404)
        return document
