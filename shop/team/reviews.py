"""Team reviews (task 4): comments are untrusted data and are escaped when rendered."""
from django.template import Context, Template

_TEMPLATE = Template(
    "<ul>{% for r in reviews %}<li><b>{{ r.user.username }}</b>: {{ r.comment }}</li>{% endfor %}</ul>"
)


def render_reviews(reviews):
    """Render the review list with Django's template autoescaping enabled."""
    return _TEMPLATE.render(Context({"reviews": reviews}))
