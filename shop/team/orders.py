"""Team orders (tasks 2 and 3): server-side pricing and owner-only order detail."""
from decimal import Decimal

from django.db import transaction
from django.shortcuts import get_object_or_404
from rest_framework import permissions
from rest_framework.exceptions import ValidationError
from rest_framework.response import Response
from rest_framework.views import APIView

from shop.models import Order, OrderItem, Product
from shop.serializers import order_dict


class OrderListCreateView(APIView):
    permission_classes = [permissions.IsAuthenticated]

    def get(self, request):
        orders = Order.objects.filter(owner=request.user).prefetch_related("items").order_by("id")
        return Response([order_dict(o) for o in orders])

    def post(self, request):
        """Create an order from ids and quantities only; prices and totals come from the server."""
        raw_items = request.data.get("items")
        if not isinstance(raw_items, list) or not raw_items:
            raise ValidationError({"items": "debe ser una lista no vacía"})

        requested = {}
        for item in raw_items:
            if not isinstance(item, dict):
                raise ValidationError({"items": "cada ítem debe ser un objeto"})
            try:
                product_id = int(item["product"])
                quantity = int(item["quantity"])
            except (KeyError, TypeError, ValueError):
                raise ValidationError({"items": "cada ítem necesita product y quantity enteros"})
            if quantity < 1 or quantity > 20:
                raise ValidationError({"items": "la cantidad debe estar entre 1 y 20"})
            requested[product_id] = requested.get(product_id, 0) + quantity

        with transaction.atomic():
            order = Order.objects.create(owner=request.user, total=Decimal("0"))
            total = Decimal("0")
            for product_id, quantity in requested.items():
                product = Product.objects.select_for_update().filter(pk=product_id, is_active=True).first()
                if product is None:
                    raise ValidationError({"items": "producto inexistente o retirado"})
                if product.stock < quantity:
                    raise ValidationError({"items": f"sin stock suficiente de «{product.name}»"})
                OrderItem.objects.create(
                    order=order, product=product, quantity=quantity, unit_price=product.price
                )
                product.stock -= quantity
                product.save(update_fields=["stock"])
                total += product.price * quantity
            order.total = total
            order.save(update_fields=["total"])

        return Response(order_dict(order), status=201)


class OrderDetailView(APIView):
    permission_classes = [permissions.IsAuthenticated]

    def get(self, request, pk):
        """Return an order only when it belongs to the authenticated user; otherwise 404."""
        order = get_object_or_404(
            Order.objects.filter(owner=request.user).prefetch_related("items"), pk=pk
        )
        return Response(order_dict(order))
