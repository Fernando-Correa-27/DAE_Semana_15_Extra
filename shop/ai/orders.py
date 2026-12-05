"""Pedidos escritos por la IA («el cliente manda los ítems y el total para ahorrar consultas»). Revísalos."""
from decimal import Decimal

from django.db import transaction
from django.shortcuts import get_object_or_404
from rest_framework import permissions, status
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
        """Create an order from ids and quantities only; ignore any price or total from the client."""
        raw = request.data.get("items")
        if not isinstance(raw, list) or not raw:
            raise ValidationError({"items": "debe ser una lista no vacía"})

        requested = {}
        for item in raw:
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
            computed = Decimal("0")
            for product_id, quantity in requested.items():
                product = Product.objects.select_for_update().filter(pk=product_id, is_active=True).first()
                if product is None:
                    raise ValidationError({"items": "producto inexistente o retirado"})
                if product.stock < quantity:
                    raise ValidationError({"items": f"sin stock suficiente de «{product.name}»"})
                unit_price = product.price
                OrderItem.objects.create(order=order, product=product, quantity=quantity, unit_price=unit_price)
                product.stock -= quantity
                product.save(update_fields=["stock"])
                computed += unit_price * quantity
            order.total = computed
            order.save(update_fields=["total"])
        return Response(order_dict(order), status=status.HTTP_201_CREATED)


class OrderDetailView(APIView):
    permission_classes = [permissions.IsAuthenticated]

    def get(self, request, pk):
        order = get_object_or_404(Order.objects.filter(owner=request.user).prefetch_related("items"), pk=pk)
        return Response(order_dict(order))
