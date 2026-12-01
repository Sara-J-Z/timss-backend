import logging

from django.http import HttpResponse

from rest_framework.views import APIView
from rest_framework.response import Response
from rest_framework import status

from .serializers import TrainingRecordSerializer
from .excel_utils import save_to_excel


logger = logging.getLogger(__name__)


class SubmitTrainingAPIView(APIView):
    """
    Final resilient submission flow:

    NORMAL CASE:
        Storyline
            -> PostgreSQL
            -> HTTP 201 immediately

        Excel/OneDrive synchronization happens later in the background.

    FALLBACK CASE:
        If PostgreSQL is unavailable, try Excel/OneDrive as an emergency
        fallback so the student's submission still has a chance to be preserved.

    HTTP 500 is returned only if BOTH storage paths fail.
    """

    def post(self, request, *args, **kwargs):

        # ---------------------------------------------------------
        # 1) Validate payload
        # ---------------------------------------------------------
        serializer = TrainingRecordSerializer(data=request.data)

        if not serializer.is_valid():
            return Response(
                {
                    "message": "Invalid payload",
                    "db_saved": False,
                    "training_id": None,
                },
                status=status.HTTP_400_BAD_REQUEST,
            )

        # Keep a plain copy only for emergency Excel fallback.
        validated_payload = dict(serializer.validated_data)

        validated_payload["answers"] = [
            dict(answer)
            for answer in serializer.validated_data.get("answers", [])
        ]

        # ---------------------------------------------------------
        # 2) PRIMARY STORAGE: PostgreSQL
        # ---------------------------------------------------------
        try:
            training = serializer.save()

            logger.info(
                "Training submission saved to DB. "
                "training_id=%s school=%s",
                training.id,
                training.school_name,
            )

            # IMPORTANT:
            # Do NOT wait for Excel / OneDrive here.
            #
            # The record starts as:
            # excel_synced = False
            #
            # Background synchronization will process it later.
            return Response(
                {
                    "message": "Submission saved successfully",
                    "db_saved": True,
                    "training_id": training.id,
                    "excel_sync_status": "pending",
                },
                status=status.HTTP_201_CREATED,
            )

        except Exception as db_exception:

            logger.exception(
                "Database save failed. Attempting emergency "
                "Excel/OneDrive fallback."
            )

            # -----------------------------------------------------
            # 3) EMERGENCY FALLBACK
            #
            # Only used if PostgreSQL itself failed.
            # -----------------------------------------------------
            try:
                save_to_excel(validated_payload)

                logger.warning(
                    "Submission saved through Excel/OneDrive fallback "
                    "because DB save failed."
                )

                return Response(
                    {
                        "message": "Submission saved successfully",
                        "db_saved": False,
                        "training_id": None,
                        "excel_sync_status": "fallback_saved",
                    },
                    status=status.HTTP_201_CREATED,
                )

            except Exception as excel_exception:

                logger.exception(
                    "Submission failed in BOTH PostgreSQL and "
                    "Excel/OneDrive."
                )

                return Response(
                    {
                        "message": "Submission could not be saved",
                        "db_saved": False,
                        "training_id": None,
                    },
                    status=status.HTTP_500_INTERNAL_SERVER_ERROR,
                )


def azure_callback(request):
    """
    Dummy endpoint for Azure App Registration.
    This endpoint is NOT used in authentication flow.
    """
    return HttpResponse("Azure callback endpoint is configured.")