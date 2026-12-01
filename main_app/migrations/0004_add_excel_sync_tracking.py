from django.db import migrations, models


class Migration(migrations.Migration):

    dependencies = [
        (
            "main_app",
            "0003_trainingrecord_gender_trainingrecord_grade_and_more",
        ),
    ]

    operations = [
        # ---------------------------------------------------------
        # Existing records:
        # Mark them as already synced so the future worker does NOT
        # try to re-upload the whole historical database.
        # ---------------------------------------------------------
        migrations.AddField(
            model_name="trainingrecord",
            name="excel_synced",
            field=models.BooleanField(
                db_index=True,
                default=True,
            ),
            preserve_default=False,
        ),

        # ---------------------------------------------------------
        # New records:
        # Django default = False
        # PostgreSQL database default = False
        # ---------------------------------------------------------
        migrations.AlterField(
            model_name="trainingrecord",
            name="excel_synced",
            field=models.BooleanField(
                db_index=True,
                default=False,
                db_default=False,
            ),
        ),

        # ---------------------------------------------------------
        # Number of synchronization attempts.
        # Keep a PostgreSQL default as well so older application
        # processes can still insert rows safely during deployment.
        # ---------------------------------------------------------
        migrations.AddField(
            model_name="trainingrecord",
            name="excel_sync_attempts",
            field=models.PositiveIntegerField(
                default=0,
                db_default=0,
            ),
        ),

        # ---------------------------------------------------------
        # Last Excel / OneDrive synchronization error.
        # Keep a PostgreSQL default for deployment compatibility.
        # ---------------------------------------------------------
        migrations.AddField(
            model_name="trainingrecord",
            name="excel_sync_error",
            field=models.TextField(
                blank=True,
                default="",
                db_default="",
            ),
        ),

        # ---------------------------------------------------------
        # Timestamp of successful Excel / OneDrive synchronization.
        # ---------------------------------------------------------
        migrations.AddField(
            model_name="trainingrecord",
            name="excel_synced_at",
            field=models.DateTimeField(
                blank=True,
                null=True,
            ),
        ),
    ]