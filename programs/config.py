"""
Model configuration constants.

These are the values most likely to need adjustment if the model methodology
changes. Editing here is the only change required — no calculation code needs
to be touched.
"""
# AI-assisted: Claude Sonnet 4.6, model ID claude-sonnet-4-6

# Base price elasticity of crude oil.
# Short-term disruptions (hurricanes, brief outages) use a higher value because
# markets can substitute and adjust more quickly within a few months.
# Long-term disruptions (sanctions, prolonged OPEC cuts) use a lower value
# because demand and supply are less flexible over a longer horizon.
ELASTICITY_SHORT_TERM = 0.20
ELASTICITY_LONG_TERM  = 0.10

# Day-of-month used for all period-end dates.
# The model always reports results as of the 15th of the computed month
# (mid-month convention), consistent with the original Excel model.
PERIOD_END_DAY = 15
