"""Inspect the installed public contracts before implementing emboss and fold.

Run as a Fusion script. Output goes to the Text Commands palette and stdout.
This deliberately does not call createInput with an unverified signature or
modify the active design. Retain the output to establish the creation contract.
"""

TYPES = ('EmbossFeatures', 'EmbossFeatureInput', 'FoldFeatures', 'FoldFeatureInput')


def report_contracts(fusion, emit=print):
    """Report every public member, including binding-provided signature docs."""
    for name in TYPES:
        try:
            cls = getattr(fusion, name)
        except Exception as error:
            emit('%s: unavailable: %s' % (name, error))
            continue
        emit('%s: %s' % (name, cls.__doc__ or '(no binding documentation)'))
        for member in sorted(n for n in dir(cls) if not n.startswith('_')):
            label = name + '.' + member
            try:
                value = getattr(cls, member)
                emit('%s: %s' % (label, value.__doc__ or '(no binding documentation)'))
            except Exception as error:
                emit('%s: failed: %s' % (label, error))


def run(context):
    import adsk.core
    import adsk.fusion

    app = adsk.core.Application.get()

    def emit(message):
        print(message)
        app.log(message)

    emit('Contract inspection only; no scratch features were created.')
    report_contracts(adsk.fusion, emit)
