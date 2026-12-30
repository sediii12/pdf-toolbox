"""Starts a conversion in its own process, so the window never loads the heavy code."""


def start(pipe, files, options):
    import pdftoolbox
    pdftoolbox.job(pipe, files, options)
