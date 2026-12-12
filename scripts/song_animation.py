"""Порядок показа на игровом слайде: запуск песни, затем появление слов."""

MSO_GROUP = 6
MSO_MEDIA = 16
MEDIA_PLAY = 83
MEDIA_PAUSE = 84
WITH_PREVIOUS = 2
WORDS_DELAY = 1.0


def _words_effect(sequence, media_id):
    return next(
        (effect for effect in sequence
         if effect.Shape.Id != media_id
         and (effect.Shape.Type == MSO_GROUP or effect.Shape.HasTextFrame)),
        None,
    )


def check_song_animation(slide) -> None:
    sequence = slide.TimeLine.MainSequence
    if not sequence.Count:
        raise ValueError("Нет анимации запуска песни")
    first = sequence(1)
    if (first.Shape.Type != MSO_MEDIA or first.EffectType != MEDIA_PLAY
            or first.Timing.TriggerType != WITH_PREVIOUS or first.Timing.TriggerDelayTime != 0):
        raise ValueError("Первым должен автоматически запускаться звук или видео")
    if any(effect.Shape.Id == first.Shape.Id and effect.EffectType == MEDIA_PAUSE for effect in sequence):
        raise ValueError("В основной последовательности осталась пауза песни")
    words = _words_effect(sequence, first.Shape.Id)
    if words is not None and (words.Timing.TriggerType != WITH_PREVIOUS
                              or words.Timing.TriggerDelayTime < WORDS_DELAY):
        raise ValueError("Слова должны появляться после запуска песни")


def ensure_song_animation(slide) -> None:
    media = [shape for shape in slide.Shapes if shape.Type == MSO_MEDIA]
    if len(media) != 1:
        raise ValueError(f"На игровом слайде ожидается одна песня, найдено медиа: {len(media)}")
    song = media[0]
    sequence = slide.TimeLine.MainSequence
    # Пауза по нажатию на видео находится в отдельной последовательности.
    # Пауза в основной последовательности может остановить только что запущенную песню.
    for index in range(sequence.Count, 0, -1):
        effect = sequence(index)
        if effect.Shape.Id == song.Id and effect.EffectType == MEDIA_PAUSE:
            effect.Delete()
    play = next(
        (effect for effect in sequence if effect.Shape.Id == song.Id and effect.EffectType == MEDIA_PLAY),
        None,
    )
    if play is None:
        play = sequence.AddEffect(song, MEDIA_PLAY, 0, WITH_PREVIOUS)
    if sequence(1).EffectType != MEDIA_PLAY or sequence(1).Shape.Id != song.Id:
        play.MoveTo(1)
    play.Timing.TriggerType = WITH_PREVIOUS
    play.Timing.TriggerDelayTime = 0
    words = _words_effect(sequence, song.Id)
    if words is not None:
        words.Timing.TriggerType = WITH_PREVIOUS
        words.Timing.TriggerDelayTime = max(words.Timing.TriggerDelayTime, WORDS_DELAY)
    check_song_animation(slide)
