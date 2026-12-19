"""
Student Performance Cohort Clustering Module.
Uses K-Means clustering and PCA 2D projection on multi-dimensional CO attainment vectors
to group students into distinct academic personas with actionable pedagogical recommendations.
"""

import numpy as np
from sklearn.cluster import KMeans
from sklearn.decomposition import PCA


PERSONA_DEFINITIONS = {
    'advanced': {
        'title': 'Advanced Achievers',
        'badge': 'High Bloom Cognitive Mastery',
        'color': '#10b981', # Green
        'description': 'Consistently high attainment across both foundational and higher-order analytical COs. Ready for advanced electives, research, and competitive challenges.',
        'action': 'Encourage participation in hackathons, research projects, and peer tutoring.'
    },
    'core': {
        'title': 'Core Application Learners',
        'badge': 'Proficient Application',
        'color': '#3b82f6', # Blue
        'description': 'Solid understanding of foundational concepts (CO1/CO2) and adequate application proficiency, with room for growth in complex synthesis.',
        'action': 'Provide structured challenge problems and multi-step design assignments.'
    },
    'borderline': {
        'title': 'Borderline Achievers',
        'badge': 'Targeted Push Needed',
        'color': '#f59e0b', # Amber
        'description': 'Scores hovering right around the Level 2 / Level 3 transition threshold. Targeted intervention offers the highest ROI here.',
        'action': 'Conduct 2-3 focused problem-solving tutorials before semester end exams.'
    },
    'at_risk': {
        'title': 'Foundational Support Required',
        'badge': 'Priority Remedial Attention',
        'color': '#ef4444', # Red
        'description': 'Struggling across multiple COs with frequent Level 1 attainment. Key conceptual gaps require immediate scaffolding.',
        'action': 'Mandate remedial classes, concept revision modules, and one-on-one mentorship.'
    }
}


def perform_cohort_clustering(students_co_features, student_identifiers, n_clusters=4):
    """
    Performs K-Means clustering and 2D PCA projection on student CO vectors.
    
    Args:
        students_co_features: List of lists/arrays, each shape (5,) containing [CO1, CO2, CO3, CO4, CO5] scores (0-100 or level 1-3).
        student_identifiers: List of dicts with 'id', 'name', 'roll_no'.
        n_clusters: Desired cluster count (auto-adjusted if N is small).
        
    Returns:
        dict: Complete clustering results with personas, cluster centroids, 2D scatter coordinates, and cohort breakdown.
    """
    N = len(students_co_features)
    if N == 0:
        return {
            'clusters': [],
            'scatter_points': [],
            'cohort_summary': []
        }

    X = np.array(students_co_features, dtype=float)
    distinct_points = len(np.unique(X, axis=0))

    # Handle edge case where distinct points or N are smaller than n_clusters
    actual_clusters = min(n_clusters, max(1, distinct_points))
    
    # Fit K-Means
    kmeans = KMeans(n_clusters=actual_clusters, random_state=42, n_init='auto')
    cluster_labels = kmeans.fit_predict(X)
    centroids = kmeans.cluster_centers_

    # Compute 2D coordinates for visual representation using PCA
    if N >= 2 and X.shape[1] >= 2:
        pca = PCA(n_components=2, random_state=42)
        X_2d = pca.fit_transform(X)
    else:
        # Fallback projection: x = mean of CO1-CO3, y = mean of CO4-CO5
        X_2d = np.zeros((N, 2))
        for i in range(N):
            X_2d[i, 0] = np.mean(X[i, :3]) if len(X[i]) >= 3 else X[i, 0]
            X_2d[i, 1] = np.mean(X[i, 3:]) if len(X[i]) > 3 else X[i, 0]

    # Rank clusters by overall centroid mean (from highest average score to lowest)
    centroid_means = [np.mean(c) for c in centroids]
    sorted_cluster_indices = np.argsort(centroid_means)[::-1] # Descending

    # Map ranked cluster order to personas
    persona_keys = ['advanced', 'core', 'borderline', 'at_risk']
    if actual_clusters < 4:
        if actual_clusters == 1:
            cluster_to_persona = {sorted_cluster_indices[0]: 'core'}
        elif actual_clusters == 2:
            cluster_to_persona = {sorted_cluster_indices[0]: 'advanced', sorted_cluster_indices[1]: 'at_risk'}
        elif actual_clusters == 3:
            cluster_to_persona = {sorted_cluster_indices[0]: 'advanced', sorted_cluster_indices[1]: 'core', sorted_cluster_indices[2]: 'at_risk'}
    else:
        cluster_to_persona = {sorted_cluster_indices[i]: persona_keys[min(i, 3)] for i in range(actual_clusters)}

    # Build student scatter points and cohort groupings
    scatter_points = []
    cohort_counts = {k: 0 for k in persona_keys}
    cohort_students = {k: [] for k in persona_keys}

    for idx in range(N):
        c_label = int(cluster_labels[idx])
        persona_key = cluster_to_persona.get(c_label, 'core')
        persona_info = PERSONA_DEFINITIONS[persona_key]
        
        cohort_counts[persona_key] += 1
        s_info = student_identifiers[idx] if idx < len(student_identifiers) else {}
        
        point = {
            'student_id': s_info.get('id', idx + 1),
            'roll_no': s_info.get('roll_no', f'S{idx+1}'),
            'name': s_info.get('name', f'Student {idx+1}'),
            'x': round(float(X_2d[idx, 0]), 2),
            'y': round(float(X_2d[idx, 1]), 2),
            'cluster': c_label,
            'persona': persona_key,
            'persona_title': persona_info['title'],
            'color': persona_info['color'],
            'co_scores': [round(float(val), 1) for val in X[idx]],
            'mean_score': round(float(np.mean(X[idx])), 2)
        }
        scatter_points.append(point)
        cohort_students[persona_key].append(point)

    # Format cohort summary cards for the UI
    cohort_summary = []
    for key in persona_keys:
        if cohort_counts[key] > 0:
            info = PERSONA_DEFINITIONS[key]
            students_in_cohort = cohort_students[key]
            avg_cohort_score = np.mean([s['mean_score'] for s in students_in_cohort])
            cohort_summary.append({
                'key': key,
                'title': info['title'],
                'badge': info['badge'],
                'color': info['color'],
                'count': cohort_counts[key],
                'percentage': round((cohort_counts[key] / N) * 100, 1),
                'average_score': round(float(avg_cohort_score), 1),
                'description': info['description'],
                'recommended_action': info['action']
            })

    return {
        'total_students': N,
        'num_clusters': actual_clusters,
        'scatter_points': scatter_points,
        'cohort_summary': cohort_summary,
        'centroids': [
            {
                'cluster': int(c_idx),
                'persona': cluster_to_persona.get(c_idx, 'core'),
                'co_means': [round(float(v), 2) for v in centroids[c_idx]]
            }
            for c_idx in range(actual_clusters)
        ]
    }
